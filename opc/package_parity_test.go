package opc_test

import (
	"os"
	"path/filepath"
	"sort"
	"strings"
	"testing"

	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/opc"
)

// defaultTemplatePath extracts python-pptx's bundled default.pptx to a temp file
// and returns its path. It is the most realistic package available without
// adding fixtures to the repo.
func defaultTemplatePath(t *testing.T) string {
	t.Helper()
	pyexec.SkipIfUnavailable(t)

	dir := t.TempDir()
	dst := filepath.Join(dir, "default.pptx")
	pyexec.RunArgs(t, `
import os, shutil, sys, pptx
src = os.path.join(os.path.dirname(pptx.__file__), "templates", "default.pptx")
shutil.copyfile(src, sys.argv[1])
print("ok")
`, dst)
	return dst
}

// TestOpenDefaultTemplate checks the loader builds the expected part graph.
func TestOpenDefaultTemplate(t *testing.T) {
	pkg, err := opc.OpenPackage(defaultTemplatePath(t))
	if err != nil {
		t.Fatalf("OpenPackage: %v", err)
	}

	parts := pkg.IterParts()
	if len(parts) == 0 {
		t.Fatal("package loaded with no parts")
	}

	main, err := pkg.MainDocumentPart()
	if err != nil {
		t.Fatalf("MainDocumentPart: %v", err)
	}
	if got := string(main.Partname); got != "/ppt/presentation.xml" {
		t.Errorf("main document partname = %q, want /ppt/presentation.xml", got)
	}
	if !main.IsXML() {
		t.Error("presentation part should be parsed as XML")
	}

	// The presentation relates to a slide master and a theme; both must have
	// been resolved to real parts rather than left dangling.
	if _, err := main.PartRelatedBy(opc.RT_SLIDE_MASTER); err != nil {
		t.Errorf("presentation has no slideMaster relationship: %v", err)
	}
}

// TestPartInventoryMatchesPython compares the loaded part set and each part's
// content type against python-pptx's own view of the same package.
func TestPartInventoryMatchesPython(t *testing.T) {
	path := defaultTemplatePath(t)

	pkg, err := opc.OpenPackage(path)
	if err != nil {
		t.Fatalf("OpenPackage: %v", err)
	}

	var got []string
	for _, p := range pkg.IterParts() {
		got = append(got, string(p.Partname)+"\t"+p.ContentType)
	}
	sort.Strings(got)

	want := strings.Split(pyexec.RunArgs(t, `
import sys
from pptx.package import Package
pkg = Package.open(sys.argv[1])
rows = sorted("%s\t%s" % (p.partname, p.content_type) for p in pkg.iter_parts())
print("\n".join(rows))
`, path), "\n")

	if len(got) != len(want) {
		t.Fatalf("go loaded %d parts, python loaded %d\ngo:     %v\npython: %v",
			len(got), len(want), got, want)
	}
	for i := range got {
		if got[i] != want[i] {
			t.Errorf("part %d differs\n  go:     %q\n  python: %q", i, got[i], want[i])
		}
	}
}

// TestRelationshipsMatchPython compares every relationship of every part.
func TestRelationshipsMatchPython(t *testing.T) {
	path := defaultTemplatePath(t)

	pkg, err := opc.OpenPackage(path)
	if err != nil {
		t.Fatalf("OpenPackage: %v", err)
	}

	var got []string
	collect := func(source string, rels *opc.Relationships) {
		for _, r := range rels.All() {
			target := r.TargetRef
			if !r.IsExternal && r.Target != nil {
				target = string(r.Target.Partname)
			}
			got = append(got, strings.Join([]string{
				source, r.RID, r.Reltype, target, boolStr(r.IsExternal),
			}, "\t"))
		}
	}
	collect("/", pkg.Rels)
	for _, p := range pkg.IterParts() {
		collect(string(p.Partname), p.Rels)
	}
	sort.Strings(got)

	want := strings.Split(pyexec.RunArgs(t, `
import sys
from pptx.package import Package
pkg = Package.open(sys.argv[1])
rows = []
def collect(source, rels):
    for r in rels.values():
        target = r.target_ref if r.is_external else str(r.target_partname)
        rows.append("\t".join([source, r.rId, r.reltype, target,
                               "true" if r.is_external else "false"]))
collect("/", pkg._rels)
for p in pkg.iter_parts():
    collect(str(p.partname), p._rels)
print("\n".join(sorted(rows)))
`, path), "\n")

	if len(got) != len(want) {
		t.Fatalf("go found %d relationships, python found %d", len(got), len(want))
	}
	for i := range got {
		if got[i] != want[i] {
			t.Errorf("relationship %d differs\n  go:     %q\n  python: %q", i, got[i], want[i])
		}
	}
}

// TestRoundTripSaveMatchesPython is the stage gate: load a package and save it,
// then compare every part's decompressed bytes against python-pptx doing the
// same load-and-save.
//
// Comparison is post-decompression by necessity — Go's flate cannot reproduce
// zlib's compressed bytes, and python-pptx stamps members with wall-clock time
// so its own output is not byte-reproducible run to run.
func TestRoundTripSaveMatchesPython(t *testing.T) {
	src := defaultTemplatePath(t)
	dir := t.TempDir()

	goOut := filepath.Join(dir, "go.pptx")
	pkg, err := opc.OpenPackage(src)
	if err != nil {
		t.Fatalf("OpenPackage: %v", err)
	}
	if err := pkg.SaveTo(goOut); err != nil {
		t.Fatalf("SaveTo: %v", err)
	}

	pyOut := filepath.Join(dir, "py.pptx")
	pyexec.RunArgs(t, `
import sys
from pptx.package import Package
pkg = Package.open(sys.argv[1])
pkg.save(sys.argv[2])
print("ok")
`, src, pyOut)

	goParts := unzipParts(t, goOut)
	pyParts := unzipParts(t, pyOut)

	var missing, extra, differing []string
	for name := range pyParts {
		if _, ok := goParts[name]; !ok {
			missing = append(missing, name)
		}
	}
	for name := range goParts {
		if _, ok := pyParts[name]; !ok {
			extra = append(extra, name)
		}
	}
	for name, pyBlob := range pyParts {
		goBlob, ok := goParts[name]
		if !ok {
			continue
		}
		if string(goBlob) != string(pyBlob) {
			differing = append(differing, name)
		}
	}
	sort.Strings(missing)
	sort.Strings(extra)
	sort.Strings(differing)

	if len(missing) > 0 {
		t.Errorf("parts python wrote that go did not: %v", missing)
	}
	if len(extra) > 0 {
		t.Errorf("parts go wrote that python did not: %v", extra)
	}
	for _, name := range differing {
		t.Errorf("part %s differs\n%s", name, briefDiff(goParts[name], pyParts[name]))
	}
}

// unzipParts reads a .pptx into a map of member name to decompressed bytes,
// using Python so the test does not depend on the code under test to verify
// itself.
func unzipParts(t *testing.T, path string) map[string][]byte {
	t.Helper()

	dir := t.TempDir()
	pyexec.RunArgs(t, `
import os, sys, zipfile
zf = zipfile.ZipFile(sys.argv[1])
outdir = sys.argv[2]
for n in zf.namelist():
    open(os.path.join(outdir, n.replace("/", "__")), "wb").write(zf.read(n))
print("ok")
`, path, dir)

	out := map[string][]byte{}
	entries, err := os.ReadDir(dir)
	if err != nil {
		t.Fatalf("reading extracted parts: %v", err)
	}
	for _, e := range entries {
		b, err := os.ReadFile(filepath.Join(dir, e.Name()))
		if err != nil {
			t.Fatalf("reading part: %v", err)
		}
		out[strings.ReplaceAll(e.Name(), "__", "/")] = b
	}
	return out
}

func briefDiff(got, want []byte) string {
	n := len(got)
	if len(want) < n {
		n = len(want)
	}
	i := 0
	for i < n && got[i] == want[i] {
		i++
	}
	lo := i - 80
	if lo < 0 {
		lo = 0
	}
	hiG, hiW := i+80, i+80
	if hiG > len(got) {
		hiG = len(got)
	}
	if hiW > len(want) {
		hiW = len(want)
	}
	return "  first difference at byte " + itoa(i) +
		"\n  go:     ..." + string(got[lo:hiG]) + "..." +
		"\n  python: ..." + string(want[lo:hiW]) + "..." +
		"\n  lengths: go=" + itoa(len(got)) + " python=" + itoa(len(want))
}

func boolStr(b bool) string {
	if b {
		return "true"
	}
	return "false"
}

func itoa(i int) string {
	if i == 0 {
		return "0"
	}
	neg := i < 0
	if neg {
		i = -i
	}
	var b [20]byte
	p := len(b)
	for i > 0 {
		p--
		b[p] = byte('0' + i%10)
		i /= 10
	}
	if neg {
		p--
		b[p] = '-'
	}
	return string(b[p:])
}
