package opc_test

import (
	"strconv"
	"strings"
	"testing"

	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/opc"
)

// packURIs covers singleton partnames, array partnames, the package
// pseudo-partname, and the bracketed content-types name.
var packURIs = []string{
	"/",
	"/[Content_Types].xml",
	"/ppt/presentation.xml",
	"/ppt/slides/slide1.xml",
	"/ppt/slides/slide21.xml",
	"/ppt/slideLayouts/slideLayout11.xml",
	"/ppt/media/image1.png",
	"/docProps/core.xml",
	"/ppt/theme/theme1.xml",
	"/ppt/slides/_rels/slide1.xml.rels",
	"/_rels/.rels",
	"/ppt/embeddings/oleObject1.bin",
}

// TestPackURIPropertyParity compares every PackURI property against python-pptx.
func TestPackURIPropertyParity(t *testing.T) {
	var lits []string
	for _, u := range packURIs {
		lits = append(lits, strconv.Quote(u))
	}
	out := pyexec.Run(t, `
from pptx.opc.packuri import PackURI
for s in [`+strings.Join(lits, ", ")+`]:
    u = PackURI(s)
    idx = u.idx
    print("%s\t%s\t%s\t%s\t%s\t%s\t%s" % (
        s, u.baseURI, u.ext, u.filename,
        "" if idx is None else idx,
        u.membername, u.rels_uri))
`)

	lines := strings.Split(out, "\n")
	if len(lines) != len(packURIs) {
		t.Fatalf("python produced %d lines for %d URIs", len(lines), len(packURIs))
	}

	for i, line := range lines {
		f := strings.Split(line, "\t")
		if len(f) != 7 {
			t.Fatalf("unexpected python output line: %q", line)
		}
		u := opc.MustPackURI(packURIs[i])

		if got := u.BaseURI(); got != f[1] {
			t.Errorf("%s BaseURI() = %q, python = %q", u, got, f[1])
		}
		if got := u.Ext(); got != f[2] {
			t.Errorf("%s Ext() = %q, python = %q", u, got, f[2])
		}
		if got := u.Filename(); got != f[3] {
			t.Errorf("%s Filename() = %q, python = %q", u, got, f[3])
		}
		idx, ok := u.Idx()
		gotIdx := ""
		if ok {
			gotIdx = strconv.Itoa(idx)
		}
		if gotIdx != f[4] {
			t.Errorf("%s Idx() = %q, python = %q", u, gotIdx, f[4])
		}
		if got := u.Membername(); got != f[5] {
			t.Errorf("%s Membername() = %q, python = %q", u, got, f[5])
		}
		if got := string(u.RelsURI()); got != f[6] {
			t.Errorf("%s RelsURI() = %q, python = %q", u, got, f[6])
		}
	}
}

// TestPackURIRelativeRefParity checks relative reference generation, which is
// how relationship targets are written into .rels parts.
func TestPackURIRelativeRefParity(t *testing.T) {
	pairs := []struct{ uri, base string }{
		{"/ppt/slideLayouts/slideLayout1.xml", "/ppt/slides"},
		{"/ppt/slides/slide1.xml", "/ppt"},
		{"/ppt/presentation.xml", "/"},
		{"/ppt/media/image1.png", "/ppt/slides"},
		{"/ppt/theme/theme1.xml", "/ppt/slideMasters"},
		{"/docProps/core.xml", "/"},
		{"/ppt/slides/slide1.xml", "/ppt/slides"},
		{"/ppt/charts/chart1.xml", "/ppt/slides"},
	}

	var lits []string
	for _, p := range pairs {
		lits = append(lits, "("+strconv.Quote(p.uri)+", "+strconv.Quote(p.base)+")")
	}
	want := strings.Split(pyexec.Run(t, `
from pptx.opc.packuri import PackURI
for uri, base in [`+strings.Join(lits, ", ")+`]:
    print(PackURI(uri).relative_ref(base))
`), "\n")

	for i, p := range pairs {
		got := opc.MustPackURI(p.uri).RelativeRef(p.base)
		if got != want[i] {
			t.Errorf("PackURI(%q).RelativeRef(%q) = %q, python = %q", p.uri, p.base, got, want[i])
		}
	}
}

// TestPackURIFromRelRefParity checks the inverse: resolving a relationship
// target back to an absolute partname.
func TestPackURIFromRelRefParity(t *testing.T) {
	pairs := []struct{ base, ref string }{
		{"/ppt/slides", "../slideLayouts/slideLayout1.xml"},
		{"/ppt", "slides/slide1.xml"},
		{"/", "ppt/presentation.xml"},
		{"/ppt/slides", "../media/image1.png"},
		{"/ppt/slideMasters", "../theme/theme1.xml"},
		{"/ppt/slides", "slide2.xml"},
		{"/ppt/slides", "/ppt/media/image1.png"},
		{"/", "/ppt/presentation.xml"},
		{"/ppt", "/ppt/slides/../media/image1.png"},
		{"/ppt", "/../../evil.xml"},
	}

	var lits []string
	for _, p := range pairs {
		lits = append(lits, "("+strconv.Quote(p.base)+", "+strconv.Quote(p.ref)+")")
	}
	want := strings.Split(pyexec.Run(t, `
from pptx.opc.packuri import PackURI
for base, ref in [`+strings.Join(lits, ", ")+`]:
    print(PackURI.from_rel_ref(base, ref))
`), "\n")

	for i, p := range pairs {
		got, err := opc.PackURIFromRelRef(p.base, p.ref)
		if err != nil {
			t.Errorf("PackURIFromRelRef(%q, %q): %v", p.base, p.ref, err)
			continue
		}
		if string(got) != want[i] {
			t.Errorf("PackURIFromRelRef(%q, %q) = %q, python = %q", p.base, p.ref, got, want[i])
		}
	}
}

// TestNewPackURIRejectsRelative mirrors python-pptx's ValueError for a pack URI
// that does not begin with a slash.
func TestNewPackURIRejectsRelative(t *testing.T) {
	if _, err := opc.NewPackURI("ppt/presentation.xml"); err == nil {
		t.Error("NewPackURI accepted a relative path, want an error")
	}
}
