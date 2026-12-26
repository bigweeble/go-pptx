package oxml_test

import (
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/oxml"
)

// pyRoundTrip parses `xml` with python-pptx's own parser and serializes it back
// with the same call XmlPart.blob makes, returning the exact bytes.
func pyRoundTrip(t *testing.T, xml string) string {
	t.Helper()
	script := `
import sys
from pptx.oxml import parse_xml
from pptx.opc.oxml import serialize_part_xml
data = sys.stdin.buffer.read()
sys.stdout.buffer.write(serialize_part_xml(parse_xml(data)))
`
	return pyexec.RunStdin(t, script, xml)
}

// TestRoundTripParityAgainstLxml is the gate for the parser and serializer: for
// each input, parsing and re-serializing must produce byte-identical output to
// python-pptx doing the same thing.
func TestRoundTripParityAgainstLxml(t *testing.T) {
	ns := `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"`
	nsp := `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"`
	nsr := `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`

	cases := []struct {
		name string
		xml  string
	}{
		{"empty element self-closes", `<a:noFill ` + ns + `/>`},
		{"element with text", `<a:t ` + ns + `>hello</a:t>`},
		{"nested children", `<a:p ` + ns + `><a:r><a:t>x</a:t></a:r></a:p>`},
		{"attributes preserved in order", `<a:x ` + ns + ` b="2" a="1" c="3"/>`},
		{"multiple namespace decls", `<a:blip ` + ns + ` ` + nsr + ` r:embed="rId1"/>`},

		// Escaping — the exact sets measured from lxml.
		{"amp lt gt in text", `<a:t ` + ns + `>a&amp;b&lt;c&gt;d</a:t>`},
		{"quote and apostrophe in text", `<a:t ` + ns + `>say "hi" it's</a:t>`},
		{"tab and newline in text", "<a:t " + ns + ">a\tb\nc</a:t>"},
		{"CR in text", `<a:t ` + ns + `>a&#13;b</a:t>`},
		{"quote in attribute", `<a:x ` + ns + ` v="say &quot;hi&quot;"/>`},
		{"apostrophe in attribute", `<a:x ` + ns + ` v="it's"/>`},
		{"tab in attribute", `<a:x ` + ns + ` v="a&#9;b"/>`},
		{"newline in attribute", `<a:x ` + ns + ` v="a&#10;b"/>`},
		{"gt in attribute", `<a:x ` + ns + ` v="a&gt;b"/>`},

		// Non-ASCII must survive as raw UTF-8, not numeric references.
		{"non-ascii text", `<a:t ` + ns + `>café 中文 😀</a:t>`},
		{"nbsp in text", "<a:t " + ns + "> x</a:t>"},
		{"non-ascii attribute", `<a:x ` + ns + ` v="café"/>`},

		// Blank-text handling — the measured remove_blank_text rules.
		{"ws-only text no element children", `<a:t ` + ns + `>   </a:t>`},
		{"ws-only text with element children", `<a:p ` + ns + `>   <a:r/></a:p>`},
		{"ws between children", `<a:p ` + ns + `><a:r/>   <a:r/></a:p>`},
		{"ws tail after last child", `<a:p ` + ns + `><a:r/>   </a:p>`},
		{"mixed text then child", `<a:p ` + ns + `>abc<a:r/></a:p>`},
		{"ws around text with children", `<a:p ` + ns + `>  abc  <a:r/></a:p>`},
		{"newline-only no children", "<a:t " + ns + ">\n</a:t>"},
		{"xml:space preserve", `<a:p ` + ns + ` xml:space="preserve">   <a:r/></a:p>`},

		// Structural odds and ends lxml preserves.
		{"comment preserved", `<p:a ` + nsp + `><!--c--><p:b/></p:a>`},
		{"processing instruction", `<p:a ` + nsp + `><?pi x?><p:b/></p:a>`},
		{"duplicate nsdecl on child", `<p:a ` + nsp + `><p:b ` + nsp + `/></p:a>`},
		{"tail text between children", `<p:a ` + nsp + `><p:b/>TAIL<p:c/></p:a>`},
		{"default namespace", `<x xmlns="urn:foo"><y a="1"/></x>`},
		{"unknown namespace prefix kept", `<z:a xmlns:z="urn:zzz"><z:b v="1"/></z:a>`},
	}

	for _, tc := range cases {
		t.Run(tc.name, func(t *testing.T) {
			want := pyRoundTrip(t, tc.xml)

			el, err := oxml.ParseXML([]byte(tc.xml))
			if err != nil {
				t.Fatalf("ParseXML: %v", err)
			}
			got := string(oxml.SerializePartXML(el))

			if got != want {
				t.Errorf("round trip differs from python-pptx\n input: %s\n   got: %q\n  want: %q",
					tc.xml, got, want)
			}
		})
	}
}

// TestRoundTripRealPartsFromDefaultTemplate runs every XML part of the bundled
// python-pptx template through both implementations. These are real PowerPoint
// parts, far more varied than any hand-written case.
func TestRoundTripRealPartsFromDefaultTemplate(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	dir := t.TempDir()
	pyexec.Run(t, `
import os, sys, zipfile, pptx
tmpl = os.path.join(os.path.dirname(pptx.__file__), "templates", "default.pptx")
out = sys.argv[1] if len(sys.argv) > 1 else None
zf = zipfile.ZipFile(tmpl)
names = [n for n in zf.namelist() if n.endswith((".xml", ".rels"))]
print("\n".join(names))
`)

	// Extract the parts to disk so Go can read them.
	pyexec.RunArgs(t, `
import os, sys, zipfile, pptx
tmpl = os.path.join(os.path.dirname(pptx.__file__), "templates", "default.pptx")
outdir = sys.argv[1]
zf = zipfile.ZipFile(tmpl)
for n in zf.namelist():
    if not n.endswith((".xml", ".rels")):
        continue
    p = os.path.join(outdir, n.replace("/", "__"))
    open(p, "wb").write(zf.read(n))
print("ok")
`, dir)

	entries, err := os.ReadDir(dir)
	if err != nil {
		t.Fatalf("reading extracted parts: %v", err)
	}
	if len(entries) == 0 {
		t.Fatal("no parts extracted from the default template")
	}

	for _, ent := range entries {
		name := ent.Name()
		t.Run(strings.ReplaceAll(name, "__", "/"), func(t *testing.T) {
			data, err := os.ReadFile(filepath.Join(dir, name))
			if err != nil {
				t.Fatalf("reading part: %v", err)
			}

			want := pyRoundTrip(t, string(data))

			el, err := oxml.ParseXML(data)
			if err != nil {
				t.Fatalf("ParseXML: %v", err)
			}
			got := string(oxml.SerializePartXML(el))

			if got != want {
				t.Errorf("round trip differs from python-pptx for %s\n%s", name, firstDiff(got, want))
			}
		})
	}
}

// firstDiff renders a compact description of where two strings diverge.
func firstDiff(got, want string) string {
	n := len(got)
	if len(want) < n {
		n = len(want)
	}
	i := 0
	for i < n && got[i] == want[i] {
		i++
	}
	lo := i - 60
	if lo < 0 {
		lo = 0
	}
	hiG, hiW := i+60, i+60
	if hiG > len(got) {
		hiG = len(got)
	}
	if hiW > len(want) {
		hiW = len(want)
	}
	return "first difference at byte " + itoa(i) +
		"\n  got:  ..." + got[lo:hiG] + "..." +
		"\n  want: ..." + want[lo:hiW] + "..." +
		"\n  lengths: got=" + itoa(len(got)) + " want=" + itoa(len(want))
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
