package oxml_test

import (
	"strconv"
	"strings"
	"testing"

	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/oxml"
)

// chartXML exercises the chart expressions, which are the bulk of python-pptx's
// XPath usage and the ones with nested predicates.
const chartXML = `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <c:chart>
    <c:plotArea>
      <c:barChart>
        <c:barDir val="col"/>
        <c:ser>
          <c:idx val="0"/>
          <c:tx><c:strRef><c:strCache><c:pt idx="0"><c:v>Series 1</c:v></c:pt></c:strCache></c:strRef></c:tx>
          <c:spPr><a:ln><a:noFill/></a:ln></c:spPr>
          <c:explosion val="25"/>
          <c:marker><c:symbol val="none"/></c:marker>
          <c:cat><c:strRef><c:strCache><c:ptCount val="3"/><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt></c:strCache></c:strRef></c:cat>
          <c:dLbls><c:dLbl><c:idx val="0"/><c:tx><c:rich/></c:tx></c:dLbl><c:dLbl><c:idx val="1"/></c:dLbl></c:dLbls>
          <c:dPt><c:idx val="0"/></c:dPt>
          <c:dPt><c:idx val="1"/></c:dPt>
        </c:ser>
        <c:ser>
          <c:idx val="1"/>
          <c:cat><c:multiLvlStrRef><c:multiLvlStrCache><c:ptCount val="2"/><c:lvl><c:pt idx="0"><c:v>x</c:v></c:pt></c:lvl><c:lvl><c:pt idx="0"><c:v>y</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:cat>
        </c:ser>
      </c:barChart>
      <c:dateAx/>
    </c:plotArea>
  </c:chart>
</c:chartSpace>`

// slideXML exercises the presentation-side expressions.
const slideXML = `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name="Shape Tree"/></p:nvGrpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="914400" y="685800"/><a:ext cx="7772400" cy="1143000"/></a:xfrm></p:spPr>
      </p:sp>
      <p:pic>
        <p:nvPicPr><p:cNvPr id="3" name="Picture 2"/><p:nvPr><a:videoFile r:link="rId2"/></p:nvPr></p:nvPicPr>
      </p:pic>
      <p:graphicFrame><a:graphic><a:graphicData><p:oleObj r:id="rId3"><p:embed/></p:oleObj></a:graphicData></a:graphic></p:graphicFrame>
    </p:spTree>
  </p:cSld>
  <p:timing><p:tnLst><p:par><p:cTn id="1"><p:childTnLst/></p:cTn></p:par></p:tnLst></p:timing>
</p:sld>`

// xpathCase is one expression evaluated against one document.
type xpathCase struct {
	doc     string
	expr    string
	strings bool // true when the expression selects strings (@attr or text())
}

func TestXPathParityAgainstLxml(t *testing.T) {
	cases := []xpathCase{
		// Chart expressions.
		{chartXML, "./c:chart/c:plotArea/c:barChart/c:ser", false},
		{chartXML, ".//c:ser", false},
		{chartXML, ".//c:lvl", false},
		{chartXML, ".//c:ptCount/@val", true},
		{chartXML, ".//c:pt[@idx=0]", false},
		{chartXML, ".//c:pt[@idx=1]", false},
		{chartXML, ".//c:ser[1]/c:cat", false},
		{chartXML, ".//c:ser[2]/c:cat//c:lvl[1]/c:pt", false},
		{chartXML, ".//c:ser[1]/c:cat//c:pt", false},
		{chartXML, ".//c:ser//c:cat//c:ptCount", false},
		{chartXML, ".//c:ser/c:explosion", false},
		{chartXML, ".//c:ser/c:marker/c:symbol", false},
		{chartXML, `.//c:ser/c:marker/c:symbol[@val="none"]`, false},
		{chartXML, ".//c:ser/c:spPr/a:ln/a:noFill", false},
		{chartXML, ".//c:tx[c:rich]", false},
		{chartXML, ".//c:tx//c:pt/c:v/text()", true},
		{chartXML, `.//c:dLbl[c:idx[@val="0"]]`, false},
		{chartXML, `.//c:dLbl[c:idx[@val="1"]]`, false},
		{chartXML, `.//c:dPt[c:idx[@val="0"]]`, false},
		{chartXML, "./c:chart/c:plotArea/c:dateAx", false},
		{chartXML, ".//c:barDir", false},

		// Slide expressions.
		{slideXML, "//p:cNvPr/@name", true},
		{slideXML, "//@id", true},
		{slideXML, "//@r:id", true},
		{slideXML, "/p:sld", false},
		{slideXML, "/p:sld/p:timing//p:cTn/@id", true},
		{slideXML, ".//p:oleObj", false},
		{slideXML, ".//p:embed", false},
		{slideXML, ".//p:nvPicPr/p:nvPr/a:videoFile", false},
		{slideXML, ".//p:timing/p:tnLst/p:par/p:cTn/p:childTnLst", false},
		{slideXML, ".//a:xfrm/a:ext/@cx", true},
		{slideXML, ".//a:xfrm/a:ext/@cy", true},
		{slideXML, ".//a:xfrm/a:off/@x", true},
		{slideXML, ".//a:xfrm/a:off/@y", true},
		{slideXML, ".//p:sp/*[1]", false},
		{slideXML, ".//p:sp/*[1]/p:nvPr/p:ph", false},
	}

	for _, tc := range cases {
		t.Run(tc.expr, func(t *testing.T) {
			want := pyXPath(t, tc.doc, tc.expr, tc.strings)

			root, err := oxml.ParseXML([]byte(tc.doc))
			if err != nil {
				t.Fatalf("ParseXML: %v", err)
			}

			var got []string
			if tc.strings {
				got = root.XPathStrings(tc.expr)
			} else {
				for _, n := range root.XPath(tc.expr) {
					got = append(got, n.Tag)
				}
			}

			if !equalStrings(got, want) {
				t.Errorf("XPath %q\n  got:  %v\n  want: %v", tc.expr, got, want)
			}
		})
	}
}

// TestXPathAncestorAxis covers ancestor::, which needs a non-root context node.
func TestXPathAncestorAxis(t *testing.T) {
	doc := `<a:tbl xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:tr><a:tc><a:txBody><a:p/></a:txBody></a:tc></a:tr></a:tbl>`

	root, err := oxml.ParseXML([]byte(doc))
	if err != nil {
		t.Fatalf("ParseXML: %v", err)
	}
	p := root.XPathFirst(".//a:p")
	if p == nil {
		t.Fatal("could not locate the a:p context node")
	}

	got := p.XPath("ancestor::a:tbl")
	if len(got) != 1 || got[0].Tag != "a:tbl" {
		t.Fatalf("ancestor::a:tbl selected %d nodes, want the single a:tbl", len(got))
	}

	want := pyexec.RunStdin(t, `
import sys
from pptx.oxml import parse_xml
root = parse_xml(sys.stdin.buffer.read())
p = root.xpath(".//a:p")[0]
print("\n".join(e.tag.split("}")[-1] for e in p.xpath("ancestor::a:tbl")))
`, doc)
	if strings.TrimSpace(want) != "tbl" {
		t.Fatalf("python selected %q, expected tbl", want)
	}
}

// TestXPathUnsupportedExpressionPanics confirms an unsupported construct fails
// loudly rather than silently selecting nothing.
func TestXPathUnsupportedExpressionPanics(t *testing.T) {
	root, err := oxml.ParseXML([]byte(`<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>`))
	if err != nil {
		t.Fatalf("ParseXML: %v", err)
	}

	defer func() {
		r := recover()
		if r == nil {
			t.Fatal("expected a panic for an unsupported axis")
		}
		if !strings.Contains(toString(r), "unsupported") {
			t.Errorf("panic message %q should say the expression is unsupported", toString(r))
		}
	}()
	root.XPath("following-sibling::a:r")
}

func toString(v any) string {
	if s, ok := v.(string); ok {
		return s
	}
	if e, ok := v.(error); ok {
		return e.Error()
	}
	return ""
}

// pyXPath evaluates expr with lxml through python-pptx and returns either the
// local tag names of the selected elements or the selected strings.
func pyXPath(t *testing.T, doc, expr string, wantStrings bool) []string {
	t.Helper()

	mode := "nodes"
	if wantStrings {
		mode = "strings"
	}
	script := `
import sys
from pptx.oxml import parse_xml
data = sys.stdin.buffer.read()
root = parse_xml(data)
expr = ` + strconv.Quote(expr) + `
mode = ` + strconv.Quote(mode) + `
res = root.xpath(expr)
out = []
for r in res:
    if mode == "strings":
        out.append(str(r))
    else:
        out.append(r.tag)
print("\n".join(out))
`
	raw := pyexec.RunStdin(t, script, doc)
	raw = strings.TrimRight(raw, "\n")
	if raw == "" {
		return nil
	}
	lines := strings.Split(raw, "\n")

	if wantStrings {
		return lines
	}
	// Convert lxml's Clark names to the prefixed form go-pptx reports.
	out := make([]string, 0, len(lines))
	for _, ln := range lines {
		out = append(out, clarkToPrefixed(ln))
	}
	return out
}

func clarkToPrefixed(clark string) string {
	if !strings.HasPrefix(clark, "{") {
		return clark
	}
	return oxml.NamespacePrefixedTagFromClarkName(clark).String()
}

func equalStrings(a, b []string) bool {
	if len(a) != len(b) {
		return false
	}
	for i := range a {
		if a[i] != b[i] {
			return false
		}
	}
	return true
}
