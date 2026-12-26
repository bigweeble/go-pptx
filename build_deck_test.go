package pptx_test

import (
	"regexp"
	"strings"
	"testing"

	pptx "github.com/bigweeble/go-pptx"
	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/util"
)

// Tests of cell merging, paragraph spacing and shapes in groups. Where they
// can, they make the same changes to the same deck with python-pptx and compare
// the XML.

// samePython has python-pptx run edit on the deck at base, and compares every
// slide with the deck prs, ignoring only attribute order. edit sees the
// presentation as p, and further args as sys.argv[3:].
func samePython(t *testing.T, base string, prs *pptx.Presentation, edit string, args ...string) {
	t.Helper()
	path, _ := savedParts(t, prs)
	script := `
import sys
from lxml import etree
from pptx import Presentation
from pptx.util import Pt, Emu, Inches
p = Presentation(sys.argv[1])
` + edit + `
def norm(prs):
    parser = etree.XMLParser(remove_blank_text=True)
    return [etree.tostring(etree.fromstring(etree.tostring(s._element), parser), method="c14n", exclusive=True).decode()
            for s in prs.slides]
want, got = norm(p), norm(Presentation(sys.argv[2]))
assert len(want) == len(got) and want
for i, (w, g) in enumerate(zip(want, got)):
    if w != g:
        at = next((k for k in range(min(len(w), len(g))) if w[k] != g[k]), min(len(w), len(g)))
        print("slide", i, "python:", w[max(0, at-150):at+150], "\ngo:", g[max(0, at-150):at+150])
        break
else:
    print("same")
`
	if got := pyexec.RunArgs(t, script, append([]string{base, path}, args...)...); got != "same" {
		t.Errorf("differs from python-pptx:\n%s", got)
	}
}

// tableSlide returns a deck with one table whose cells read "r,c", except that
// the middle cell is empty.
func tableSlide(t *testing.T, rows, cols int) (*pptx.Presentation, *pptx.Slide, *pptx.Table) {
	t.Helper()
	prs, slide := newChartSlide(t)
	frame, err := slide.Shapes().AddTable(rows, cols, 0, 0, util.Inches(6), util.Inches(3))
	if err != nil {
		t.Fatal(err)
	}
	table, err := frame.Table()
	if err != nil {
		t.Fatal(err)
	}
	for r := range rows {
		for c := range cols {
			if r != 1 || c != 1 {
				cellAt(t, table, r, c).SetText(string(rune('0'+r)) + "," + string(rune('0'+c)))
			}
		}
	}
	return prs, slide, table
}

func cellAt(t *testing.T, table *pptx.Table, row, col int) *pptx.Cell {
	t.Helper()
	cell, err := table.Cell(row, col)
	if err != nil {
		t.Fatal(err)
	}
	return cell
}

func TestMergeAndSplitCells(t *testing.T) {
	for name, at := range map[string][4]int{
		"row":            {0, 0, 0, 2},
		"column":         {0, 1, 2, 1},
		"block":          {0, 0, 1, 1},
		"backwards":      {2, 2, 1, 1}, // the empty cell is the origin
		"other diagonal": {0, 2, 2, 0},
		"one cell":       {1, 2, 1, 2},
	} {
		t.Run(name, func(t *testing.T) {
			prs, _, table := tableSlide(t, 3, 4)
			base, _ := savedParts(t, prs)
			edit := strings.NewReplacer(
				"R1", string(rune('0'+at[0])), "C1", string(rune('0'+at[1])),
				"R2", string(rune('0'+at[2])), "C2", string(rune('0'+at[3])),
			).Replace("t = p.slides[0].shapes[0].table\nt.cell(R1, C1).merge(t.cell(R2, C2))\n")

			if err := cellAt(t, table, at[0], at[1]).Merge(cellAt(t, table, at[2], at[3])); err != nil {
				t.Fatal(err)
			}
			samePython(t, base, prs, edit)
			if name == "one cell" {
				return
			}

			// Exactly one cell is the origin, and splitting it matches too.
			top, left := min(at[0], at[2]), min(at[1], at[3])
			for r := range 3 {
				for c := range 4 {
					if got, want := cellAt(t, table, r, c).IsMergeOrigin(), r == top && c == left; got != want {
						t.Errorf("cell %d,%d: IsMergeOrigin = %v, want %v", r, c, got, want)
					}
				}
			}
			if err := cellAt(t, table, top, left).Split(); err != nil {
				t.Fatal(err)
			}
			samePython(t, base, prs, edit+
				"[c.split() for r in t.rows for c in r.cells if c.is_merge_origin]\n")
		})
	}
}

func TestMergeErrorsLeaveTableAlone(t *testing.T) {
	prs, slide, table := tableSlide(t, 3, 3)
	other, err := slide.Shapes().AddTable(2, 2, 0, 0, util.Inches(2), util.Inches(2))
	if err != nil {
		t.Fatal(err)
	}
	otherTable, err := other.Table()
	if err != nil {
		t.Fatal(err)
	}
	if err := cellAt(t, table, 0, 0).Merge(cellAt(t, table, 1, 1)); err != nil {
		t.Fatal(err)
	}
	_, before := savedParts(t, prs)

	for name, err := range map[string]error{
		"another table":     cellAt(t, table, 2, 2).Merge(cellAt(t, otherTable, 0, 0)),
		"overlapping merge": cellAt(t, table, 1, 1).Merge(cellAt(t, table, 2, 2)),
		"split a spanned":   cellAt(t, table, 0, 1).Split(),
		"split an unmerged": cellAt(t, table, 2, 2).Split(),
	} {
		if err == nil {
			t.Errorf("%s: want an error", name)
		}
	}
	if _, after := savedParts(t, prs); after[slide1XML] != before[slide1XML] {
		t.Error("a failed merge or split changed the table")
	}
}

// TestSplitDamagedTable covers a file whose span runs off the table.
func TestSplitDamagedTable(t *testing.T) {
	for _, span := range []string{`gridSpan="9"`, `rowSpan="9"`} {
		prs, _, _ := tableSlide(t, 2, 2)
		_, members := savedParts(t, prs)
		members[slide1XML] = strings.Replace(members[slide1XML], "<a:tc ", "<a:tc "+span+" ", 1)
		frame := openMembers(t, members).Slides().At(0).Shapes().At(0).(*pptx.GraphicFrame)
		table, err := frame.Table()
		if err != nil {
			t.Fatal(err)
		}
		cell := cellAt(t, table, 0, 0)
		if !cell.IsMergeOrigin() {
			t.Fatalf("%s: the test did not set the span", span)
		}
		if err := cell.Split(); err == nil {
			t.Errorf("%s: want an error", span)
		}
	}
}

// TestMergeKeepsEquations covers cells whose only content has no text, which
// python-pptx takes to be empty: it deletes one in the first cell, and leaves
// one in any other cell hidden.
func TestMergeKeepsEquations(t *testing.T) {
	const eq = `<a14:m xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">` +
		`<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"/></a14:m>`
	for _, col := range []int{0, 1} {
		prs, _, table := tableSlide(t, 1, 2)
		cellAt(t, table, 0, col).SetText("EQ")
		_, members := savedParts(t, prs)
		xml := regexp.MustCompile(`<a:r[^>]*>(<a:rPr[^>]*/>)?<a:t[^>]*>EQ</a:t></a:r>`).ReplaceAllString(members[slide1XML], eq)
		if xml == members[slide1XML] {
			t.Fatalf("no text to replace in:\n%s", xml)
		}
		members[slide1XML] = xml
		prs = openMembers(t, members)
		table, err := prs.Slides().At(0).Shapes().At(0).(*pptx.GraphicFrame).Table()
		if err != nil {
			t.Fatal(err)
		}
		if err := cellAt(t, table, 0, 0).Merge(cellAt(t, table, 0, 1)); err != nil {
			t.Fatal(err)
		}
		_, members = savedParts(t, prs)
		origin, _, _ := strings.Cut(members[slide1XML], "</a:tc>")
		if !strings.Contains(origin, "oMath") {
			t.Errorf("equation in column %d is not in the merged cell", col)
		}
	}
}

func TestParagraphSpacing(t *testing.T) {
	prs, slide := newChartSlide(t)
	tf := slide.Shapes().AddTextbox(0, 0, util.Inches(3), util.Inches(3)).TextFrame()
	for range 3 {
		tf.AddParagraph()
	}
	base, before := savedParts(t, prs)

	p := tf.Paragraphs().At(0)
	if p.LineSpacing() != nil || p.LineSpacingExact() != nil || p.SpaceBefore() != nil || p.SpaceAfter() != nil {
		t.Error("spacing should be nil when inherited")
	}
	p.ClearLineSpacing()
	p.ClearSpaceBefore()
	p.ClearSpaceAfter()
	for name, err := range map[string]error{
		"lines":          p.SetLineSpacing(133),
		"negative exact": p.SetLineSpacingExact(-1),
		"before":         p.SetSpaceBefore(util.Pt(1585)),
		"after":          p.SetSpaceAfter(-1),
	} {
		if err == nil {
			t.Errorf("%s: want an out-of-range error", name)
		}
	}
	if _, after := savedParts(t, prs); after[slide1XML] != before[slide1XML] {
		t.Error("reading, clearing or a refused value changed the paragraph")
	}

	must := func(err error) {
		t.Helper()
		if err != nil {
			t.Fatal(err)
		}
	}
	// Set in an order that differs from the schema's.
	must(p.SetSpaceAfter(util.Pt(6)))
	must(p.SetSpaceBefore(util.Pt(12.5)))
	must(p.SetLineSpacing(1.15))
	must(tf.Paragraphs().At(1).SetLineSpacing(2))
	must(tf.Paragraphs().At(1).SetLineSpacingExact(util.Pt(18))) // replaces the 2
	must(tf.Paragraphs().At(2).SetLineSpacingExact(util.Pt(18)))
	must(tf.Paragraphs().At(2).SetLineSpacing(0.9)) // replaces the 18pt
	last := tf.Paragraphs().At(3)
	must(last.SetLineSpacing(3))
	must(last.SetSpaceBefore(util.Pt(3)))
	must(last.SetSpaceAfter(util.Pt(3)))
	last.ClearLineSpacing()
	last.ClearSpaceBefore()
	last.ClearSpaceAfter()

	samePython(t, base, prs, `
a, b, c, d = p.slides[0].shapes[0].text_frame.paragraphs
a.space_after = Pt(6); a.space_before = Pt(12.5); a.line_spacing = 1.15
b.line_spacing = Pt(18)
c.line_spacing = 0.9
d.line_spacing = 3; d.line_spacing = None
`)

	if v := p.LineSpacing(); v == nil || *v != 1.15 || p.LineSpacingExact() != nil {
		t.Errorf("line spacing = %v, exact = %v", v, p.LineSpacingExact())
	}
	b := tf.Paragraphs().At(1)
	if v := b.LineSpacingExact(); v == nil || *v != util.Pt(18) || b.LineSpacing() != nil {
		t.Errorf("exact line spacing = %v, lines = %v", v, b.LineSpacing())
	}
	if v := p.SpaceBefore(); v == nil || *v != util.Pt(12.5) {
		t.Errorf("space before = %v", v)
	}
	if v := p.SpaceAfter(); v == nil || *v != util.Pt(6) {
		t.Errorf("space after = %v", v)
	}
}

func TestAddShapesToGroup(t *testing.T) {
	prs, slide := newChartSlide(t)
	base, _ := savedParts(t, prs)
	must := func(err error) {
		t.Helper()
		if err != nil {
			t.Fatal(err)
		}
	}
	in := func(v float64) util.Length { return util.Inches(v) }
	image := makePNG(t, "icon.png", 144, 72, 144)

	group := slide.Shapes().AddGroupShape()
	shapes := group.Shapes()
	_, err := shapes.AddShape(enum.MSO_SHAPE_RECTANGLE, in(1), in(1), in(2), in(1))
	must(err)
	shapes.AddTextbox(in(2), in(3), in(1), in(1)).SetText("hi")
	_, err = shapes.AddConnector(enum.MSO_CONNECTOR_STRAIGHT, in(5), in(4), in(3), in(2))
	must(err)
	_, err = shapes.AddPicture(image, in(0.5), in(2), nil, nil)
	must(err)
	_, err = shapes.BuildFreeform(0, 0, 1, 1).
		AddLineSegments([][2]float64{{914400, 0}, {914400, 914400}}, true).ConvertToShape(in(6), in(1))
	must(err)

	// Shapes in a nested group resize both groups.
	nested := shapes.AddGroupShape()
	_, err = nested.Shapes().AddShape(enum.MSO_SHAPE_OVAL, in(7), in(5), in(1), in(1))
	must(err)

	samePython(t, base, prs, `
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
s = p.slides[0].shapes.add_group_shape().shapes
s.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(1), Inches(2), Inches(1))
s.add_textbox(Inches(2), Inches(3), Inches(1), Inches(1)).text_frame.text = "hi"
s.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(5), Inches(4), Inches(3), Inches(2))
s.add_picture(sys.argv[3], Inches(0.5), Inches(2))
f = s.build_freeform()
f.add_line_segments([(914400, 0), (914400, 914400)], close=True)
f.convert_to_shape(Inches(6), Inches(1))
s.add_group_shape().shapes.add_shape(MSO_SHAPE.OVAL, Inches(7), Inches(5), Inches(1), Inches(1))
`, image)

	if got, want := *group.Left()+*group.Width(), in(8); got != want {
		t.Errorf("right edge of the group = %d, want %d", got, want)
	}
}

// TestAddFilesToGroup covers the shapes that bring other parts with them.
func TestAddFilesToGroup(t *testing.T) {
	prs, slide := newChartSlide(t)
	shapes := slide.Shapes().AddGroupShape().Shapes()
	data := pptx.NewChartData()
	data.AddCategory("a")
	data.AddCategory("b")
	data.AddSeriesFloats("s", []float64{1, 2})
	if _, err := shapes.AddChart(enum.XL_CHART_TYPE_COLUMN_CLUSTERED, util.Inches(1), util.Inches(1),
		util.Inches(3), util.Inches(2), data); err != nil {
		t.Fatal(err)
	}
	if _, err := shapes.AddOleObjectFromBytes([]byte("data"), pptx.ProgIDOf(enum.PROG_ID_XLSX),
		util.Inches(5), util.Inches(1), nil); err != nil {
		t.Fatal(err)
	}
	path, _ := savedParts(t, prs)
	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
g = Presentation(sys.argv[1]).slides[0].shapes[0]
c, o = g.shapes
print(list(c.chart.plots[0].series[0].values), o.ole_format.blob, g.left == c.left,
      g.left + g.width == o.left + o.width)
`, path)
	if want := "[1.0, 2.0] b'data' True True"; got != want {
		t.Errorf("python-pptx sees %q, want %q", got, want)
	}
}

func TestGroupExisting(t *testing.T) {
	prs, slide := newChartSlide(t)
	shapes := slide.Shapes()
	a := shapes.AddTextbox(util.Inches(1), util.Inches(1), util.Inches(1), util.Inches(1))
	shapes.AddTextbox(util.Inches(2), util.Inches(2), util.Inches(1), util.Inches(1))
	c := shapes.AddTextbox(util.Inches(4), util.Inches(3), util.Inches(1), util.Inches(1))
	base, _ := savedParts(t, prs)

	group, err := shapes.GroupExisting(c, a)
	if err != nil {
		t.Fatal(err)
	}
	samePython(t, base, prs, `
s = p.slides[0].shapes
a, b, c = s
s.add_group_shape([c, a])
`)

	_, otherSlide := newChartSlide(t)
	stranger := otherSlide.Shapes().AddTextbox(0, 0, 1, 1)
	_, before := savedParts(t, prs)
	if _, err := shapes.GroupExisting(shapes.At(0), stranger); err == nil {
		t.Error("grouping a shape from another slide should be an error")
	}
	if _, err := group.Shapes().GroupExisting(group); err == nil {
		t.Error("moving a group inside itself should be an error")
	}
	if _, after := savedParts(t, prs); after[slide1XML] != before[slide1XML] {
		t.Error("a refused grouping changed the slide")
	}
}
