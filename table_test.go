package pptx_test

import (
	"path/filepath"
	"testing"

	pptx "github.com/bigweeble/go-pptx"
	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/util"
)

// newSlideForTable returns a presentation with one blank slide.
func newSlideForTable(t *testing.T) (*pptx.Presentation, *pptx.Slide) {
	t.Helper()
	prs, err := pptx.New()
	if err != nil {
		t.Fatalf("New: %v", err)
	}
	layouts, _ := prs.SlideLayouts()
	blank, _ := layouts.At(6)
	slide, err := prs.Slides().Add(blank)
	if err != nil {
		t.Fatalf("Add slide: %v", err)
	}
	return prs, slide
}

// TestAddTable builds a table and checks its shape and cell access.
func TestAddTable(t *testing.T) {
	_, slide := newSlideForTable(t)

	frame, err := slide.Shapes().AddTable(3, 4,
		util.Inches(1), util.Inches(1), util.Inches(6), util.Inches(2))
	if err != nil {
		t.Fatalf("AddTable: %v", err)
	}
	if !frame.HasTable() {
		t.Fatal("graphic frame does not report a table")
	}
	if frame.ShapeType() != enum.MSO_SHAPE_TYPE_TABLE {
		t.Errorf("shape type = %v, want TABLE", frame.ShapeType())
	}

	table, err := frame.Table()
	if err != nil {
		t.Fatalf("Table: %v", err)
	}
	if got := table.Rows().Len(); got != 3 {
		t.Errorf("table has %d rows, want 3", got)
	}
	if got := table.Columns().Len(); got != 4 {
		t.Errorf("table has %d columns, want 4", got)
	}

	cell, err := table.Cell(1, 2)
	if err != nil {
		t.Fatalf("Cell(1,2): %v", err)
	}
	cell.SetText("r1c2")
	if got := cell.Text(); got != "r1c2" {
		t.Errorf("cell text = %q, want %q", got, "r1c2")
	}
}

// TestTableDimensionsAreExact checks that column widths and row heights sum to
// the requested size, with the last of each absorbing the rounding remainder.
func TestTableDimensionsAreExact(t *testing.T) {
	_, slide := newSlideForTable(t)

	// A width that does not divide evenly by 3.
	const width = util.Length(10000)
	const height = util.Length(7000)

	frame, err := slide.Shapes().AddTable(3, 3, 0, 0, width, height)
	if err != nil {
		t.Fatalf("AddTable: %v", err)
	}
	table, _ := frame.Table()

	var totalW util.Length
	for col := range table.Columns().All() {
		totalW += col.Width()
	}
	if totalW != width {
		t.Errorf("column widths sum to %d, want %d", int64(totalW), int64(width))
	}

	var totalH util.Length
	for row := range table.Rows().All() {
		totalH += row.Height()
	}
	if totalH != height {
		t.Errorf("row heights sum to %d, want %d", int64(totalH), int64(height))
	}
}

// TestTableStyleFlags exercises the header and banding flags.
func TestTableStyleFlags(t *testing.T) {
	_, slide := newSlideForTable(t)
	frame, _ := slide.Shapes().AddTable(2, 2, 0, 0, util.Inches(4), util.Inches(1))
	table, _ := frame.Table()

	// A new table starts with firstRow and bandRow set, per the template.
	if !table.FirstRow() {
		t.Error("new table should have firstRow set")
	}
	if !table.HorzBanding() {
		t.Error("new table should have row banding set")
	}

	table.SetFirstRow(false)
	table.SetFirstCol(true)
	table.SetLastRow(true)
	table.SetVertBanding(true)

	if table.FirstRow() {
		t.Error("firstRow should be off")
	}
	if !table.FirstCol() || !table.LastRow() || !table.VertBanding() {
		t.Error("firstCol, lastRow and vertBanding should all be on")
	}
}

// TestTableReadBackByPython is the parity gate for tables.
func TestTableReadBackByPython(t *testing.T) {
	prs, slide := newSlideForTable(t)

	frame, err := slide.Shapes().AddTable(2, 3,
		util.Inches(1), util.Inches(1), util.Inches(6), util.Inches(2))
	if err != nil {
		t.Fatalf("AddTable: %v", err)
	}
	table, _ := frame.Table()

	headers := []string{"Name", "Qty", "Price"}
	for i, h := range headers {
		cell, err := table.Cell(0, i)
		if err != nil {
			t.Fatalf("Cell(0,%d): %v", i, err)
		}
		cell.SetText(h)
	}
	values := []string{"Widget", "12", "3.50"}
	for i, v := range values {
		cell, _ := table.Cell(1, i)
		cell.SetText(v)
	}

	path := filepath.Join(t.TempDir(), "table.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
prs = Presentation(sys.argv[1])
frame = prs.slides[0].shapes[0]
tbl = frame.table
rows = []
for r in tbl.rows:
    rows.append(",".join(c.text for c in r.cells))
print("%s|%d|%d|%s" % (
    str(frame.shape_type), len(tbl.rows), len(tbl.columns), ";".join(rows)))
`, path)

	want := "TABLE (19)|2|3|Name,Qty,Price;Widget,12,3.50"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestCellFormatting sets cell fill, anchor and margins.
func TestCellFormatting(t *testing.T) {
	_, slide := newSlideForTable(t)
	frame, _ := slide.Shapes().AddTable(1, 1, 0, 0, util.Inches(2), util.Inches(1))
	table, _ := frame.Table()
	cell, _ := table.Cell(0, 0)

	fill := cell.Fill()
	fill.Solid()
	color, err := fill.ForeColor()
	if err != nil {
		t.Fatalf("cell ForeColor: %v", err)
	}
	color.SetRGB(pptx.NewRGBColor(0xEE, 0xEE, 0xEE))

	if err := cell.SetVerticalAnchor(enum.MSO_ANCHOR_MIDDLE); err != nil {
		t.Fatalf("SetVerticalAnchor: %v", err)
	}
	cell.SetMarginLeft(util.Inches(0.25))

	if a := cell.VerticalAnchor(); a == nil || *a != enum.MSO_ANCHOR_MIDDLE {
		t.Errorf("anchor = %v, want MIDDLE", a)
	}
	if got := cell.MarginLeft(); got != util.Inches(0.25) {
		t.Errorf("left margin = %d, want %d", int64(got), int64(util.Inches(0.25)))
	}
	rgb, err := color.RGB()
	if err != nil {
		t.Fatalf("cell colour: %v", err)
	}
	if rgb.String() != "EEEEEE" {
		t.Errorf("cell colour = %s, want EEEEEE", rgb)
	}
}

// TestGraphicFramePositionAccessors guards a bug that was latent in tables and
// charts alike: a p:graphicFrame has no p:spPr, so the inherited position
// accessors panicked on the missing element. Go has no virtual dispatch, so
// GraphicFrame must restate every one of them.
func TestGraphicFramePositionAccessors(t *testing.T) {
	_, slide := newSlideForTable(t)

	frame, err := slide.Shapes().AddTable(2, 2,
		util.Inches(1), util.Inches(2), util.Inches(4), util.Inches(3))
	if err != nil {
		t.Fatalf("AddTable: %v", err)
	}

	for _, tc := range []struct {
		name string
		got  *util.Length
		want util.Length
	}{
		{"Left", frame.Left(), util.Inches(1)},
		{"Top", frame.Top(), util.Inches(2)},
		{"Width", frame.Width(), util.Inches(4)},
		{"Height", frame.Height(), util.Inches(3)},
	} {
		if tc.got == nil {
			t.Errorf("%s() returned nil, want %d EMU", tc.name, int64(tc.want))
			continue
		}
		if *tc.got != tc.want {
			t.Errorf("%s() = %d, want %d", tc.name, int64(*tc.got), int64(tc.want))
		}
	}

	// Setters must work too, and must not require a p:spPr to exist.
	frame.SetLeft(util.Inches(2))
	frame.SetWidth(util.Inches(5))
	if l := frame.Left(); l == nil || *l != util.Inches(2) {
		t.Errorf("after SetLeft, Left() = %v, want %d", l, int64(util.Inches(2)))
	}
	if w := frame.Width(); w == nil || *w != util.Inches(5) {
		t.Errorf("after SetWidth, Width() = %v, want %d", w, int64(util.Inches(5)))
	}
}
