package pptx_test

import (
	"os"
	"path/filepath"
	"testing"

	pptx "github.com/bigweeble/go-pptx"
	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/internal/pyexec"
)

// testPNG returns the bytes of a small wide PNG.
//
// It is wider than the picture placeholder it goes into, so the crop-to-fit
// path actually has something to crop.
func testPNG(t *testing.T) []byte {
	t.Helper()
	blob, err := os.ReadFile(makePNG(t, "insert.png", 400, 100, 72))
	if err != nil {
		t.Fatal(err)
	}
	return blob
}

// slideOnLayout adds a slide on the given layout and returns both.
func slideOnLayout(t *testing.T, idx int) (*pptx.Presentation, *pptx.Slide) {
	t.Helper()
	prs, err := pptx.New()
	if err != nil {
		t.Fatal(err)
	}
	layouts, err := prs.SlideLayouts()
	if err != nil {
		t.Fatal(err)
	}
	layout, err := layouts.At(idx)
	if err != nil {
		t.Fatal(err)
	}
	slide, err := prs.Slides().Add(layout)
	if err != nil {
		t.Fatal(err)
	}
	return prs, slide
}

// phWithIdx returns the slide placeholder having the given idx.
func phWithIdx(t *testing.T, slide *pptx.Slide, idx int) *pptx.Shape_ {
	t.Helper()
	sh, err := slide.Placeholders().Get(idx)
	if err != nil {
		t.Fatalf("placeholder idx %d: %v", idx, err)
	}
	shape, ok := sh.(*pptx.Shape_)
	if !ok {
		t.Fatalf("placeholder idx %d is %T, want *pptx.Shape_", idx, sh)
	}
	return shape
}

// TestInsertPictureReadBackByPython fills a picture placeholder and has
// python-pptx confirm the result is still a placeholder holding the image.
//
// The distinguishing detail is that the inserted `p:pic` carries NO transform:
// it keeps inheriting position and size from the layout, so the picture moves
// if the layout does. Freezing the resolved values instead would look right in
// the saved file and break that link.
func TestInsertPictureReadBackByPython(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	// Layout 8 is "Picture with Caption"; idx 1 is its picture placeholder.
	prs, slide := slideOnLayout(t, 8)
	ph := phWithIdx(t, slide, 1)

	pic, err := ph.InsertPictureFromBytes(testPNG(t), "shot.png")
	if err != nil {
		t.Fatalf("InsertPicture: %v", err)
	}
	if !pic.IsPlaceholder() {
		t.Error("the inserted picture should still be a placeholder")
	}

	path := filepath.Join(t.TempDir(), "insertpic.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
from pptx.util import Emu
slide = Presentation(sys.argv[1]).slides[0]
ph = slide.placeholders[1]
srcRect = ph._element.blipFill.srcRect
crop = "none" if srcRect is None else "cropped"
print("%s|%s|%s|%s|%s" % (
    type(ph).__name__, ph.shape_type, ph.image.content_type, crop,
    ph._element.spPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}xfrm") is not None))
`, path)

	want := "PlaceholderPicture|PLACEHOLDER (14)|image/png|cropped|False"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestInsertTableReadBackByPython fills a content placeholder with a table.
func TestInsertTableReadBackByPython(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, slide := slideOnLayout(t, 1)
	ph := phWithIdx(t, slide, 1)

	frame, err := ph.InsertTable(3, 4)
	if err != nil {
		t.Fatalf("InsertTable: %v", err)
	}
	if !frame.HasTable() {
		t.Error("the inserted frame should contain a table")
	}

	path := filepath.Join(t.TempDir(), "inserttable.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
slide = Presentation(sys.argv[1]).slides[0]
ph = slide.placeholders[1]
tbl = ph.table
print("%s|%s|%d|%d|%s|%s" % (
    type(ph).__name__, ph.shape_type, len(tbl.rows), len(tbl.columns),
    ph.width, ph.height))
`, path)

	// Two details worth stating. Height is rows * 370840, the reference's
	// per-row constant, NOT the placeholder's own height. And the shape type
	// reads as TABLE rather than PLACEHOLDER: python-pptx's insert_table
	// docstring claims the latter "unconditionally", but
	// PlaceholderGraphicFrame does not override shape_type, so the graphic
	// frame's own answer stands. This was measured, not taken from the docs.
	want := "PlaceholderGraphicFrame|TABLE (19)|3|4|8229600|1112520"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestInsertChartReadBackByPython fills a content placeholder with a chart.
func TestInsertChartReadBackByPython(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, slide := slideOnLayout(t, 1)
	ph := phWithIdx(t, slide, 1)

	frame, err := ph.InsertChart(enum.XL_CHART_TYPE_COLUMN_CLUSTERED, sampleChartData())
	if err != nil {
		t.Fatalf("InsertChart: %v", err)
	}
	if !frame.HasChart() {
		t.Error("the inserted frame should contain a chart")
	}

	path := filepath.Join(t.TempDir(), "insertchart.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
slide = Presentation(sys.argv[1]).slides[0]
ph = slide.placeholders[1]
chart = ph.chart
print("%s|%s|%s|%d|%s" % (
    type(ph).__name__, ph.shape_type, chart.chart_type,
    len(chart.plots[0].series), ph.width))
`, path)

	// CHART rather than PLACEHOLDER for the same reason as the table above;
	// two series because that is what sampleChartData carries.
	want := "PlaceholderGraphicFrame|CHART (3)|COLUMN_CLUSTERED (51)|2|8229600"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestInsertReplacesRatherThanAdds checks the placeholder count is unchanged.
//
// The new element takes the old one's place; appending it instead would leave
// the empty placeholder behind and show both on the slide.
func TestInsertReplacesRatherThanAdds(t *testing.T) {
	_, slide := slideOnLayout(t, 1)
	before := slide.Placeholders().Len()
	beforeShapes := slide.Shapes().Len()

	ph := phWithIdx(t, slide, 1)
	if _, err := ph.InsertTable(2, 2); err != nil {
		t.Fatalf("InsertTable: %v", err)
	}

	if got := slide.Placeholders().Len(); got != before {
		t.Errorf("placeholder count = %d after insert, want %d", got, before)
	}
	if got := slide.Shapes().Len(); got != beforeShapes {
		t.Errorf("shape count = %d after insert, want %d", got, beforeShapes)
	}
}

// TestInsertRejectsWrongTarget checks the guards, since inserting into an
// unrelated shape would silently produce a file PowerPoint cannot show.
func TestInsertRejectsWrongTarget(t *testing.T) {
	_, slide := slideOnLayout(t, 6) // blank

	box := slide.Shapes().AddTextbox(0, 0, 914400, 914400)
	if _, err := box.InsertTable(2, 2); err == nil {
		t.Error("InsertTable on a non-placeholder should be rejected")
	}
	if _, err := box.InsertChart(enum.XL_CHART_TYPE_PIE, sampleChartData()); err == nil {
		t.Error("InsertChart on a non-placeholder should be rejected")
	}
	if _, err := box.InsertPictureFromBytes(testPNG(t), "x.png"); err == nil {
		t.Error("InsertPicture on a non-placeholder should be rejected")
	}

	// A title placeholder holds text, not a table.
	_, slide2 := slideOnLayout(t, 1)
	title, ok := slide2.Shapes().Title().(*pptx.Shape_)
	if !ok {
		t.Fatalf("title is %T", slide2.Shapes().Title())
	}
	if _, err := title.InsertTable(2, 2); err == nil {
		t.Error("InsertTable into a title placeholder should be rejected")
	}
}

// TestFillCroppingCentresTheImage checks the crop is symmetric and on the right
// axis, since a one-sided crop would shift the subject off centre.
func TestFillCroppingCentresTheImage(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, slide := slideOnLayout(t, 8)
	ph := phWithIdx(t, slide, 1)
	if _, err := ph.InsertPictureFromBytes(testPNG(t), "shot.png"); err != nil {
		t.Fatalf("InsertPicture: %v", err)
	}

	path := filepath.Join(t.TempDir(), "crop.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
ph = Presentation(sys.argv[1]).slides[0].placeholders[1]
print("%s|%s|%s|%s" % (ph.crop_left, ph.crop_top, ph.crop_right, ph.crop_bottom))
`, path)

	parts := splitPipe(got)
	if len(parts) != 4 {
		t.Fatalf("unexpected crop output %q", got)
	}
	if parts[0] != parts[2] {
		t.Errorf("left crop %s != right crop %s; the image is not centred", parts[0], parts[2])
	}
	if parts[1] != parts[3] {
		t.Errorf("top crop %s != bottom crop %s; the image is not centred", parts[1], parts[3])
	}
	// Only one axis is ever cropped.
	if parts[0] != "0.0" && parts[1] != "0.0" {
		t.Errorf("both axes cropped (%s, %s); only the overflowing one should be", parts[0], parts[1])
	}
}

func splitPipe(s string) []string {
	var out []string
	cur := ""
	for _, r := range s {
		if r == '|' {
			out = append(out, cur)
			cur = ""
			continue
		}
		cur += string(r)
	}
	return append(out, cur)
}
