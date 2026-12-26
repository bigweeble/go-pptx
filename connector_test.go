package pptx_test

import (
	"path/filepath"
	"testing"

	pptx "github.com/bigweeble/go-pptx"
	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/util"
)

// TestAddConnector places a connector and reads its endpoints back.
func TestAddConnector(t *testing.T) {
	_, slide := newChartSlide(t)

	conn, err := slide.Shapes().AddConnector(enum.MSO_CONNECTOR_STRAIGHT,
		util.Inches(1), util.Inches(1), util.Inches(4), util.Inches(3))
	if err != nil {
		t.Fatalf("AddConnector: %v", err)
	}

	if got := conn.BeginX(); got != util.Inches(1) {
		t.Errorf("BeginX = %d, want %d", int64(got), int64(util.Inches(1)))
	}
	if got := conn.EndY(); got != util.Inches(3) {
		t.Errorf("EndY = %d, want %d", int64(got), int64(util.Inches(3)))
	}
	if conn.ShapeType() != enum.MSO_SHAPE_TYPE_LINE {
		t.Errorf("shape type = %v, want LINE", conn.ShapeType())
	}
}

// TestConnectorFlips checks that an end point above and left of the start is
// stored as a flipped bounding box rather than a negative extent.
func TestConnectorFlips(t *testing.T) {
	_, slide := newChartSlide(t)

	conn, err := slide.Shapes().AddConnector(enum.MSO_CONNECTOR_STRAIGHT,
		util.Inches(4), util.Inches(3), util.Inches(1), util.Inches(1))
	if err != nil {
		t.Fatalf("AddConnector: %v", err)
	}

	// Endpoints must round-trip even though the box is stored flipped.
	if got := conn.BeginX(); got != util.Inches(4) {
		t.Errorf("BeginX = %d, want %d", int64(got), int64(util.Inches(4)))
	}
	if got := conn.EndX(); got != util.Inches(1) {
		t.Errorf("EndX = %d, want %d", int64(got), int64(util.Inches(1)))
	}
	// The stored extent must be positive.
	if w := conn.Width(); w == nil || *w <= 0 {
		t.Errorf("stored width = %v, want a positive extent", w)
	}
}

// TestConnectorReadBackByPython checks python-pptx sees the same endpoints.
func TestConnectorReadBackByPython(t *testing.T) {
	prs, slide := newChartSlide(t)

	conn, err := slide.Shapes().AddConnector(enum.MSO_CONNECTOR_STRAIGHT,
		util.Inches(1), util.Inches(2), util.Inches(5), util.Inches(1))
	if err != nil {
		t.Fatalf("AddConnector: %v", err)
	}
	line := conn.Line()
	color, err := line.Color()
	if err != nil {
		t.Fatalf("Line().Color(): %v", err)
	}
	color.SetRGB(pptx.NewRGBColor(0xFF, 0x00, 0x00))
	line.SetWidth(util.Pt(2))

	path := filepath.Join(t.TempDir(), "conn.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
c = Presentation(sys.argv[1]).slides[0].shapes[0]
print("|".join([
    str(c.shape_type), str(c.begin_x), str(c.begin_y),
    str(c.end_x), str(c.end_y), str(c.line.width), str(c.line.color.rgb)]))
`, path)

	want := "LINE (9)|914400|1828800|4572000|914400|25400|FF0000"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestShapeHyperlink sets a click hyperlink on a shape.
func TestShapeHyperlink(t *testing.T) {
	prs, slide := newChartSlide(t)

	box := slide.Shapes().AddTextbox(
		util.Inches(1), util.Inches(1), util.Inches(3), util.Inches(1))
	box.SetText("Visit")

	if err := box.Hyperlink().SetAddress("https://example.com/docs"); err != nil {
		t.Fatalf("SetAddress: %v", err)
	}
	if got := box.Hyperlink().Address(); got != "https://example.com/docs" {
		t.Errorf("address = %q, want %q", got, "https://example.com/docs")
	}
	if got := box.ClickAction().ActionType(); got != enum.PP_ACTION_TYPE_HYPERLINK {
		t.Errorf("action type = %v, want HYPERLINK", got)
	}

	path := filepath.Join(t.TempDir(), "link.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
sh = Presentation(sys.argv[1]).slides[0].shapes[0]
print("%s|%s" % (sh.click_action.hyperlink.address, str(sh.click_action.action)))
`, path)

	want := "https://example.com/docs|HYPERLINK (7)"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestRunHyperlink sets a hyperlink on a text run.
func TestRunHyperlink(t *testing.T) {
	prs, slide := newChartSlide(t)

	box := slide.Shapes().AddTextbox(
		util.Inches(1), util.Inches(1), util.Inches(4), util.Inches(1))
	box.SetText("click here")
	run := box.TextFrame().Paragraphs().At(0).Runs().At(0)

	if err := run.Hyperlink().SetAddress("https://example.org"); err != nil {
		t.Fatalf("SetAddress: %v", err)
	}

	path := filepath.Join(t.TempDir(), "runlink.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
run = Presentation(sys.argv[1]).slides[0].shapes[0].text_frame.paragraphs[0].runs[0]
print(run.hyperlink.address or "")
`, path)

	if got != "https://example.org" {
		t.Errorf("python-pptx read address %q, want %q", got, "https://example.org")
	}
}

// TestClickActionTargetSlide makes a shape jump to another slide.
func TestClickActionTargetSlide(t *testing.T) {
	prs, slide := newChartSlide(t)
	layouts, _ := prs.SlideLayouts()
	blank, _ := layouts.At(6)
	second, err := prs.Slides().Add(blank)
	if err != nil {
		t.Fatalf("Add second slide: %v", err)
	}

	box := slide.Shapes().AddTextbox(0, 0, util.Inches(2), util.Inches(1))
	if err := box.ClickAction().SetTargetSlide(second); err != nil {
		t.Fatalf("SetTargetSlide: %v", err)
	}

	if got := box.ClickAction().ActionType(); got != enum.PP_ACTION_TYPE_NAMED_SLIDE {
		t.Errorf("action type = %v, want NAMED_SLIDE", got)
	}

	path := filepath.Join(t.TempDir(), "jump.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
prs = Presentation(sys.argv[1])
sh = prs.slides[0].shapes[0]
print("%s|%s" % (str(sh.click_action.action), sh.click_action.target_slide.slide_id))
`, path)

	if got == "" {
		t.Fatal("python-pptx produced no output")
	}
	wantPrefix := "NAMED_SLIDE (101)|"
	if len(got) < len(wantPrefix) || got[:len(wantPrefix)] != wantPrefix {
		t.Errorf("python-pptx read back %q, want it to start with %q", got, wantPrefix)
	}
}
