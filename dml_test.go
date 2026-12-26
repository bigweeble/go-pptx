package pptx_test

import (
	"path/filepath"
	"testing"

	pptx "github.com/bigweeble/go-pptx"
	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/util"
)

// newSlideWithShape returns a presentation, its one slide, and an autoshape on
// it — the starting point for the formatting tests.
func newSlideWithShape(t *testing.T) (*pptx.Presentation, *pptx.Shape_) {
	t.Helper()

	prs, err := pptx.New()
	if err != nil {
		t.Fatalf("New: %v", err)
	}
	layouts, err := prs.SlideLayouts()
	if err != nil {
		t.Fatalf("SlideLayouts: %v", err)
	}
	blank, err := layouts.At(6)
	if err != nil {
		t.Fatalf("layout 6: %v", err)
	}
	slide, err := prs.Slides().Add(blank)
	if err != nil {
		t.Fatalf("Add slide: %v", err)
	}
	shape, err := slide.Shapes().AddShape(enum.MSO_SHAPE_ROUNDED_RECTANGLE,
		util.Inches(1), util.Inches(1), util.Inches(2), util.Inches(1))
	if err != nil {
		t.Fatalf("AddShape: %v", err)
	}
	return prs, shape
}

// TestSolidFillRGB sets a solid fill colour and reads it back.
func TestSolidFillRGB(t *testing.T) {
	_, shape := newSlideWithShape(t)

	fill := shape.Fill()
	fill.Solid()

	color, err := fill.ForeColor()
	if err != nil {
		t.Fatalf("ForeColor: %v", err)
	}
	color.SetRGB(pptx.NewRGBColor(0x3F, 0x2C, 0xDA))

	if ft := fill.Type(); ft == nil || *ft != enum.MSO_FILL_TYPE_SOLID {
		t.Errorf("fill type = %v, want SOLID", ft)
	}
	got, err := color.RGB()
	if err != nil {
		t.Fatalf("RGB: %v", err)
	}
	if got.String() != "3F2CDA" {
		t.Errorf("colour = %s, want 3F2CDA", got)
	}
	if ct := color.Type(); ct == nil || *ct != enum.MSO_COLOR_TYPE_RGB {
		t.Errorf("colour type = %v, want RGB", ct)
	}
}

// TestThemeColor sets a theme colour and reads it back.
func TestThemeColor(t *testing.T) {
	_, shape := newSlideWithShape(t)

	fill := shape.Fill()
	fill.Solid()
	color, err := fill.ForeColor()
	if err != nil {
		t.Fatalf("ForeColor: %v", err)
	}
	if err := color.SetThemeColor(enum.MSO_THEME_COLOR_ACCENT_2); err != nil {
		t.Fatalf("SetThemeColor: %v", err)
	}

	got, err := color.ThemeColor()
	if err != nil {
		t.Fatalf("ThemeColor: %v", err)
	}
	if got != enum.MSO_THEME_COLOR_ACCENT_2 {
		t.Errorf("theme colour = %v, want ACCENT_2", got)
	}
	if ct := color.Type(); ct == nil || *ct != enum.MSO_COLOR_TYPE_SCHEME {
		t.Errorf("colour type = %v, want SCHEME", ct)
	}

	// Switching to an explicit value must replace the theme reference, not sit
	// alongside it — the two are members of the same element group.
	color.SetRGB(pptx.NewRGBColor(0xFF, 0x00, 0x00))
	if ct := color.Type(); ct == nil || *ct != enum.MSO_COLOR_TYPE_RGB {
		t.Errorf("after SetRGB colour type = %v, want RGB", ct)
	}
}

// TestBackgroundFill switches the fill off.
func TestBackgroundFill(t *testing.T) {
	_, shape := newSlideWithShape(t)

	shape.Fill().Background()
	if ft := shape.Fill().Type(); ft == nil || *ft != enum.MSO_FILL_TYPE_BACKGROUND {
		t.Errorf("fill type = %v, want BACKGROUND", ft)
	}
	if _, err := shape.Fill().ForeColor(); err == nil {
		t.Error("ForeColor on a background fill returned no error, want one")
	}
}

// TestLineFormat sets line colour, width and dash style.
func TestLineFormat(t *testing.T) {
	_, shape := newSlideWithShape(t)

	line := shape.Line()
	color, err := line.Color()
	if err != nil {
		t.Fatalf("Line().Color(): %v", err)
	}
	color.SetRGB(pptx.NewRGBColor(0x0A, 0x0B, 0x0C))
	line.SetWidth(util.Pt(2.5))
	if err := line.SetDashStyle(enum.MSO_LINE_DASH_STYLE_DASH); err != nil {
		t.Fatalf("SetDashStyle: %v", err)
	}

	if got := line.Width(); got != util.Pt(2.5) {
		t.Errorf("line width = %d EMU, want %d", int64(got), int64(util.Pt(2.5)))
	}
	if ds := line.DashStyle(); ds == nil || *ds != enum.MSO_LINE_DASH_STYLE_DASH {
		t.Errorf("dash style = %v, want DASH", ds)
	}
	got, err := color.RGB()
	if err != nil {
		t.Fatalf("line colour RGB: %v", err)
	}
	if got.String() != "0A0B0C" {
		t.Errorf("line colour = %s, want 0A0B0C", got)
	}
}

// TestFontColor sets run text colour through the font.
func TestFontColor(t *testing.T) {
	_, shape := newSlideWithShape(t)

	shape.SetText("coloured")
	run := shape.TextFrame().Paragraphs().At(0).Runs().At(0)

	color, err := run.Font().Color()
	if err != nil {
		t.Fatalf("Font().Color(): %v", err)
	}
	color.SetRGB(pptx.NewRGBColor(0xC0, 0x00, 0x00))

	got, err := color.RGB()
	if err != nil {
		t.Fatalf("RGB: %v", err)
	}
	if got.String() != "C00000" {
		t.Errorf("font colour = %s, want C00000", got)
	}
}

// TestFormattingMatchesPython is the parity gate for this layer: build the same
// formatted shape in both libraries and compare what python-pptx reads back
// from the go-pptx file.
func TestFormattingMatchesPython(t *testing.T) {
	prs, shape := newSlideWithShape(t)

	fill := shape.Fill()
	fill.Solid()
	fc, err := fill.ForeColor()
	if err != nil {
		t.Fatalf("ForeColor: %v", err)
	}
	fc.SetRGB(pptx.NewRGBColor(0x3F, 0x2C, 0xDA))

	line := shape.Line()
	lc, err := line.Color()
	if err != nil {
		t.Fatalf("Line().Color(): %v", err)
	}
	lc.SetRGB(pptx.NewRGBColor(0x00, 0x80, 0x40))
	line.SetWidth(util.Pt(3))

	shape.SetText("styled")
	font := shape.TextFrame().Paragraphs().At(0).Runs().At(0).Font()
	font.SetBold(true)
	font.SetSize(util.Pt(24))
	font.SetName("Courier New")

	path := filepath.Join(t.TempDir(), "styled.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
prs = Presentation(sys.argv[1])
sh = prs.slides[0].shapes[0]
run = sh.text_frame.paragraphs[0].runs[0]
print("|".join([
    str(sh.fill.type),
    str(sh.fill.fore_color.rgb),
    str(sh.line.color.rgb),
    str(sh.line.width),
    str(run.font.bold),
    str(run.font.size),
    str(run.font.name),
]))
`, path)

	// python-pptx's BaseEnum.__str__ is "NAME (value)", not the qualified form.
	want := "SOLID (1)|3F2CDA|008040|38100|True|304800|Courier New"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}
