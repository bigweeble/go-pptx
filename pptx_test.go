package pptx_test

import (
	"path/filepath"
	"strconv"
	"strings"
	"testing"

	pptx "github.com/bigweeble/go-pptx"
	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/util"
)

// TestNewPresentation checks the default template loads and exposes the layouts
// and slide size python-pptx reports for it.
func TestNewPresentation(t *testing.T) {
	prs, err := pptx.New()
	if err != nil {
		t.Fatalf("New: %v", err)
	}

	if got := prs.Slides().Len(); got != 0 {
		t.Errorf("new presentation has %d slides, want 0", got)
	}
	if got := prs.SlideMasters().Len(); got != 1 {
		t.Errorf("new presentation has %d slide masters, want 1", got)
	}

	layouts, err := prs.SlideLayouts()
	if err != nil {
		t.Fatalf("SlideLayouts: %v", err)
	}
	if got := layouts.Len(); got != 11 {
		t.Errorf("default template has %d layouts, want 11", got)
	}

	w, h := prs.SlideWidth(), prs.SlideHeight()
	if w == nil || h == nil {
		t.Fatal("default template has no slide size")
	}
	if int64(*w) != 9144000 || int64(*h) != 6858000 {
		t.Errorf("slide size = %dx%d EMU, want 9144000x6858000", int64(*w), int64(*h))
	}
}

// TestLayoutNamesMatchPython compares the layout names go-pptx reads from the
// default template against python-pptx's view of the same file.
func TestLayoutNamesMatchPython(t *testing.T) {
	prs, err := pptx.New()
	if err != nil {
		t.Fatalf("New: %v", err)
	}
	layouts, err := prs.SlideLayouts()
	if err != nil {
		t.Fatalf("SlideLayouts: %v", err)
	}

	var got []string
	for layout := range layouts.All() {
		got = append(got, layout.Name())
	}

	want := strings.Split(pyexec.Run(t, `
from pptx import Presentation
prs = Presentation()
print("\n".join(l.name for l in prs.slide_layouts))
`), "\n")

	if len(got) != len(want) {
		t.Fatalf("go found %d layouts, python found %d\ngo: %v\npy: %v",
			len(got), len(want), got, want)
	}
	for i := range got {
		if got[i] != want[i] {
			t.Errorf("layout %d: go = %q, python = %q", i, got[i], want[i])
		}
	}
}

// TestAddSlideAndText builds the canonical python-pptx example and checks the
// resulting object model.
func TestAddSlideAndText(t *testing.T) {
	prs, err := pptx.New()
	if err != nil {
		t.Fatalf("New: %v", err)
	}
	layouts, err := prs.SlideLayouts()
	if err != nil {
		t.Fatalf("SlideLayouts: %v", err)
	}
	blank, err := layouts.At(6) // "Blank" in the default template
	if err != nil {
		t.Fatalf("layout 6: %v", err)
	}

	slide, err := prs.Slides().Add(blank)
	if err != nil {
		t.Fatalf("Slides().Add: %v", err)
	}
	if got := prs.Slides().Len(); got != 1 {
		t.Fatalf("presentation has %d slides after Add, want 1", got)
	}

	box := slide.Shapes().AddTextbox(
		util.Inches(1), util.Inches(2), util.Inches(4), util.Inches(1))
	box.SetText("Hello, World!")

	if got := box.Text(); got != "Hello, World!" {
		t.Errorf("textbox text = %q, want %q", got, "Hello, World!")
	}
	if got := box.ShapeType(); got != enum.MSO_SHAPE_TYPE_TEXT_BOX {
		t.Errorf("shape type = %v, want TEXT_BOX", got)
	}
	if left := box.Left(); left == nil || int64(*left) != 914400 {
		t.Errorf("textbox left = %v, want 914400 EMU", left)
	}

	if got := slide.Shapes().Len(); got != 1 {
		t.Errorf("slide has %d shapes, want 1", got)
	}
}

// TestAddAutoShape checks preset geometry and the generated shape spec.
func TestAddAutoShape(t *testing.T) {
	prs, _ := pptx.New()
	layouts, _ := prs.SlideLayouts()
	blank, _ := layouts.At(6)
	slide, err := prs.Slides().Add(blank)
	if err != nil {
		t.Fatalf("Add slide: %v", err)
	}

	shape, err := slide.Shapes().AddShape(enum.MSO_SHAPE_ROUNDED_RECTANGLE,
		util.Inches(1), util.Inches(1), util.Inches(2), util.Inches(1))
	if err != nil {
		t.Fatalf("AddShape: %v", err)
	}

	if got := shape.ShapeType(); got != enum.MSO_SHAPE_TYPE_AUTO_SHAPE {
		t.Errorf("shape type = %v, want AUTO_SHAPE", got)
	}
	st, ok := shape.AutoShapeType()
	if !ok {
		t.Fatal("shape reports no auto shape type")
	}
	if st != enum.MSO_SHAPE_ROUNDED_RECTANGLE {
		t.Errorf("auto shape type = %v, want ROUNDED_RECTANGLE", st)
	}
	if !strings.HasPrefix(shape.Name(), "Rounded Rectangle") {
		t.Errorf("shape name = %q, want it to start with %q", shape.Name(), "Rounded Rectangle")
	}
}

// TestSlideFromTitleLayoutHasPlaceholders checks that adding a slide clones the
// layout's placeholders, which is what makes a title slide usable.
func TestSlideFromTitleLayoutHasPlaceholders(t *testing.T) {
	prs, _ := pptx.New()
	layouts, _ := prs.SlideLayouts()
	title, err := layouts.At(0) // "Title Slide"
	if err != nil {
		t.Fatalf("layout 0: %v", err)
	}

	slide, err := prs.Slides().Add(title)
	if err != nil {
		t.Fatalf("Add slide: %v", err)
	}

	if got := slide.Placeholders().Len(); got != 2 {
		t.Errorf("title slide has %d placeholders, want 2 (title, subtitle)", got)
	}

	titleShape := slide.Shapes().Title()
	if titleShape == nil {
		t.Fatal("title slide has no title placeholder")
	}
	if !titleShape.IsPlaceholder() {
		t.Error("title shape does not report itself as a placeholder")
	}
}

// TestPlaceholderCountsMatchPython compares placeholder counts per layout
// against python-pptx, which exercises the whole placeholder-cloning path.
func TestPlaceholderCountsMatchPython(t *testing.T) {
	prs, _ := pptx.New()
	layouts, _ := prs.SlideLayouts()

	var got []string
	for i := 0; i < layouts.Len(); i++ {
		layout, err := layouts.At(i)
		if err != nil {
			t.Fatalf("layout %d: %v", i, err)
		}
		slide, err := prs.Slides().Add(layout)
		if err != nil {
			t.Fatalf("adding slide from layout %d: %v", i, err)
		}
		got = append(got, strconv.Itoa(slide.Placeholders().Len()))
	}

	want := strings.Split(pyexec.Run(t, `
from pptx import Presentation
prs = Presentation()
out = []
for layout in prs.slide_layouts:
    slide = prs.slides.add_slide(layout)
    out.append(str(len(slide.placeholders)))
print("\n".join(out))
`), "\n")

	if len(got) != len(want) {
		t.Fatalf("go produced %d rows, python %d", len(got), len(want))
	}
	for i := range got {
		if got[i] != want[i] {
			t.Errorf("layout %d: go cloned %s placeholders, python cloned %s",
				i, got[i], want[i])
		}
	}
}

// TestSaveAndReopen checks a presentation written by go-pptx reads back
// correctly, and that python-pptx can open it too.
func TestSaveAndReopen(t *testing.T) {
	prs, _ := pptx.New()
	layouts, _ := prs.SlideLayouts()
	blank, _ := layouts.At(6)

	slide, err := prs.Slides().Add(blank)
	if err != nil {
		t.Fatalf("Add slide: %v", err)
	}
	box := slide.Shapes().AddTextbox(
		util.Inches(1), util.Inches(2), util.Inches(4), util.Inches(1))
	box.SetText("Round trip")

	path := filepath.Join(t.TempDir(), "out.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	// Re-open with go-pptx.
	reopened, err := pptx.Open(path)
	if err != nil {
		t.Fatalf("Open: %v", err)
	}
	if got := reopened.Slides().Len(); got != 1 {
		t.Fatalf("reopened presentation has %d slides, want 1", got)
	}
	reSlide := reopened.Slides().At(0)
	if got := reSlide.Shapes().Len(); got != 1 {
		t.Fatalf("reopened slide has %d shapes, want 1", got)
	}

	// python-pptx must be able to read it and see the same text. This is the
	// real interoperability check: it exercises the content types, the
	// relationship graph and the XML in one pass.
	out := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
prs = Presentation(sys.argv[1])
slide = prs.slides[0]
texts = [sh.text_frame.text for sh in slide.shapes if sh.has_text_frame]
print("%d|%d|%s" % (len(prs.slides), len(slide.shapes), ";".join(texts)))
`, path)

	if out != "1|1|Round trip" {
		t.Errorf("python-pptx read back %q, want %q", out, "1|1|Round trip")
	}
}

// TestOpenRejectsNonPowerPointFile checks the content-type guard.
func TestOpenRejectsNonPowerPointFile(t *testing.T) {
	if _, err := pptx.OpenBytes([]byte("not a zip file at all")); err == nil {
		t.Error("OpenBytes accepted a non-package, want an error")
	}
}
