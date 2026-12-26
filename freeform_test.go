package pptx_test

import (
	"path/filepath"
	"testing"

	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/util"
)

// TestFreeformTriangle builds a closed triangle and checks its geometry.
func TestFreeformTriangle(t *testing.T) {
	_, slide := newChartSlide(t)

	// Draw in inch-sized units: one local unit is one inch.
	builder := slide.Shapes().BuildFreeform(0, 0, util.Inches(1), util.Inches(1))
	builder.AddLineSegments([][2]float64{{2, 0}, {1, 2}}, true)

	shape, err := builder.ConvertToShape(util.Inches(1), util.Inches(1))
	if err != nil {
		t.Fatalf("ConvertToShape: %v", err)
	}

	if !shape.IsFreeform() {
		t.Error("shape does not report custom geometry")
	}
	if shape.ShapeType() != enum.MSO_SHAPE_TYPE_FREEFORM {
		t.Errorf("shape type = %v, want FREEFORM", shape.ShapeType())
	}
	// The drawing spans 0..2 in x and 0..2 in y.
	if w := shape.Width(); w == nil || *w != util.Inches(2) {
		t.Errorf("width = %v, want %d EMU", w, int64(util.Inches(2)))
	}
	if h := shape.Height(); h == nil || *h != util.Inches(2) {
		t.Errorf("height = %v, want %d EMU", h, int64(util.Inches(2)))
	}
	// Origin offset applies on top of the drawing's own extent, which starts
	// at the local origin here.
	if l := shape.Left(); l == nil || *l != util.Inches(1) {
		t.Errorf("left = %v, want %d EMU", l, int64(util.Inches(1)))
	}
}

// TestFreeformNegativeCoordinates checks that a drawing extending left and
// above the local origin is positioned by its own bounding box.
func TestFreeformNegativeCoordinates(t *testing.T) {
	_, slide := newChartSlide(t)

	builder := slide.Shapes().BuildFreeform(0, 0, util.Inches(1), util.Inches(1))
	builder.AddLineSegments([][2]float64{{-1, -1}, {1, 1}}, true)

	shape, err := builder.ConvertToShape(util.Inches(3), util.Inches(3))
	if err != nil {
		t.Fatalf("ConvertToShape: %v", err)
	}

	// The drawing spans -1..1, so its offset is -1 inch from the origin.
	if l := shape.Left(); l == nil || *l != util.Inches(2) {
		t.Errorf("left = %v, want %d EMU (origin 3in minus 1in offset)",
			l, int64(util.Inches(2)))
	}
	if w := shape.Width(); w == nil || *w != util.Inches(2) {
		t.Errorf("width = %v, want %d EMU", w, int64(util.Inches(2)))
	}
}

// TestFreeformReadBackByPython checks python-pptx sees the freeform shape.
func TestFreeformReadBackByPython(t *testing.T) {
	prs, slide := newChartSlide(t)

	builder := slide.Shapes().BuildFreeform(0, 0, util.Inches(1), util.Inches(1))
	builder.AddLineSegments([][2]float64{{3, 0}, {3, 2}, {0, 2}}, true)

	if _, err := builder.ConvertToShape(util.Inches(1), util.Inches(1)); err != nil {
		t.Fatalf("ConvertToShape: %v", err)
	}

	path := filepath.Join(t.TempDir(), "freeform.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
sh = Presentation(sys.argv[1]).slides[0].shapes[0]
print("|".join([str(sh.shape_type), str(sh.left), str(sh.top),
                str(sh.width), str(sh.height)]))
`, path)

	want := "FREEFORM (5)|914400|914400|2743200|1828800"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestFreeformRequiresOperations checks the guard on an empty builder.
func TestFreeformRequiresOperations(t *testing.T) {
	_, slide := newChartSlide(t)
	builder := slide.Shapes().BuildFreeform(0, 0, util.Inches(1), util.Inches(1))
	if _, err := builder.ConvertToShape(0, 0); err == nil {
		t.Error("ConvertToShape on an empty builder succeeded, want an error")
	}
}
