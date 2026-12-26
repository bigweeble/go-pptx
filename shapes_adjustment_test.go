package pptx_test

import (
	"fmt"
	"path/filepath"
	"strings"
	"testing"

	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/util"
)

// TestAdjustmentDefaultsMatchPythonPptx compares the untouched adjustment
// values of a spread of shape types.
//
// The defaults come from the shape type, not the XML: a new shape carries no
// `a:gd` at all, so a reader that only looks at the element reports nothing.
func TestAdjustmentDefaultsMatchPythonPptx(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	shapes := []struct {
		name string
		t    enum.MSO_SHAPE
		py   string
	}{
		{"rounded_rect", enum.MSO_SHAPE_ROUNDED_RECTANGLE, "ROUNDED_RECTANGLE"},
		{"chevron", enum.MSO_SHAPE_CHEVRON, "CHEVRON"},
		{"callout", enum.MSO_SHAPE_BALLOON, "BALLOON"},
		{"bent_arrow", enum.MSO_SHAPE_BENT_ARROW, "BENT_ARROW"},
		{"rectangle", enum.MSO_SHAPE_RECTANGLE, "RECTANGLE"},
	}

	for _, tc := range shapes {
		t.Run(tc.name, func(t *testing.T) {
			_, slide := newChartSlide(t)
			shape, err := slide.Shapes().AddShape(tc.t,
				util.Inches(1), util.Inches(1), util.Inches(2), util.Inches(1))
			if err != nil {
				t.Fatal(err)
			}

			adj := shape.Adjustments()
			var parts []string
			for i := 0; i < adj.Len(); i++ {
				v, err := adj.At(i)
				if err != nil {
					t.Fatal(err)
				}
				parts = append(parts, fmt.Sprintf("%g", v))
			}
			got := fmt.Sprintf("%d:%s", adj.Len(), strings.Join(parts, ","))

			want := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

prs = Presentation()
slide = prs.slides.add_slide(prs.slide_layouts[6])
shape = slide.shapes.add_shape(getattr(MSO_SHAPE, sys.argv[1]),
                               Inches(1), Inches(1), Inches(2), Inches(1))
adj = shape.adjustments
sys.stdout.write("%d:%s" % (len(adj), ",".join("%g" % adj[i] for i in range(len(adj)))))
`, tc.py)

			if got != want {
				t.Errorf("adjustments for %s: go %q, python %q", tc.name, got, want)
			}
		})
	}
}

// TestAdjustmentSetReadBackByPython checks a written value survives to the file
// and that the other handles are written too.
func TestAdjustmentSetReadBackByPython(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, slide := newChartSlide(t)
	shape, err := slide.Shapes().AddShape(enum.MSO_SHAPE_BALLOON,
		util.Inches(1), util.Inches(1), util.Inches(3), util.Inches(2))
	if err != nil {
		t.Fatal(err)
	}
	adj := shape.Adjustments()
	if adj.Len() != 3 {
		t.Fatalf("a rounded rectangular callout should have 3 adjustments, got %d", adj.Len())
	}
	if err := adj.Set(1, 0.25); err != nil {
		t.Fatal(err)
	}

	path := filepath.Join(t.TempDir(), "adj.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatal(err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
shape = Presentation(sys.argv[1]).slides[0].shapes[0]
adj = shape.adjustments
gds = shape._element.spPr.prstGeom.gd_lst
print("%s|%d|%s" % (
    ",".join("%g" % adj[i] for i in range(len(adj))),
    len(gds),
    ",".join(gd.name for gd in gds)))
`, path)

	// All three guides are written, not just the one that changed: PowerPoint
	// reads them positionally as well as by name.
	want := "-0.20833,0.25,0.16667|3|adj1,adj2,adj3"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestAdjustmentRoundTripsThroughGo checks the reader sees what the writer
// wrote, including a value outside the nominal 0..1 range.
func TestAdjustmentRoundTripsThroughGo(t *testing.T) {
	_, slide := newChartSlide(t)
	shape, err := slide.Shapes().AddShape(enum.MSO_SHAPE_ROUNDED_RECTANGLE,
		util.Inches(1), util.Inches(1), util.Inches(2), util.Inches(1))
	if err != nil {
		t.Fatal(err)
	}

	// Negative and greater-than-one values are legal at extreme proportions,
	// so nothing should clamp them.
	for _, v := range []float64{0.0, 0.5, 1.0, -0.25, 1.75} {
		if err := shape.Adjustments().Set(0, v); err != nil {
			t.Fatal(err)
		}
		got, err := shape.Adjustments().At(0)
		if err != nil {
			t.Fatal(err)
		}
		if got != v {
			t.Errorf("set %g, read back %g", v, got)
		}
	}
}

// TestAdjustmentAbsentAndOutOfRange covers the shapes that have none.
func TestAdjustmentAbsentAndOutOfRange(t *testing.T) {
	_, slide := newChartSlide(t)

	// A text box has no preset geometry adjustments.
	box := slide.Shapes().AddTextbox(0, 0, util.Inches(2), util.Inches(1))
	if got := box.Adjustments().Len(); got != 0 {
		t.Errorf("a textbox reports %d adjustments, want 0", got)
	}

	rect, err := slide.Shapes().AddShape(enum.MSO_SHAPE_RECTANGLE,
		0, 0, util.Inches(2), util.Inches(1))
	if err != nil {
		t.Fatal(err)
	}
	if got := rect.Adjustments().Len(); got != 0 {
		t.Errorf("a plain rectangle reports %d adjustments, want 0", got)
	}
	if _, err := rect.Adjustments().At(0); err == nil {
		t.Error("indexing an empty adjustment collection should report an error")
	}

	round, err := slide.Shapes().AddShape(enum.MSO_SHAPE_ROUNDED_RECTANGLE,
		0, 0, util.Inches(2), util.Inches(1))
	if err != nil {
		t.Fatal(err)
	}
	if err := round.Adjustments().Set(5, 0.5); err == nil {
		t.Error("setting an out-of-range adjustment should report an error")
	}
}
