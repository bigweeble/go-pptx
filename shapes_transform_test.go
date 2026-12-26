package pptx_test

import (
	"testing"

	pptx "github.com/bigweeble/go-pptx"
	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/util"
)

// Every shape type reaches its transform through the same inherited accessors,
// but the transform lives in a different element for each: `p:spPr/a:xfrm` for
// autoshapes, `p:grpSpPr/a:xfrm` for groups, a direct `p:xfrm` for graphic
// frames. A group shape read through the base accessors used to panic on the
// `p:spPr` it does not have, and only some accessors had been corrected — so
// this exercises the full cross product rather than the case that surfaced it.
func TestEveryShapeTypeRoundTripsItsTransform(t *testing.T) {
	shapes := func(t *testing.T) *pptx.SlideShapes {
		t.Helper()
		prs, err := pptx.New()
		if err != nil {
			t.Fatal(err)
		}
		layouts, err := prs.SlideLayouts()
		if err != nil {
			t.Fatal(err)
		}
		blank, err := layouts.At(6)
		if err != nil {
			t.Fatal(err)
		}
		slide, err := prs.Slides().Add(blank)
		if err != nil {
			t.Fatal(err)
		}
		return slide.Shapes()
	}

	cases := []struct {
		name string
		// make returns a shape positioned by the caller, exercising the setters
		// on the way in and the getters on the way out.
		make func(t *testing.T, s *pptx.SlideShapes) pptx.Shape
	}{
		{"autoshape", func(t *testing.T, s *pptx.SlideShapes) pptx.Shape {
			sh, err := s.AddShape(enum.MSO_SHAPE_ROUNDED_RECTANGLE,
				util.Inches(1), util.Inches(1), util.Inches(2), util.Inches(1))
			if err != nil {
				t.Fatal(err)
			}
			return sh
		}},
		{"textbox", func(t *testing.T, s *pptx.SlideShapes) pptx.Shape {
			return s.AddTextbox(util.Inches(1), util.Inches(1), util.Inches(2), util.Inches(1))
		}},
		{"connector", func(t *testing.T, s *pptx.SlideShapes) pptx.Shape {
			c, err := s.AddConnector(enum.MSO_CONNECTOR_STRAIGHT,
				util.Inches(1), util.Inches(1), util.Inches(3), util.Inches(2))
			if err != nil {
				t.Fatal(err)
			}
			return c
		}},
		{"group", func(t *testing.T, s *pptx.SlideShapes) pptx.Shape {
			return s.AddGroupShape()
		}},
		{"table", func(t *testing.T, s *pptx.SlideShapes) pptx.Shape {
			f, err := s.AddTable(2, 2, util.Inches(1), util.Inches(1), util.Inches(4), util.Inches(2))
			if err != nil {
				t.Fatal(err)
			}
			return f
		}},
	}

	for _, tc := range cases {
		t.Run(tc.name, func(t *testing.T) {
			shape := tc.make(t, shapes(t))

			// Setters first: a shape may start with no transform at all, and
			// the setters are the half that was still reading `p:spPr`.
			shape.SetLeft(util.Inches(2))
			shape.SetTop(util.Inches(3))
			shape.SetWidth(util.Inches(4))
			shape.SetHeight(util.Inches(5))
			shape.SetRotation(45)

			for _, got := range []struct {
				what string
				have *util.Length
				want util.Length
			}{
				{"left", shape.Left(), util.Inches(2)},
				{"top", shape.Top(), util.Inches(3)},
				{"width", shape.Width(), util.Inches(4)},
				{"height", shape.Height(), util.Inches(5)},
			} {
				if got.have == nil {
					t.Errorf("%s is nil after being set", got.what)
					continue
				}
				if *got.have != got.want {
					t.Errorf("%s = %d, want %d", got.what, *got.have, got.want)
				}
			}

			if r := shape.Rotation(); r != 45 {
				t.Errorf("rotation = %v, want 45", r)
			}
		})
	}
}

// A shape with no transform reports nil rather than panicking or reporting
// zero, since nil is how an inherited position is distinguished from an
// explicit one at the origin.
func TestShapeWithoutTransformReportsNil(t *testing.T) {
	prs, err := pptx.New()
	if err != nil {
		t.Fatal(err)
	}
	layouts, err := prs.SlideLayouts()
	if err != nil {
		t.Fatal(err)
	}
	blank, err := layouts.At(6)
	if err != nil {
		t.Fatal(err)
	}
	slide, err := prs.Slides().Add(blank)
	if err != nil {
		t.Fatal(err)
	}

	// A freshly added group has no `a:xfrm` until something is placed in it.
	grp := slide.Shapes().AddGroupShape()
	if l := grp.Left(); l != nil {
		t.Errorf("Left() = %d on a group with no transform, want nil", *l)
	}
	if r := grp.Rotation(); r != 0 {
		t.Errorf("Rotation() = %v with no transform, want 0", r)
	}
}
