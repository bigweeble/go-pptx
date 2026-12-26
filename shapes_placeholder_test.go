package pptx_test

import (
	"fmt"
	"strings"
	"testing"

	pptx "github.com/bigweeble/go-pptx"
	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/util"
)

// A placeholder rarely carries its own position or size. The values a user sees
// come from the layout placeholder with the same idx, and where the layout is
// silent too, from the master placeholder of the corresponding type. In the
// bundled template every placeholder is silent and all four values come from
// the master, so a reader that stops at the element itself reports nothing at
// all — which is what this library did before these tests existed.

// lengthOrNone renders a *util.Length the way Python prints an Emu or None.
func lengthOrNone(v *util.Length) string {
	if v == nil {
		return "None"
	}
	return fmt.Sprintf("%d", int64(*v))
}

// TestPlaceholderDimensionsMatchPythonPptx compares every placeholder's four
// geometry values, on slides and on layouts, against the reference.
func TestPlaceholderDimensionsMatchPythonPptx(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	// Layout 1 is "Title and Content", 8 is "Picture with Caption": between
	// them they cover title, body, picture and the three latent types.
	for _, layoutIdx := range []int{0, 1, 5, 8} {
		t.Run(fmt.Sprintf("layout%d", layoutIdx), func(t *testing.T) {
			prs, err := pptx.New()
			if err != nil {
				t.Fatal(err)
			}
			layouts, err := prs.SlideLayouts()
			if err != nil {
				t.Fatal(err)
			}
			layout, err := layouts.At(layoutIdx)
			if err != nil {
				t.Fatal(err)
			}
			slide, err := prs.Slides().Add(layout)
			if err != nil {
				t.Fatal(err)
			}

			var lines []string
			for sh := range slide.Placeholders().All() {
				lines = append(lines, fmt.Sprintf("slide %s %s %s %s %s",
					sh.Name(), lengthOrNone(sh.Left()), lengthOrNone(sh.Top()),
					lengthOrNone(sh.Width()), lengthOrNone(sh.Height())))
			}
			for sh := range layout.Placeholders().All() {
				lines = append(lines, fmt.Sprintf("layout %s %s %s %s %s",
					sh.Name(), lengthOrNone(sh.Left()), lengthOrNone(sh.Top()),
					lengthOrNone(sh.Width()), lengthOrNone(sh.Height())))
			}
			// Guard against the comparison succeeding because both sides are
			// empty, which would happen if the collection stopped yielding.
			if len(lines) < 2 {
				t.Fatalf("only %d placeholders collected; the comparison would be vacuous", len(lines))
			}
			got := strings.Join(lines, "\n")

			want := pyexec.RunArgs(t, `
import sys
from pptx import Presentation

prs = Presentation()
layout = prs.slide_layouts[int(sys.argv[1])]
slide = prs.slides.add_slide(layout)
out = []
for ph in slide.placeholders:
    out.append("slide %s %s %s %s %s" % (
        ph.name, ph.left, ph.top, ph.width, ph.height))
for ph in layout.placeholders:
    out.append("layout %s %s %s %s %s" % (
        ph.name, ph.left, ph.top, ph.width, ph.height))
sys.stdout.write("\n".join(out))
`, fmt.Sprint(layoutIdx))

			if got != want {
				t.Errorf("placeholder geometry differs from python-pptx:\n--- go ---\n%s\n--- python ---\n%s",
					got, want)
			}
		})
	}
}

// TestPlaceholderOwnValueWins checks that an explicitly set value is not
// overwritten by the inherited one, which would make every placeholder
// unmovable.
func TestPlaceholderOwnValueWins(t *testing.T) {
	prs, err := pptx.New()
	if err != nil {
		t.Fatal(err)
	}
	layouts, err := prs.SlideLayouts()
	if err != nil {
		t.Fatal(err)
	}
	layout, err := layouts.At(1)
	if err != nil {
		t.Fatal(err)
	}
	slide, err := prs.Slides().Add(layout)
	if err != nil {
		t.Fatal(err)
	}

	title, ok := slide.Shapes().Title().(*pptx.Shape_)
	if !ok {
		t.Fatalf("title is %T, want *pptx.Shape_", slide.Shapes().Title())
	}

	inherited := title.Left()
	if inherited == nil {
		t.Fatal("title should inherit a left offset from the master")
	}

	title.SetLeft(util.Inches(3))
	got := title.Left()
	if got == nil || *got != util.Inches(3) {
		t.Fatalf("Left() = %v after being set to 3in, want 3in", lengthOrNone(got))
	}
	if *got == *inherited {
		t.Error("the explicit value was ignored in favour of the inherited one")
	}
}

// TestNonPlaceholderDoesNotInherit checks the inheritance is scoped to
// placeholders: an ordinary shape with no explicit size must still report nil
// rather than borrowing a placeholder's.
func TestNonPlaceholderDoesNotInherit(t *testing.T) {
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

	box := slide.Shapes().AddTextbox(util.Inches(1), util.Inches(1),
		util.Inches(2), util.Inches(1))
	if box.IsPlaceholder() {
		t.Fatal("a textbox should not be a placeholder")
	}
	if got := box.Left(); got == nil || *got != util.Inches(1) {
		t.Errorf("Left() = %v, want 1in", lengthOrNone(got))
	}
}
