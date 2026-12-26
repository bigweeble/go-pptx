package pptx_test

import (
	"path/filepath"
	"testing"

	pptx "github.com/bigweeble/go-pptx"
	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/util"
)

// TestFontLanguageIDReadBackByPython covers the run language setting.
//
// python-pptx reports NONE rather than a null for a run with no language, so an
// unset language and an explicit NONE are one value; assigning NONE removes the
// attribute rather than writing it, which restores inheritance.
func TestFontLanguageIDReadBackByPython(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, slide := newChartSlide(t)
	box := slide.Shapes().AddTextbox(0, 0, util.Inches(4), util.Inches(1))
	box.SetText("Bonjour")
	run := box.TextFrame().Paragraphs().At(0).Runs().At(0)

	if got := run.Font().LanguageID(); got != enum.MSO_LANGUAGE_ID_NONE {
		t.Errorf("a new run should report NONE, got %v", got)
	}
	if err := run.Font().SetLanguageID(enum.MSO_LANGUAGE_ID_FRENCH); err != nil {
		t.Fatal(err)
	}

	box2 := slide.Shapes().AddTextbox(0, util.Inches(2), util.Inches(4), util.Inches(1))
	box2.SetText("Hello")
	run2 := box2.TextFrame().Paragraphs().At(0).Runs().At(0)
	if err := run2.Font().SetLanguageID(enum.MSO_LANGUAGE_ID_ENGLISH_UK); err != nil {
		t.Fatal(err)
	}
	// Assigning NONE must remove the attribute, not write lang="none".
	if err := run2.Font().SetLanguageID(enum.MSO_LANGUAGE_ID_NONE); err != nil {
		t.Fatal(err)
	}

	path := filepath.Join(t.TempDir(), "lang.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatal(err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
shapes = Presentation(sys.argv[1]).slides[0].shapes
r1 = shapes[0].text_frame.paragraphs[0].runs[0]
r2 = shapes[1].text_frame.paragraphs[0].runs[0]
print("%s|%s|%s" % (
    r1.font.language_id, r2.font.language_id,
    r2.font._rPr.get("lang")))
`, path)

	want := "FRENCH (1036)|NONE (0)|None"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestNotesMasterIsCreatedOnDemand checks the part is created lazily and reused.
//
// A presentation with no speaker notes has no notes master, and adding one
// unconditionally would put a part into every file this library writes.
func TestNotesMasterIsCreatedOnDemand(t *testing.T) {
	prs, err := pptx.New()
	if err != nil {
		t.Fatal(err)
	}

	master, err := prs.NotesMaster()
	if err != nil {
		t.Fatalf("NotesMaster: %v", err)
	}
	if master.Shapes().Len() == 0 {
		t.Error("the default notes master should have shapes")
	}

	// A second call must reuse the part rather than adding another.
	master2, err := prs.NotesMaster()
	if err != nil {
		t.Fatal(err)
	}
	if master.Part() != master2.Part() {
		t.Error("NotesMaster created a second part instead of reusing the first")
	}
}

// TestUsedBySlidesFindsTheRightLayout checks identity is by part, since two
// layouts can share a name.
func TestUsedBySlidesFindsTheRightLayout(t *testing.T) {
	prs, err := pptx.New()
	if err != nil {
		t.Fatal(err)
	}
	layouts, err := prs.SlideLayouts()
	if err != nil {
		t.Fatal(err)
	}
	titleLayout, err := layouts.At(0)
	if err != nil {
		t.Fatal(err)
	}
	blank, err := layouts.At(6)
	if err != nil {
		t.Fatal(err)
	}

	if got := len(titleLayout.UsedBySlides(prs)); got != 0 {
		t.Errorf("no slides added yet, but %d reported", got)
	}

	for i := 0; i < 3; i++ {
		if _, err := prs.Slides().Add(blank); err != nil {
			t.Fatal(err)
		}
	}
	if _, err := prs.Slides().Add(titleLayout); err != nil {
		t.Fatal(err)
	}

	if got := len(blank.UsedBySlides(prs)); got != 3 {
		t.Errorf("blank layout used by %d slides, want 3", got)
	}
	if got := len(titleLayout.UsedBySlides(prs)); got != 1 {
		t.Errorf("title layout used by %d slides, want 1", got)
	}
}

// TestFollowMasterBackground checks the read against python-pptx.
func TestFollowMasterBackground(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, slide := newChartSlide(t)
	got := slide.FollowMasterBackground()

	path := filepath.Join(t.TempDir(), "bg.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatal(err)
	}

	want := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
print(Presentation(sys.argv[1]).slides[0].follow_master_background)
`, path)

	if joinPy(got) != want {
		t.Errorf("FollowMasterBackground = %v, python-pptx says %s", got, want)
	}
}
