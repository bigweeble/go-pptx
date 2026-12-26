package pptx_test

import (
	"path/filepath"
	"testing"

	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/util"
)

// TestNotesSlideCreatedOnDemand checks a notes page appears on first access and
// that the notes text round-trips through python-pptx.
func TestNotesSlideCreatedOnDemand(t *testing.T) {
	prs, slide := newChartSlide(t)

	if slide.HasNotesSlideStrict() {
		t.Error("a new slide should have no notes page")
	}

	notes, err := slide.NotesSlide()
	if err != nil {
		t.Fatalf("NotesSlide: %v", err)
	}
	if !slide.HasNotesSlideStrict() {
		t.Error("slide should have a notes page after NotesSlide()")
	}

	tf := notes.NotesTextFrame()
	if tf == nil {
		t.Fatal("notes slide has no notes text frame")
	}
	tf.SetText("Remember to mention the budget.")

	path := filepath.Join(t.TempDir(), "notes.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
slide = Presentation(sys.argv[1]).slides[0]
print("%s|%s" % (slide.has_notes_slide, slide.notes_slide.notes_text_frame.text))
`, path)

	want := "True|Remember to mention the budget."
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestNotesSlideReusedOnSecondAccess checks a second call returns the same
// notes page rather than creating another.
func TestNotesSlideReusedOnSecondAccess(t *testing.T) {
	prs, slide := newChartSlide(t)

	first, err := slide.NotesSlide()
	if err != nil {
		t.Fatalf("first NotesSlide: %v", err)
	}
	first.NotesTextFrame().SetText("first")

	second, err := slide.NotesSlide()
	if err != nil {
		t.Fatalf("second NotesSlide: %v", err)
	}
	if got := second.NotesTextFrame().Text(); got != "first" {
		t.Errorf("second access returned a different notes page (text = %q)", got)
	}

	path := filepath.Join(t.TempDir(), "one-notes.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys, zipfile
names = [n for n in zipfile.ZipFile(sys.argv[1]).namelist() if "notesSlide" in n and n.endswith(".xml")]
print(len(names))
`, path)

	if got != "1" {
		t.Errorf("package holds %s notes-slide parts, want 1", got)
	}
}

// TestNotesOnMultipleSlides checks each slide gets its own notes page sharing
// one notes master.
func TestNotesOnMultipleSlides(t *testing.T) {
	prs, first := newChartSlide(t)
	layouts, _ := prs.SlideLayouts()
	blank, _ := layouts.At(6)
	second, err := prs.Slides().Add(blank)
	if err != nil {
		t.Fatalf("Add slide: %v", err)
	}

	n1, err := first.NotesSlide()
	if err != nil {
		t.Fatalf("notes on first slide: %v", err)
	}
	n1.NotesTextFrame().SetText("notes one")

	n2, err := second.NotesSlide()
	if err != nil {
		t.Fatalf("notes on second slide: %v", err)
	}
	n2.NotesTextFrame().SetText("notes two")

	// Give the second slide a shape so the file is not degenerate.
	second.Shapes().AddTextbox(0, 0, util.Inches(2), util.Inches(1))

	path := filepath.Join(t.TempDir(), "multi-notes.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys, zipfile
from pptx import Presentation
prs = Presentation(sys.argv[1])
texts = [s.notes_slide.notes_text_frame.text for s in prs.slides]
masters = [n for n in zipfile.ZipFile(sys.argv[1]).namelist() if "notesMaster" in n and n.endswith(".xml")]
print("%s|%d" % (";".join(texts), len(masters)))
`, path)

	want := "notes one;notes two|1"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}
