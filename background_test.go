package pptx_test

import (
	"regexp"
	"strings"
	"testing"

	pptx "github.com/bigweeble/go-pptx"
	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/internal/pyexec"
)

// TestBackgroundFillKinds sets each kind of background on a slide, its layout
// and its master, and has python-pptx read them back.
func TestBackgroundFillKinds(t *testing.T) {
	prs, slide := newChartSlide(t)
	layout, err := slide.SlideLayout()
	if err != nil {
		t.Fatal(err)
	}
	master, err := layout.SlideMaster()
	if err != nil {
		t.Fatal(err)
	}

	fill := slide.Background().Fill()
	fill.Solid()
	color, err := fill.ForeColor()
	if err != nil {
		t.Fatalf("ForeColor: %v", err)
	}
	color.SetRGB(pptx.NewRGBColor(0x1F, 0x3A, 0x5F))

	layout.Background().Fill().Gradient()

	fill = master.Background().Fill()
	fill.Patterned()
	if err := fill.SetPatternType(enum.MSO_PATTERN_TYPE_WAVE); err != nil {
		t.Fatal(err)
	}

	if slide.FollowMasterBackground() {
		t.Error("a slide with its own background should not follow the master")
	}
	path, members := savedParts(t, prs)
	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
s = Presentation(sys.argv[1]).slides[0]
l = s.slide_layout
m = l.slide_master
print(s.background.fill.type, s.background.fill.fore_color.rgb,
      l.background.fill.type, len(l.background.fill.gradient_stops),
      m.background.fill.type, m.background.fill.pattern, sep="|")
`, path)
	want := "SOLID (1)|1F3A5F|GRADIENT (3)|2|PATTERNED (2)|WAVE (48)"
	if got != want {
		t.Errorf("python-pptx sees %q, want %q", got, want)
	}
	if !regexp.MustCompile(`<p:cSld><p:bg[ >].*</a:solidFill><a:effectLst[^>]*/></p:bgPr></p:bg><p:spTree>`).
		MatchString(members[slide1XML]) {
		t.Errorf("background is not as the schema requires:\n%s", members[slide1XML])
	}

	// It survives reopening, and can then be removed.
	again, err := pptx.Open(path)
	if err != nil {
		t.Fatal(err)
	}
	reopened := again.Slides().At(0)
	color, err = reopened.Background().Fill().ForeColor()
	if err != nil {
		t.Fatal(err)
	}
	if rgb, err := color.RGB(); err != nil || rgb != pptx.NewRGBColor(0x1F, 0x3A, 0x5F) {
		t.Errorf("reopened color = %v, %v", rgb, err)
	}
	reopened.SetFollowMasterBackground(true)
	if got := reopened.Background().Fill().Type(); got != nil {
		t.Errorf("fill type after following the master = %v, want nil", *got)
	}
}

// TestReadingBackgroundChangesNothing covers an inherited background, and a
// theme style reference, which python-pptx would replace on access.
func TestReadingBackgroundChangesNothing(t *testing.T) {
	prs, _ := newChartSlide(t)
	_, members := savedParts(t, prs)
	members[slide1XML] = strings.Replace(members[slide1XML], "<p:cSld>",
		`<p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>`, 1)
	prs = openMembers(t, members)
	slide := prs.Slides().At(0)
	layout, err := slide.SlideLayout()
	if err != nil {
		t.Fatal(err)
	}
	_, before := savedParts(t, prs)

	for name, fill := range map[string]*pptx.FillFormat{
		"style reference": slide.Background().Fill(),
		"inherited":       layout.Background().Fill(),
	} {
		if fill.Type() != nil {
			t.Errorf("%s: fill type = %v, want nil", name, *fill.Type())
		}
		if _, err := fill.ForeColor(); err == nil {
			t.Errorf("%s: ForeColor should be an error", name)
		}
	}
	_, after := savedParts(t, prs)
	for name := range before {
		if after[name] != before[name] {
			t.Errorf("reading backgrounds changed %s", name)
		}
	}

	// Assigning replaces the reference, since only one may be present.
	slide.Background().Fill().Solid()
	_, after = savedParts(t, prs)
	if xml := after[slide1XML]; strings.Contains(xml, "bgRef") || strings.Count(xml, "<p:bg ")+strings.Count(xml, "<p:bg>") != 1 {
		t.Errorf("the style reference was not replaced:\n%s", xml)
	}
}

// TestNotesBackground covers the notes page and notes master.
func TestNotesBackground(t *testing.T) {
	prs, slide := newChartSlide(t)
	notes, err := slide.NotesSlide()
	if err != nil {
		t.Fatal(err)
	}
	master, err := prs.NotesMaster()
	if err != nil {
		t.Fatal(err)
	}
	notes.Background().Fill().Solid()
	master.Background().Fill().Gradient()

	path, _ := savedParts(t, prs)
	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
p = Presentation(sys.argv[1])
print(p.slides[0].notes_slide.background.fill.type, p.notes_master.background.fill.type)
`, path)
	if want := "SOLID (1) GRADIENT (3)"; got != want {
		t.Errorf("python-pptx sees %q, want %q", got, want)
	}
}
