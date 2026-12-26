package pptx_test

import (
	"bytes"
	"os"
	"strings"
	"testing"

	pptx "github.com/bigweeble/go-pptx"
	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/util"
)

func pictureSlide(t *testing.T) (*pptx.Presentation, *pptx.Slide, *pptx.Picture, []byte) {
	t.Helper()
	prs, slide := newChartSlide(t)
	file := makePNG(t, "pic.png", 144, 72, 144)
	pic, err := slide.Shapes().AddPicture(file, 0, 0, nil, nil)
	if err != nil {
		t.Fatal(err)
	}
	blob, err := os.ReadFile(file)
	if err != nil {
		t.Fatal(err)
	}
	return prs, slide, pic, blob
}

func TestPictureBorderShapeAndImage(t *testing.T) {
	prs, _, pic, blob := pictureSlide(t)
	base, _ := savedParts(t, prs)

	image, err := pic.Image()
	if err != nil {
		t.Fatal(err)
	}
	if !bytes.Equal(image.Blob(), blob) {
		t.Error("the image read back is not the one added")
	}
	if got, ok := pic.AutoShapeType(); !ok || got != enum.MSO_SHAPE_RECTANGLE {
		t.Errorf("AutoShapeType = %v, %v", got, ok)
	}

	if err := pic.SetAutoShapeType(enum.MSO_SHAPE_OVAL); err != nil {
		t.Fatal(err)
	}
	pic.Line().SetWidth(util.Pt(3))
	color, err := pic.Line().Color()
	if err != nil {
		t.Fatal(err)
	}
	color.SetRGB(pptx.NewRGBColor(0xFF, 0, 0))
	samePython(t, base, prs, `
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor
pic = p.slides[0].shapes[0]
pic.auto_shape_type = MSO_SHAPE.OVAL
pic.line.width = Pt(3)
pic.line.color.rgb = RGBColor(255, 0, 0)
`)
	if got, _ := pic.AutoShapeType(); got != enum.MSO_SHAPE_OVAL {
		t.Errorf("AutoShapeType = %v, want OVAL", got)
	}
}

func TestPictureShapeReplacesOldGeometry(t *testing.T) {
	const rect = `prst="rect"`
	for name, geom := range map[string]string{
		"custom outline":    `<a:custGeom><a:avLst/><a:pathLst/></a:custGeom>`,
		"other adjustments": `<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 9"/></a:avLst></a:prstGeom>`,
	} {
		prs, _, _, _ := pictureSlide(t)
		_, members := savedParts(t, prs)
		xml := members[slide1XML]
		from, to := strings.Index(xml, "<a:prstGeom"), strings.Index(xml, "</a:prstGeom>")+len("</a:prstGeom>")
		members[slide1XML] = xml[:from] + geom + xml[to:]
		prs = openMembers(t, members)
		pic := prs.Slides().At(0).Shapes().At(0).(*pptx.Picture)
		if err := pic.SetAutoShapeType(enum.MSO_SHAPE_RECTANGLE); err != nil {
			t.Fatal(err)
		}
		_, members = savedParts(t, prs)
		if xml := members[slide1XML]; strings.Contains(xml, "custGeom") || strings.Contains(xml, "<a:gd") || !strings.Contains(xml, rect) {
			t.Errorf("%s: old geometry was kept:\n%s", name, xml)
		}
	}
}

func TestClickActionsOnPicturesAndConnectors(t *testing.T) {
	prs, slide, pic, _ := pictureSlide(t)
	line, err := slide.Shapes().AddConnector(enum.MSO_CONNECTOR_STRAIGHT, 0, 0, 100, 100)
	if err != nil {
		t.Fatal(err)
	}
	layout, err := slide.SlideLayout()
	if err != nil {
		t.Fatal(err)
	}
	second, err := prs.Slides().Add(layout)
	if err != nil {
		t.Fatal(err)
	}
	base, _ := savedParts(t, prs)

	const url = "https://example.com/old"
	if err := pic.ClickAction().SetHyperlink(url); err != nil {
		t.Fatal(err)
	}
	if got := pic.ClickAction().Hyperlink().Address(); got != url {
		t.Errorf("address = %q", got)
	}
	if err := pic.ClickAction().SetTargetSlide(second); err != nil {
		t.Fatal(err)
	}
	target, err := pic.ClickAction().TargetSlide()
	if err != nil || target == nil {
		t.Fatalf("TargetSlide = %v, %v", target, err)
	}
	if i, err := prs.Slides().Index(target); err != nil || i != 1 {
		t.Errorf("target is slide %d, %v; want 1", i, err)
	}
	// From a jump back to a URL: the jump must not remain.
	if err := line.ClickAction().SetTargetSlide(second); err != nil {
		t.Fatal(err)
	}
	if err := line.ClickAction().SetHyperlink("https://example.com/new"); err != nil {
		t.Fatal(err)
	}
	if got := line.ClickAction().ActionType(); got != enum.PP_ACTION_TYPE_HYPERLINK {
		t.Errorf("action = %v, want HYPERLINK", got)
	}
	samePython(t, base, prs, `
pic, line = p.slides[0].shapes
pic.click_action.hyperlink.address = "https://example.com/old"
pic.click_action.target_slide = p.slides[1]
line.click_action.target_slide = p.slides[1]
line.click_action.hyperlink.address = "https://example.com/new"
`)
	const rels = "ppt/slides/_rels/slide1.xml.rels"
	_, members := savedParts(t, prs)
	if strings.Contains(members[rels], url) {
		t.Error("the replaced address is still in the file")
	}

	// A relationship still in use by another shape stays.
	if err := line.ClickAction().SetTargetSlide(second); err != nil {
		t.Fatal(err)
	}
	if err := line.ClickAction().SetTargetSlide(nil); err != nil {
		t.Fatal(err)
	}
	if got := line.ClickAction().ActionType(); got != enum.PP_ACTION_TYPE_NONE {
		t.Errorf("action after clearing = %v, want NONE", got)
	}
	if target, err := pic.ClickAction().TargetSlide(); err != nil || target == nil {
		t.Errorf("clearing one link broke another: %v, %v", target, err)
	}

	other, _ := newChartSlide(t)
	if err := pic.ClickAction().SetTargetSlide(other.Slides().At(0)); err == nil {
		t.Error("a slide in another presentation should be an error")
	}
}

func TestClickActionKinds(t *testing.T) {
	for action, want := range map[string]struct {
		kind   enum.PP_ACTION
		target int // -1 for none
		fails  bool
	}{
		"hlinkshowjump?jump=firstslide":      {enum.PP_ACTION_TYPE_FIRST_SLIDE, 0, false},
		"hlinkshowjump?jump=lastslide":       {enum.PP_ACTION_TYPE_LAST_SLIDE, 1, false},
		"hlinkshowjump?jump=nextslide":       {enum.PP_ACTION_TYPE_NEXT_SLIDE, 1, false},
		"hlinkshowjump?jump=previousslide":   {enum.PP_ACTION_TYPE_PREVIOUS_SLIDE, -1, true},
		"hlinkshowjump?jump=lastslideviewed": {enum.PP_ACTION_TYPE_LAST_SLIDE_VIEWED, -1, false},
		"hlinkshowjump?jump=endshow":         {enum.PP_ACTION_TYPE_END_SHOW, -1, false},
		"hlinksldjump":                       {enum.PP_ACTION_TYPE_NAMED_SLIDE, -1, true}, // no target
		"media":                              {enum.PP_ACTION_TYPE_NONE, -1, false},
	} {
		prs, slide, _, _ := pictureSlide(t)
		layout, err := slide.SlideLayout()
		if err != nil {
			t.Fatal(err)
		}
		if _, err := prs.Slides().Add(layout); err != nil {
			t.Fatal(err)
		}
		pic := slide.Shapes().At(0).(*pptx.Picture)
		if err := pic.ClickAction().SetHyperlink("https://example.com"); err != nil {
			t.Fatal(err)
		}
		link := pic.Element().XPathFirst(".//a:hlinkClick")
		link.SetAttr("r:id", "")
		link.SetAttr("action", "ppaction://"+action)

		if got := pic.ClickAction().ActionType(); got != want.kind {
			t.Errorf("%s: action = %v, want %v", action, got, want.kind)
		}
		target, err := pic.ClickAction().TargetSlide()
		if (err != nil) != want.fails {
			t.Errorf("%s: err = %v", action, err)
		}
		got := -1
		if target != nil {
			got, _ = prs.Slides().Index(target)
		}
		if got != want.target {
			t.Errorf("%s: target = %d, want %d", action, got, want.target)
		}
	}
}

func TestMovieBorderAndCrop(t *testing.T) {
	_, slide := newChartSlide(t)
	movie, err := slide.Shapes().AddMovieFromBytes([]byte("video"), "a.mp4", 0, 0, 100, 100, nil)
	if err != nil {
		t.Fatal(err)
	}
	movie.Line().SetWidth(util.Pt(2))
	movie.SetCrop(0.1, 0, 0.2, 0)
	if l, _, r, _ := movie.Crop(); l != 0.1 || r != 0.2 {
		t.Errorf("crop = %v, %v", l, r)
	}
	if got := movie.Line().Width(); got != util.Pt(2) {
		t.Errorf("border width = %v", got)
	}
}

// TestGroupExistingSharedWrapper covers a group and a shape in the same
// mc:Choice. Moving the wrapper into the group would make a loop.
func TestGroupExistingSharedWrapper(t *testing.T) {
	prs, slide := newChartSlide(t)
	slide.Shapes().AddGroupShape()
	slide.Shapes().AddTextbox(0, 0, 100, 100)
	_, members := savedParts(t, prs)
	xml := members[slide1XML]
	from, to := strings.Index(xml, "<p:grpSp "), strings.LastIndex(xml, "</p:sp>")+len("</p:sp>")
	if from < 0 {
		t.Fatalf("no group in:\n%s", xml)
	}
	members[slide1XML] = xml[:from] +
		`<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">` +
		`<mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">` +
		xml[from:to] + `</mc:Choice></mc:AlternateContent>` + xml[to:]
	shapes := openMembers(t, members).Slides().At(0).Shapes()
	if shapes.Len() != 2 {
		t.Fatalf("got %d shapes, want 2", shapes.Len())
	}
	group := shapes.At(0).(*pptx.GroupShape)
	if _, err := group.Shapes().GroupExisting(shapes.At(1)); err == nil {
		t.Error("want an error")
	}
}
