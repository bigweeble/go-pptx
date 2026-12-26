package oxml

import (
	"fmt"

	"github.com/bigweeble/go-pptx/exc"
)

// Ported from pptx/oxml/slide.py.

// commonSlideDataSeq is CT_CommonSlideData's child sequence.
var commonSlideDataSeq = []string{"p:bg", "p:spTree", "p:custDataLst", "p:controls", "p:extLst"}

// slideSeq is CT_Slide's child sequence.
var slideSeq = []string{"p:cSld", "p:clrMapOvr", "p:transition", "p:timing", "p:extLst"}

// backgroundSeq is CT_Background's child sequence.
var backgroundSeq = []string{"p:bgPr", "p:bgRef"}

// baseSlideElement provides what python-pptx's _BaseSlideElement mixes into the
// slide, layout, master, notes-slide and notes-master element classes.
type baseSlideElement struct{ *Element }

// CSld returns the required `p:cSld` child.
func (e *baseSlideElement) CSld() *CT_CommonSlideData {
	return &CT_CommonSlideData{e.MustFind("p:cSld")}
}

// SpTree returns the slide's shape tree.
func (e *baseSlideElement) SpTree() *CT_GroupShape { return e.CSld().SpTree() }

// CT_CommonSlideData is a `p:cSld` element.
type CT_CommonSlideData struct{ *Element }

// SpTree returns the required `p:spTree` child.
func (e *CT_CommonSlideData) SpTree() *CT_GroupShape {
	return AsGroupShape(e.MustFind("p:spTree"))
}

// Bg returns the `p:bg` child, or nil.
func (e *CT_CommonSlideData) Bg() *CT_Background {
	if n := e.Find("p:bg"); n != nil {
		return &CT_Background{n}
	}
	return nil
}

// GetOrAddBg returns the `p:bg` child, adding it if absent.
func (e *CT_CommonSlideData) GetOrAddBg() *CT_Background {
	return &CT_Background{e.GetOrAdd("p:bg", commonSlideDataSeq[1:]...)}
}

// RemoveBg removes any `p:bg` child, restoring inherited background.
func (e *CT_CommonSlideData) RemoveBg() { e.RemoveAll("p:bg") }

// Name is the `name` attribute, "" when absent.
func (e *CT_CommonSlideData) Name() string { return e.GetDefault("name", "") }

// SetName sets the `name` attribute, removing it when set to "".
func (e *CT_CommonSlideData) SetName(v string) {
	if v == "" {
		e.DelAttr("name")
		return
	}
	e.SetAttr("name", v)
}

// CT_Background is a `p:bg` element.
type CT_Background struct{ *Element }

// BgPr returns the `p:bgPr` child, or nil.
func (e *CT_Background) BgPr() *CT_BackgroundProperties {
	if n := e.Find("p:bgPr"); n != nil {
		return &CT_BackgroundProperties{n}
	}
	return nil
}

// GetOrAddBgPr returns the `p:bgPr` child, adding it if absent.
func (e *CT_Background) GetOrAddBgPr() *CT_BackgroundProperties {
	return &CT_BackgroundProperties{e.GetOrAdd("p:bgPr", backgroundSeq[1:]...)}
}

// bgPrSeq is CT_BackgroundProperties' child sequence.
var bgPrSeq = []string{
	"a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill",
	"a:effectLst", "a:effectDag", "a:extLst",
}

// CT_BackgroundProperties is a `p:bgPr` element.
type CT_BackgroundProperties struct{ *Element }

// EgFillProperties returns whichever fill-group member is present, or nil.
func (e *CT_BackgroundProperties) EgFillProperties() *Element {
	return e.FirstChildFoundIn(fillPropertyTags...)
}

// RemoveEgFillProperties removes whichever fill-group member is present.
func (e *CT_BackgroundProperties) RemoveEgFillProperties() { e.RemoveAll(fillPropertyTags...) }

// GetOrChangeToFill replaces any current fill-group member with one having tag.
func (e *CT_BackgroundProperties) GetOrChangeToFill(tag string) *Element {
	if existing := existingFill(e.Element, tag, fillPropertyTags); existing != nil {
		return existing
	}
	e.RemoveEgFillProperties()
	return e.InsertElementBefore(NewElement(tag), bgPrSeq[6:]...)
}

// CT_Slide is a `p:sld` element, the root of a slide part.
type CT_Slide struct{ baseSlideElement }

// AsSlide wraps a `p:sld` element.
func AsSlide(e *Element) *CT_Slide { return &CT_Slide{baseSlideElement{e}} }

// ClrMapOvr returns the `p:clrMapOvr` child, or nil.
func (e *CT_Slide) ClrMapOvr() *Element { return e.Find("p:clrMapOvr") }

// GetOrAddClrMapOvr returns the `p:clrMapOvr` child, adding it if absent.
func (e *CT_Slide) GetOrAddClrMapOvr() *Element {
	return e.GetOrAdd("p:clrMapOvr", slideSeq[2:]...)
}

// Timing returns the `p:timing` child, or nil.
func (e *CT_Slide) Timing() *Element { return e.Find("p:timing") }

// GetOrAddTiming returns the `p:timing` child, adding it if absent.
func (e *CT_Slide) GetOrAddTiming() *Element {
	return e.GetOrAdd("p:timing", slideSeq[4:]...)
}

// RemoveTiming removes any `p:timing` child.
func (e *CT_Slide) RemoveTiming() { e.RemoveAll("p:timing") }

// NewSlide returns a new, empty `p:sld` element tree.
//
// The shape tree is seeded with the structure PowerPoint requires: a
// non-visual-properties block whose cNvPr carries id="1", and empty group
// shape properties.
func NewSlide() *CT_Slide {
	xml := `<p:sld ` + NSDecls("a", "r", "p") + `>
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr/>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr>
    <a:masterClrMapping/>
  </p:clrMapOvr>
</p:sld>`
	return AsSlide(mustParseFragment(xml))
}

// CT_SlideLayout is a `p:sldLayout` element, the root of a slide-layout part.
type CT_SlideLayout struct{ baseSlideElement }

// AsSlideLayout wraps a `p:sldLayout` element.
func AsSlideLayout(e *Element) *CT_SlideLayout { return &CT_SlideLayout{baseSlideElement{e}} }

// CT_SlideMaster is a `p:sldMaster` element, the root of a slide-master part.
type CT_SlideMaster struct{ baseSlideElement }

// AsSlideMaster wraps a `p:sldMaster` element.
func AsSlideMaster(e *Element) *CT_SlideMaster { return &CT_SlideMaster{baseSlideElement{e}} }

// SldLayoutIdLst returns the `p:sldLayoutIdLst` child, or nil.
func (e *CT_SlideMaster) SldLayoutIdLst() *CT_SlideLayoutIdList {
	if n := e.Find("p:sldLayoutIdLst"); n != nil {
		return &CT_SlideLayoutIdList{n}
	}
	return nil
}

// GetOrAddSldLayoutIdLst returns the `p:sldLayoutIdLst` child, adding it if
// absent.
func (e *CT_SlideMaster) GetOrAddSldLayoutIdLst() *CT_SlideLayoutIdList {
	return &CT_SlideLayoutIdList{e.GetOrAdd("p:sldLayoutIdLst",
		"p:transition", "p:timing", "p:hf", "p:txStyles", "p:extLst")}
}

// CT_SlideLayoutIdList is a `p:sldLayoutIdLst` element.
type CT_SlideLayoutIdList struct{ *Element }

// SldLayoutIdLst returns the `p:sldLayoutId` children in document order.
func (e *CT_SlideLayoutIdList) SldLayoutIdLst() []*CT_SlideLayoutIdListEntry {
	nodes := e.FindAll("p:sldLayoutId")
	out := make([]*CT_SlideLayoutIdListEntry, 0, len(nodes))
	for _, n := range nodes {
		out = append(out, &CT_SlideLayoutIdListEntry{n})
	}
	return out
}

// CT_SlideLayoutIdListEntry is a `p:sldLayoutId` element.
type CT_SlideLayoutIdListEntry struct{ *Element }

// RID is the required `r:id` attribute.
func (e *CT_SlideLayoutIdListEntry) RID() string { return e.MustGet("r:id") }

// CT_NotesSlide is a `p:notes` element, the root of a notes-slide part.
type CT_NotesSlide struct{ baseSlideElement }

// AsNotesSlide wraps a `p:notes` element.
func AsNotesSlide(e *Element) *CT_NotesSlide { return &CT_NotesSlide{baseSlideElement{e}} }

// CT_NotesMaster is a `p:notesMaster` element.
type CT_NotesMaster struct{ baseSlideElement }

// AsNotesMaster wraps a `p:notesMaster` element.
func AsNotesMaster(e *Element) *CT_NotesMaster { return &CT_NotesMaster{baseSlideElement{e}} }

// SlideElementRoot wraps the root element of any slide-like part, panicking when
// the tag is not one of them.
//
// Used where a part's kind is known from its content type but the caller needs
// the shared slide behavior.
func SlideElementRoot(e *Element) interface {
	CSld() *CT_CommonSlideData
	SpTree() *CT_GroupShape
} {
	switch e.Tag {
	case "p:sld":
		return AsSlide(e)
	case "p:sldLayout":
		return AsSlideLayout(e)
	case "p:sldMaster":
		return AsSlideMaster(e)
	case "p:notes":
		return AsNotesSlide(e)
	case "p:notesMaster":
		return AsNotesMaster(e)
	}
	panic(&exc.InvalidXmlError{Msg: "not a slide-like root element: " + e.Tag})
}

// NewNotesSlide returns a new, empty `p:notes` element tree.
func NewNotesSlide() *CT_NotesSlide {
	xml := `<p:notes ` + NSDecls("a", "r", "p") + `>
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr/>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr>
    <a:masterClrMapping/>
  </p:clrMapOvr>
</p:notes>`
	return AsNotesSlide(mustParseFragment(xml))
}

// newTiming returns a `p:timing` element with an empty childTnLst.
func newTiming() *Element {
	return mustParseFragment(`<p:timing ` + NSDecls("p") + `>
  <p:tnLst>
    <p:par>
      <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
        <p:childTnLst/>
      </p:cTn>
    </p:par>
  </p:tnLst>
</p:timing>`)
}

// timingsForMedia returns the `p:timing` elements a media entry belongs in,
// each with a childTnLst, creating one when the slide has none.
//
// Ported from CT_Slide.get_or_add_childTnLst, which replaces a p:timing that
// has no childTnLst wholesale rather than merging into it. That can discard
// timing the file already had; python-pptx accepts the risk because merging
// would require understanding timing trees it does not model, and the note is
// carried here so the behavior is not mistaken for an oversight.
//
// Unlike python-pptx, this also looks inside `mc:AlternateContent` (whose
// namespace nsmap spells "ve"), where PowerPoint puts p:timing when an
// animation uses a newer feature. A second p:timing beside it makes PowerPoint
// report the file as corrupt. Each branch's timing is returned, since which one
// is used depends on the application.
func (e *CT_Slide) timingsForMedia() []*Element {
	existing := e.FindAll("p:timing")
	if len(existing) == 0 {
		for _, alt := range e.FindAll("ve:AlternateContent") {
			for _, branch := range alt.Children {
				if branch.Tag == "ve:Choice" || branch.Tag == "ve:Fallback" {
					existing = append(existing, branch.FindAll("p:timing")...)
				}
			}
		}
	}
	if len(existing) == 0 {
		timing := newTiming()
		e.InsertElementBefore(timing, slideSeq[4:]...)
		return []*Element{timing}
	}

	out := make([]*Element, 0, len(existing))
	for _, timing := range existing {
		if timing.XPathFirst(childTnLstPath) == nil {
			replacement := newTiming()
			timing.AddPrevious(replacement)
			timing.Parent.Remove(timing)
			timing = replacement
		}
		out = append(out, timing)
	}
	return out
}

// childTnLstPath locates a timing tree's top-level node list, relative to its
// p:timing.
const childTnLstPath = "./p:tnLst/p:par/p:cTn/p:childTnLst"

// AddVideoTiming adds the `p:video` entry that makes play controls appear under
// a movie shape.
func (e *CT_Slide) AddVideoTiming(shapeID int) {
	for _, timing := range e.timingsForMedia() {
		addVideoTo(timing, shapeID)
	}
}

// addVideoTo adds a `p:video` entry for a shape to one timing tree.
func addVideoTo(timing *Element, shapeID int) {
	next := 2
	timing.Iter(func(n *Element) bool {
		if n.Tag == "p:cTn" {
			if id, ok := allDigits(n.GetDefault("id", "")); ok && id >= next {
				next = id + 1
			}
		}
		return true
	})

	video := mustParseFragment(fmt.Sprintf(`<p:video %s>
  <p:cMediaNode vol="80000">
    <p:cTn id="%d" fill="hold" display="0">
      <p:stCondLst>
        <p:cond delay="indefinite"/>
      </p:stCondLst>
    </p:cTn>
    <p:tgtEl>
      <p:spTgt spid="%d"/>
    </p:tgtEl>
  </p:cMediaNode>
</p:video>`, NSDecls("p"), next, shapeID))
	timing.XPathFirst(childTnLstPath).Append(video)
}
