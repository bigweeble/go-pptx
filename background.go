package pptx

import "github.com/bigweeble/go-pptx/oxml"

// Ported from _Background in pptx/slide.py.

// Background is the background of a slide, layout, master or notes page.
//
// Having one does not mean a background is set: a slide that inherits its
// background has a Background too. See Slide.FollowMasterBackground.
type Background struct{ cSld *oxml.CT_CommonSlideData }

// Background returns the slide's background.
func (s *Slide) Background() *Background { return &Background{s.element.CSld()} }

// Background returns the layout's background.
func (l *SlideLayout) Background() *Background { return &Background{l.element.CSld()} }

// Background returns the master's background, which its layouts and slides
// inherit unless they set their own.
func (m *SlideMaster) Background() *Background { return &Background{m.element.CSld()} }

// Background returns the notes page's background.
func (n *NotesSlide) Background() *Background { return &Background{n.element.CSld()} }

// Background returns the notes master's background.
func (m *NotesMaster) Background() *Background {
	return &Background{oxml.AsNotesMaster(m.element).CSld()}
}

// Fill returns the background's fill.
//
// Its Type is nil when the background is inherited, or refers to one of the
// theme's background styles, which masters often do. Assigning a fill replaces
// either. Reading changes nothing, unlike python-pptx, where merely accessing
// the fill replaces such a background with an empty one.
func (b *Background) Fill() *FillFormat {
	return &FillFormat{host: &backgroundFillHost{cSld: b.cSld}}
}

// backgroundFillHost holds a background's fill, creating the `p:bg` around it
// only when a fill is assigned.
type backgroundFillHost struct{ cSld *oxml.CT_CommonSlideData }

// existing returns the background's `p:bgPr`, or nil when it has none.
func (h *backgroundFillHost) existing() *oxml.CT_BackgroundProperties {
	if bg := h.cSld.Bg(); bg != nil {
		return bg.BgPr()
	}
	return nil
}

func (h *backgroundFillHost) EgFillProperties() *oxml.Element {
	if bgPr := h.existing(); bgPr != nil {
		return bgPr.EgFillProperties()
	}
	return nil
}

func (h *backgroundFillHost) RemoveEgFillProperties() {
	if bgPr := h.existing(); bgPr != nil {
		bgPr.RemoveEgFillProperties()
	}
}

func (h *backgroundFillHost) GetOrChangeToFill(tag string) *oxml.Element {
	bgPr := h.existing()
	if bgPr == nil {
		// A theme style reference and a fill are alternatives, so any p:bg here
		// is replaced. The schema requires an effect list after the fill.
		h.cSld.RemoveBg()
		bgPr = h.cSld.GetOrAddBg().GetOrAddBgPr()
		bgPr.AddChild("a:effectLst")
	}
	return bgPr.GetOrChangeToFill(tag)
}
