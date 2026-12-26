package pptx

import (
	"fmt"
	"iter"

	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/opc"
	"github.com/bigweeble/go-pptx/oxml"
)

// Ported from pptx/slide.py.

// Slide is a single slide in a presentation.
type Slide struct {
	part    *SlidePart
	element *oxml.CT_Slide
}

// Part returns the slide part backing this object.
func (s *Slide) Part() *SlidePart { return s.part }

// Element returns the `p:sld` root element.
func (s *Slide) Element() *oxml.CT_Slide { return s.element }

// SlideID returns this slide's id within the presentation.
func (s *Slide) SlideID() (int, error) { return s.part.SlideID() }

// Name is the slide's name, "" when it has none.
func (s *Slide) Name() string { return s.element.CSld().Name() }

// SetName sets the slide's name.
func (s *Slide) SetName(v string) { s.element.CSld().SetName(v) }

// Shapes returns the slide's shape collection.
func (s *Slide) Shapes() *SlideShapes {
	return &SlideShapes{baseGroupShapes{baseShapes{spTree: s.element.SpTree(), part: s.part}}}
}

// Placeholders returns the slide's placeholder shapes.
func (s *Slide) Placeholders() *SlidePlaceholders {
	return &SlidePlaceholders{spTree: s.element.SpTree(), part: s.part}
}

// SlideLayout returns the layout this slide is based on.
func (s *Slide) SlideLayout() (*SlideLayout, error) { return s.part.SlideLayout() }

// HasNotesSlide reports whether the slide has a notes slide.
func (s *Slide) HasNotesSlide() bool {
	_, err := s.part.part.PartRelatedBy(opc.RT_NOTES_SLIDE)
	return err == nil
}

// SlideLayout is a slide layout, which supplies placeholder positions and
// formatting to the slides based on it.
type SlideLayout struct {
	part    *SlideLayoutPart
	element *oxml.CT_SlideLayout
}

// Part returns the layout part backing this object.
func (l *SlideLayout) Part() *SlideLayoutPart { return l.part }

// Name is the layout's name.
func (l *SlideLayout) Name() string { return l.element.CSld().Name() }

// Shapes returns the layout's shape collection.
func (l *SlideLayout) Shapes() *LayoutShapes {
	return &LayoutShapes{spTree: l.element.SpTree(), layout: l}
}

// Placeholders returns the layout's placeholder shapes.
func (l *SlideLayout) Placeholders() *LayoutPlaceholders {
	return &LayoutPlaceholders{spTree: l.element.SpTree(), layout: l}
}

// SlideMaster returns the master this layout belongs to.
func (l *SlideLayout) SlideMaster() (*SlideMaster, error) { return l.part.SlideMaster() }

// latentPlaceholderTypes are the placeholder types NOT cloned onto a new slide.
//
// PowerPoint populates date, footer and slide-number placeholders itself from
// the layout, so copying them onto the slide would produce duplicates.
var latentPlaceholderTypes = map[string]bool{
	"dt":     true, // PP_PLACEHOLDER.DATE
	"ftr":    true, // PP_PLACEHOLDER.FOOTER
	"sldNum": true, // PP_PLACEHOLDER.SLIDE_NUMBER
}

// IterClonablePlaceholders returns the layout placeholders that should be
// copied onto a new slide based on this layout.
//
// Ported from SlideLayout.iter_cloneable_placeholders. Note the rule is a
// DENY-list, not an allow-list: every placeholder is cloned except the three
// latent types. An allow-list of the obvious types (title, body, ctrTitle,
// subTitle) silently drops picture, chart, table and content placeholders,
// which is exactly what makes a layout useful.
func (l *SlideLayout) IterClonablePlaceholders() []*oxml.CT_Shape {
	var out []*oxml.CT_Shape
	for _, elm := range l.element.SpTree().IterPhElms() {
		sp := oxml.AsShape(elm)
		ph := sp.Ph()
		if ph == nil {
			continue
		}
		phType, err := ph.Type().ToXML()
		if err != nil {
			// A placeholder type with no XML representation cannot appear in a
			// real document; skip rather than fail the whole slide.
			continue
		}
		if !latentPlaceholderTypes[phType] {
			out = append(out, sp)
		}
	}
	return out
}

// SlideMaster is a slide master.
type SlideMaster struct {
	part    *SlideMasterPart
	element *oxml.CT_SlideMaster
}

// Part returns the master part backing this object.
func (m *SlideMaster) Part() *SlideMasterPart { return m.part }

// Shapes returns the master's shape collection.
func (m *SlideMaster) Shapes() *MasterShapes {
	return &MasterShapes{spTree: m.element.SpTree()}
}

// SlideLayouts returns the layouts belonging to this master.
func (m *SlideMaster) SlideLayouts() *SlideLayouts {
	return &SlideLayouts{
		sldLayoutIdLst: m.element.GetOrAddSldLayoutIdLst(),
		master:         m,
	}
}

// SlideLayouts is the collection of layouts belonging to one slide master.
type SlideLayouts struct {
	sldLayoutIdLst *oxml.CT_SlideLayoutIdList
	master         *SlideMaster
}

// Len returns the number of layouts.
func (l *SlideLayouts) Len() int { return len(l.sldLayoutIdLst.SldLayoutIdLst()) }

// At returns the layout at index i.
func (l *SlideLayouts) At(i int) (*SlideLayout, error) {
	entries := l.sldLayoutIdLst.SldLayoutIdLst()
	if i < 0 || i >= len(entries) {
		return nil, &exc.ValueError{Msg: fmt.Sprintf(
			"slide layout index %d out of range [0, %d)", i, len(entries))}
	}
	part, err := l.master.part.RelatedSlideLayout(entries[i].RID())
	if err != nil {
		return nil, err
	}
	return part.SlideLayout(), nil
}

// All iterates the layouts in order.
func (l *SlideLayouts) All() iter.Seq[*SlideLayout] {
	return func(yield func(*SlideLayout) bool) {
		for i := 0; i < l.Len(); i++ {
			layout, err := l.At(i)
			if err != nil {
				return
			}
			if !yield(layout) {
				return
			}
		}
	}
}

// GetByName returns the layout with the given name, or nil when there is none.
func (l *SlideLayouts) GetByName(name string) *SlideLayout {
	for layout := range l.All() {
		if layout.Name() == name {
			return layout
		}
	}
	return nil
}

// UsedBySlides returns the slides based on this layout.
//
// Identity is by part, not by name: two layouts may share a name, and comparing
// names would attribute a slide to the wrong one.
func (l *SlideLayout) UsedBySlides(prs *Presentation) []*Slide {
	var out []*Slide
	for slide := range prs.Slides().All() {
		other, err := slide.SlideLayout()
		if err != nil {
			continue
		}
		if other.part.part == l.part.part {
			out = append(out, slide)
		}
	}
	return out
}

// FollowMasterBackground reports whether the slide takes its background from
// the master.
//
// A slide with its own `p:bg` overrides the master's.
func (s *Slide) FollowMasterBackground() bool {
	return s.element.CSld().Bg() == nil
}

// SetFollowMasterBackground sets whether the slide takes its background from
// the master.
//
// True removes the slide's own background. False gives the slide an empty one,
// leaving any it already has; use Background to give it a color. python-pptx
// 1.0.2 documents assigning to this property but has no setter; this does what
// its documentation says.
func (s *Slide) SetFollowMasterBackground(v bool) {
	switch {
	case v:
		s.element.CSld().RemoveBg()
	case s.FollowMasterBackground():
		s.Background().Fill().Background()
	}
}
