package pptx

import (
	"fmt"
	"iter"

	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/opc"
	"github.com/bigweeble/go-pptx/oxml"
	"github.com/bigweeble/go-pptx/util"
)

// Ported from pptx/presentation.py.

// Presentation is the top-level object: a PowerPoint file's slides, layouts,
// masters and page setup.
type Presentation struct {
	part    *PresentationPart
	element *oxml.CT_Presentation
}

// Part returns the presentation part backing this object.
func (p *Presentation) Part() *PresentationPart { return p.part }

// Slides returns the presentation's slide collection.
func (p *Presentation) Slides() *Slides {
	return &Slides{
		sldIdLst: p.element.GetOrAddSldIdLst(),
		prs:      p,
	}
}

// SlideMasters returns the presentation's slide masters.
func (p *Presentation) SlideMasters() *SlideMasters {
	return &SlideMasters{
		sldMasterIdLst: p.element.GetOrAddSldMasterIdLst(),
		prs:            p,
	}
}

// SlideLayouts returns the layouts of the first slide master.
//
// Ported from Presentation.slide_layouts, which likewise reads through
// slide_masters[0] — a presentation with multiple masters must be navigated via
// SlideMasters.
func (p *Presentation) SlideLayouts() (*SlideLayouts, error) {
	masters := p.SlideMasters()
	if masters.Len() == 0 {
		return nil, &exc.ValueError{Msg: "presentation has no slide master"}
	}
	master, err := masters.At(0)
	if err != nil {
		return nil, err
	}
	return master.SlideLayouts(), nil
}

// SlideWidth is the slide width in EMU, or nil when the presentation declares
// no slide size.
func (p *Presentation) SlideWidth() *util.Length {
	sldSz := p.element.SldSz()
	if sldSz == nil {
		return nil
	}
	v := sldSz.CX()
	return &v
}

// SetSlideWidth sets the slide width.
func (p *Presentation) SetSlideWidth(v util.Length) { p.element.GetOrAddSldSz().SetCX(v) }

// SlideHeight is the slide height in EMU, or nil when unset.
func (p *Presentation) SlideHeight() *util.Length {
	sldSz := p.element.SldSz()
	if sldSz == nil {
		return nil
	}
	v := sldSz.CY()
	return &v
}

// SetSlideHeight sets the slide height.
func (p *Presentation) SetSlideHeight(v util.Length) { p.element.GetOrAddSldSz().SetCY(v) }

// Save writes the presentation to path.
//
// It returns an error, leaving any existing file alone, if text set on the
// presentation holds something XML cannot, such as invalid UTF-8.
func (p *Presentation) Save(path string) error { return p.part.pkg.SaveTo(path) }

// Slides is the ordered collection of slides in a presentation.
//
// Ported from pptx.slide.Slides. python-pptx exposes this as a Sequence; Go
// gets Len/At plus a range-over-func iterator.
type Slides struct {
	sldIdLst *oxml.CT_SlideIdList
	prs      *Presentation
}

// Len returns the number of slides.
func (s *Slides) Len() int { return len(s.sldIdLst.SldIdLst()) }

// At returns the slide at index i.
//
// Panics on an out-of-range index, matching Python's IndexError and Go's own
// slice semantics (spec §9).
func (s *Slides) At(i int) *Slide {
	entries := s.sldIdLst.SldIdLst()
	if i < 0 || i >= len(entries) {
		panic(fmt.Sprintf("pptx: slide index %d out of range [0, %d)", i, len(entries)))
	}
	part, err := s.prs.part.RelatedSlide(entries[i].RID())
	if err != nil {
		panic(err)
	}
	return part.Slide()
}

// All iterates the slides in order.
func (s *Slides) All() iter.Seq[*Slide] {
	return func(yield func(*Slide) bool) {
		for i := 0; i < s.Len(); i++ {
			if !yield(s.At(i)) {
				return
			}
		}
	}
}

// Add appends a new slide based on layout.
func (s *Slides) Add(layout *SlideLayout) (*Slide, error) {
	rID, slidePart, err := s.prs.part.AddSlide(layout)
	if err != nil {
		return nil, err
	}
	s.sldIdLst.AddSldId(rID)
	return slidePart.Slide(), nil
}

// Index returns the position of slide in the collection.
func (s *Slides) Index(slide *Slide) (int, error) {
	for i, entry := range s.sldIdLst.SldIdLst() {
		part, err := s.prs.part.RelatedSlide(entry.RID())
		if err != nil {
			continue
		}
		if part.part == slide.part.part {
			return i, nil
		}
	}
	return 0, &exc.ValueError{Msg: "slide is not in this presentation"}
}

// GetBySlideID returns the slide with the given slide id, or nil.
func (s *Slides) GetBySlideID(slideID int) *Slide {
	return s.prs.part.GetSlide(slideID)
}

// SlideMasters is the collection of slide masters in a presentation.
type SlideMasters struct {
	sldMasterIdLst *oxml.CT_SlideMasterIdList
	prs            *Presentation
}

// Len returns the number of slide masters.
func (s *SlideMasters) Len() int { return len(s.sldMasterIdLst.SldMasterIdLst()) }

// At returns the slide master at index i.
func (s *SlideMasters) At(i int) (*SlideMaster, error) {
	entries := s.sldMasterIdLst.SldMasterIdLst()
	if i < 0 || i >= len(entries) {
		return nil, &exc.ValueError{Msg: fmt.Sprintf(
			"slide master index %d out of range [0, %d)", i, len(entries))}
	}
	part, err := s.prs.part.RelatedSlideMaster(entries[i].RID())
	if err != nil {
		return nil, err
	}
	return part.SlideMaster(), nil
}

// All iterates the slide masters in order.
func (s *SlideMasters) All() iter.Seq[*SlideMaster] {
	return func(yield func(*SlideMaster) bool) {
		for i := 0; i < s.Len(); i++ {
			m, err := s.At(i)
			if err != nil {
				return
			}
			if !yield(m) {
				return
			}
		}
	}
}

// Package couples an OPC package with the presentation-specific behavior layered
// over it.
//
// Ported from pptx.package.Package, which subclasses OpcPackage; Go composes
// instead.
type Package struct {
	pkg *opc.OpcPackage
}

// PresentationPart returns the package's main document part.
func (p *Package) PresentationPart() *PresentationPart {
	main, err := p.pkg.MainDocumentPart()
	if err != nil {
		panic(err)
	}
	return &PresentationPart{part: main, pkg: p}
}

// SaveTo writes the package to path.
func (p *Package) SaveTo(path string) error { return p.pkg.SaveTo(path) }

// OpcPackage exposes the underlying package for callers that need part-level
// access.
func (p *Package) OpcPackage() *opc.OpcPackage { return p.pkg }
