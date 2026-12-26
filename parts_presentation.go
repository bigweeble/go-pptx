package pptx

import (
	"fmt"

	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/opc"
	"github.com/bigweeble/go-pptx/oxml"
)

// Ported from pptx/parts/presentation.py and pptx/parts/slide.py.
//
// python-pptx gives each part kind its own class deriving from XmlPart. The
// port keeps opc.Part as the single storage type and layers these thin typed
// views over it, because Go's lack of inheritance would otherwise mean
// duplicating the part machinery per kind.

// PresentationPart is the /ppt/presentation.xml part.
type PresentationPart struct {
	part *opc.Part
	pkg  *Package
}

// Part returns the underlying package part.
func (p *PresentationPart) Part() *opc.Part { return p.part }

// Element returns the `p:presentation` root element.
func (p *PresentationPart) Element() *oxml.CT_Presentation {
	return &oxml.CT_Presentation{Element: p.part.Element}
}

// Presentation returns the domain object for this part.
func (p *PresentationPart) Presentation() *Presentation {
	return &Presentation{part: p, element: p.Element()}
}

// RelatedSlide returns the slide part referenced by rId.
func (p *PresentationPart) RelatedSlide(rID string) (*SlidePart, error) {
	part, err := p.part.RelatedPart(rID)
	if err != nil {
		return nil, err
	}
	return &SlidePart{part: part, pkg: p.pkg}, nil
}

// RelatedSlideMaster returns the slide-master part referenced by rId.
func (p *PresentationPart) RelatedSlideMaster(rID string) (*SlideMasterPart, error) {
	part, err := p.part.RelatedPart(rID)
	if err != nil {
		return nil, err
	}
	return &SlideMasterPart{part: part, pkg: p.pkg}, nil
}

// GetSlide returns the slide with the given slide id, or nil when absent.
func (p *PresentationPart) GetSlide(slideID int) *Slide {
	for _, sldID := range p.Element().GetOrAddSldIdLst().SldIdLst() {
		if sldID.ID() != slideID {
			continue
		}
		sp, err := p.RelatedSlide(sldID.RID())
		if err != nil {
			return nil
		}
		return sp.Slide()
	}
	return nil
}

// AddSlide creates a new slide part from a layout and returns its rId and part.
func (p *PresentationPart) AddSlide(layout *SlideLayout) (string, *SlidePart, error) {
	partname := p.nextSlidePartname()
	slidePart, err := newSlidePart(partname, p.pkg, layout)
	if err != nil {
		return "", nil, err
	}
	rID := p.part.RelateTo(slidePart.part, opc.RT_SLIDE)
	return rID, slidePart, nil
}

// nextSlidePartname returns the first unused /ppt/slides/slideN.xml partname.
func (p *PresentationPart) nextSlidePartname() opc.PackURI {
	return p.pkg.pkg.NextPartname("/ppt/slides/slide%d.xml")
}

// SlideMasterPart is a /ppt/slideMasters/slideMasterN.xml part.
type SlideMasterPart struct {
	part *opc.Part
	pkg  *Package
}

// Part returns the underlying package part.
func (p *SlideMasterPart) Part() *opc.Part { return p.part }

// SlideMaster returns the domain object for this part.
func (p *SlideMasterPart) SlideMaster() *SlideMaster {
	return &SlideMaster{part: p, element: oxml.AsSlideMaster(p.part.Element)}
}

// RelatedSlideLayout returns the slide-layout part referenced by rId.
func (p *SlideMasterPart) RelatedSlideLayout(rID string) (*SlideLayoutPart, error) {
	part, err := p.part.RelatedPart(rID)
	if err != nil {
		return nil, err
	}
	return &SlideLayoutPart{part: part, pkg: p.pkg}, nil
}

// SlideLayoutPart is a /ppt/slideLayouts/slideLayoutN.xml part.
type SlideLayoutPart struct {
	part *opc.Part
	pkg  *Package
}

// Part returns the underlying package part.
func (p *SlideLayoutPart) Part() *opc.Part { return p.part }

// SlideLayout returns the domain object for this part.
func (p *SlideLayoutPart) SlideLayout() *SlideLayout {
	return &SlideLayout{part: p, element: oxml.AsSlideLayout(p.part.Element)}
}

// SlideMaster returns the master this layout belongs to.
func (p *SlideLayoutPart) SlideMaster() (*SlideMaster, error) {
	master, err := p.part.PartRelatedBy(opc.RT_SLIDE_MASTER)
	if err != nil {
		return nil, err
	}
	return (&SlideMasterPart{part: master, pkg: p.pkg}).SlideMaster(), nil
}

// SlidePart is a /ppt/slides/slideN.xml part.
type SlidePart struct {
	part *opc.Part
	pkg  *Package
}

// Part returns the underlying package part.
func (p *SlidePart) Part() *opc.Part { return p.part }

// Slide returns the domain object for this part.
func (p *SlidePart) Slide() *Slide {
	return &Slide{part: p, element: oxml.AsSlide(p.part.Element)}
}

// SlideLayout returns the layout this slide is based on.
func (p *SlidePart) SlideLayout() (*SlideLayout, error) {
	layout, err := p.part.PartRelatedBy(opc.RT_SLIDE_LAYOUT)
	if err != nil {
		return nil, err
	}
	return (&SlideLayoutPart{part: layout, pkg: p.pkg}).SlideLayout(), nil
}

// SlideID returns this slide's id as recorded in the presentation's slide list.
func (p *SlidePart) SlideID() (int, error) {
	prsPart := p.pkg.PresentationPart()
	for _, sldID := range prsPart.Element().GetOrAddSldIdLst().SldIdLst() {
		target, err := prsPart.part.RelatedPart(sldID.RID())
		if err != nil {
			continue
		}
		if target == p.part {
			return sldID.ID(), nil
		}
	}
	return 0, &exc.ValueError{Msg: fmt.Sprintf(
		"slide part %s is not referenced by the presentation", p.part.Partname)}
}

// newSlidePart creates a slide part cloned from a layout.
//
// Ported from SlidePart.new: the slide starts from an empty `p:sld` tree, is
// related to its layout, and then inherits the layout's placeholders.
func newSlidePart(partname opc.PackURI, pkg *Package, layout *SlideLayout) (*SlidePart, error) {
	sld := oxml.NewSlide()
	part := opc.NewXmlPart(partname, opc.CT_PML_SLIDE, sld.Element, pkg.pkg)
	pkg.pkg.AddPart(part)

	sp := &SlidePart{part: part, pkg: pkg}
	part.RelateTo(layout.part.part, opc.RT_SLIDE_LAYOUT)

	if err := sp.Slide().Shapes().cloneLayoutPlaceholders(layout); err != nil {
		return nil, err
	}
	return sp, nil
}
