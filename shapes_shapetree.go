package pptx

import (
	"fmt"
	"iter"

	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/opc"
	"github.com/bigweeble/go-pptx/oxml"
	"github.com/bigweeble/go-pptx/util"
)

// Ported from pptx/shapes/shapetree.py.

// baseShapes holds what every shape collection shares: the shape tree element
// and the dispatch from element to concrete shape type.
type baseShapes struct {
	spTree *oxml.CT_GroupShape
	part   *SlidePart // nil for layout and master collections
}

// Len returns the number of shapes.
func (s *baseShapes) Len() int { return len(s.spTree.IterShapeElms()) }

// At returns the shape at index i.
//
// Panics on an out-of-range index, matching Python's IndexError.
func (s *baseShapes) At(i int) Shape {
	elms := s.spTree.IterShapeElms()
	if i < 0 || i >= len(elms) {
		panic(fmt.Sprintf("pptx: shape index %d out of range [0, %d)", i, len(elms)))
	}
	return shapeFactory(elms[i], s.part)
}

// All iterates the shapes in document order.
func (s *baseShapes) All() iter.Seq[Shape] {
	return func(yield func(Shape) bool) {
		for _, elm := range s.spTree.IterShapeElms() {
			if !yield(shapeFactory(elm, s.part)) {
				return
			}
		}
	}
}

// nextShapeID returns the id to assign to a newly added shape.
func (s *baseShapes) nextShapeID() int { return s.spTree.NextShapeID() }

// nextName composes the default name for a new shape, e.g. "Rectangle 3".
//
// Ported from _BaseShapes._next_shape_id usage in the add_* methods: the
// numeric suffix is the shape id minus one, which is what PowerPoint shows.
func nextName(prefix string, shapeID int) string {
	return fmt.Sprintf("%s %d", prefix, shapeID-1)
}

// baseGroupShapes is a shape collection that shapes can be added to: a slide's,
// or a group's.
//
// Ported from _BaseGroupShapes. RecalculateExtents does nothing on a slide's
// shape tree, so the methods call it without asking which this is.
type baseGroupShapes struct{ baseShapes }

// SlideShapes is the shape collection of a slide.
type SlideShapes struct{ baseGroupShapes }

// Title returns the slide's title placeholder, or nil when it has none.
//
// Ported from SlideShapes.title, which looks for the placeholder with idx 0.
func (s *SlideShapes) Title() Shape {
	for _, elm := range s.spTree.IterPhElms() {
		if (&oxml.BaseShapeElement{Element: elm}).Ph().Idx() == 0 {
			return shapeFactory(elm, s.part)
		}
	}
	return nil
}

// AddTextbox appends a text box with the given position and size.
func (s *baseGroupShapes) AddTextbox(left, top, width, height util.Length) *Shape_ {
	id := s.nextShapeID()
	sp := s.spTree.AddTextbox(id, nextName("TextBox", id), left, top, width, height)
	s.spTree.RecalculateExtents()
	return &Shape_{element: sp, part: s.part}
}

// AddShape appends an auto shape of the given preset type.
func (s *baseGroupShapes) AddShape(shapeType enum.MSO_SHAPE, left, top, width, height util.Length) (*Shape_, error) {
	spec, ok := AutoShapeTypeSpec(shapeType)
	if !ok {
		return nil, &exc.ValueError{Msg: fmt.Sprintf(
			"unknown auto shape type %v", shapeType)}
	}
	id := s.nextShapeID()
	sp := s.spTree.AddAutoshape(id, nextName(spec.BaseName, id), spec.PrstGeom,
		left, top, width, height)
	// python-pptx seeds the adjustment values from the shape spec so the shape
	// renders with its default geometry rather than PowerPoint's fallback.
	if len(spec.Guides) > 0 {
		if g := sp.PrstGeom(); g != nil {
			guides := make([]oxml.GuideValue, 0, len(spec.Guides))
			for _, gv := range spec.Guides {
				guides = append(guides, oxml.GuideValue{Name: gv.Name, Val: gv.Val})
			}
			g.RewriteGuides(guides)
		}
	}
	s.spTree.RecalculateExtents()
	return &Shape_{element: sp, part: s.part}, nil
}

// AddGroupShape appends an empty group shape. Add to it with its Shapes, or use
// GroupExisting to group shapes that are already on the slide.
func (s *baseGroupShapes) AddGroupShape() *GroupShape {
	id := s.nextShapeID()
	grpSp := s.spTree.AddGrpSp(id, nextName("Group", id))
	return &GroupShape{element: grpSp, part: s.part}
}

// GroupExisting appends a group and moves the given shapes into it, in order.
//
// Ported from the shapes argument of add_group_shape. The shapes must be on the
// same slide as this collection, because a picture or chart refers to files
// through its slide; python-pptx does not check, and writes a broken deck.
func (s *baseGroupShapes) GroupExisting(shapes ...Shape) (*GroupShape, error) {
	elms := make([]*oxml.Element, 0, len(shapes))
	for _, shape := range shapes {
		elm := shape.Element()
		if elm.Root() != s.spTree.Root() {
			return nil, &exc.ValueError{Msg: fmt.Sprintf(
				"shape %q is not on this slide", shape.Name())}
		}
		// Move a shape along with any mc:AlternateContent around it.
		for elm.Parent != nil && elm.Parent.Prefix() == "ve" {
			elm = elm.Parent
		}
		for e := s.spTree.Element; e != nil; e = e.Parent {
			if e == elm {
				return nil, &exc.ValueError{Msg: fmt.Sprintf(
					"shape %q cannot be moved inside itself", shape.Name())}
			}
		}
		elms = append(elms, elm)
	}

	group := s.AddGroupShape()
	for _, elm := range elms {
		group.element.InsertElementBefore(elm, "p:extLst")
	}
	if len(elms) > 0 {
		group.element.RecalculateExtents()
	}
	return group, nil
}

// cloneLayoutPlaceholders copies the layout's clonable placeholders onto this
// slide.
//
// Ported from SlideShapes.clone_layout_placeholders. Each clone keeps the
// layout placeholder's ph element (type, idx, orientation, size) but gets a
// fresh shape id and name, and drops the layout's position and formatting so
// the slide inherits them.
func (s *SlideShapes) cloneLayoutPlaceholders(layout *SlideLayout) error {
	for _, layoutPh := range layout.IterClonablePlaceholders() {
		if err := s.clonePlaceholder(layoutPh); err != nil {
			return err
		}
	}
	return nil
}

// clonePlaceholder appends an empty placeholder shape matching the layout's.
func (s *SlideShapes) clonePlaceholder(layoutPh *oxml.CT_Shape) error {
	id := s.nextShapeID()
	ph := layoutPh.Ph()
	if ph == nil {
		return &exc.ValueError{Msg: "layout shape is not a placeholder"}
	}

	phType, err := ph.Type().ToXML()
	if err != nil {
		// A placeholder whose type has no XML representation cannot be cloned;
		// python-pptx would raise from to_xml here.
		return err
	}

	sp := oxml.NewPlaceholderSp(id, layoutPh.ShapeName(), phType, ph.Idx(), ph.Orient(), ph.Sz())
	s.spTree.InsertElementBefore(sp.Element, "p:extLst")
	return nil
}

// SlidePlaceholders is the placeholder-only view of a slide's shapes.
type SlidePlaceholders struct {
	spTree *oxml.CT_GroupShape
	part   *SlidePart
}

// Len returns the number of placeholders.
func (p *SlidePlaceholders) Len() int { return len(p.spTree.IterPhElms()) }

// All iterates the placeholders in document order.
func (p *SlidePlaceholders) All() iter.Seq[Shape] {
	return func(yield func(Shape) bool) {
		for _, elm := range p.spTree.IterPhElms() {
			if !yield(shapeFactory(elm, p.part)) {
				return
			}
		}
	}
}

// Get returns the placeholder with the given idx.
//
// python-pptx raises KeyError for a missing idx; spec §9 maps key-style lookups
// to returned errors.
func (p *SlidePlaceholders) Get(idx int) (Shape, error) {
	for _, elm := range p.spTree.IterPhElms() {
		if (&oxml.BaseShapeElement{Element: elm}).Ph().Idx() == idx {
			return shapeFactory(elm, p.part), nil
		}
	}
	return nil, &exc.KeyError{Msg: fmt.Sprintf("no placeholder with idx %d", idx)}
}

// LayoutShapes is the shape collection of a slide layout.
//
// layout is carried so that a placeholder read from here can inherit its
// geometry from the master, which is where a template's real values live.
type LayoutShapes struct {
	spTree *oxml.CT_GroupShape
	layout *SlideLayout
}

// Len returns the number of shapes.
func (s *LayoutShapes) Len() int { return len(s.spTree.IterShapeElms()) }

// All iterates the shapes in document order.
func (s *LayoutShapes) All() iter.Seq[Shape] {
	return func(yield func(Shape) bool) {
		for _, elm := range s.spTree.IterShapeElms() {
			if !yield(layoutShapeFactory(elm, s.layout)) {
				return
			}
		}
	}
}

// LayoutPlaceholders is the placeholder-only view of a layout's shapes.
type LayoutPlaceholders struct {
	spTree *oxml.CT_GroupShape
	layout *SlideLayout
}

// Len returns the number of placeholders.
func (p *LayoutPlaceholders) Len() int { return len(p.spTree.IterPhElms()) }

// All iterates the placeholders in document order.
func (p *LayoutPlaceholders) All() iter.Seq[Shape] {
	return func(yield func(Shape) bool) {
		for _, elm := range p.spTree.IterPhElms() {
			if !yield(layoutShapeFactory(elm, p.layout)) {
				return
			}
		}
	}
}

// Get returns the layout placeholder with the given idx.
func (p *LayoutPlaceholders) Get(idx int) (Shape, error) {
	for _, elm := range p.spTree.IterPhElms() {
		if (&oxml.BaseShapeElement{Element: elm}).Ph().Idx() == idx {
			return layoutShapeFactory(elm, p.layout), nil
		}
	}
	return nil, &exc.KeyError{Msg: fmt.Sprintf("no layout placeholder with idx %d", idx)}
}

// MasterShapes is the shape collection of a slide master.
type MasterShapes struct{ spTree *oxml.CT_GroupShape }

// Len returns the number of shapes.
func (s *MasterShapes) Len() int { return len(s.spTree.IterShapeElms()) }

// All iterates the shapes in document order.
func (s *MasterShapes) All() iter.Seq[Shape] {
	return func(yield func(Shape) bool) {
		for _, elm := range s.spTree.IterShapeElms() {
			// A master placeholder is the top of the inheritance chain, so it
			// has nothing to inherit from and needs no layout.
			if !yield(shapeFactory(elm, nil)) {
				return
			}
		}
	}
}

// shapeFactory returns the concrete shape type for a shape element.
//
// Ported from the _shape_factory functions in shapetree.py. Python dispatches on
// the lxml element class; Go dispatches on the tag, which is the same
// information.
// layoutShapeFactory builds a shape belonging to a slide layout.
//
// A layout shape has no slide part; what it needs instead is the layout, so a
// placeholder can look through to the master for the geometry it inherits.
func layoutShapeFactory(elm *oxml.Element, layout *SlideLayout) Shape {
	if elm.Tag == "p:sp" {
		return &Shape_{element: oxml.AsShape(elm), layout: layout}
	}
	return shapeFactory(elm, nil)
}

func shapeFactory(elm *oxml.Element, part *SlidePart) Shape {
	switch elm.Tag {
	case "p:sp":
		return &Shape_{element: oxml.AsShape(elm), part: part}
	case "p:grpSp":
		return &GroupShape{element: oxml.AsGroupShape(elm), part: part}
	case "p:pic":
		// A p:pic carrying a video reference is a movie, not a still picture;
		// they share an element but not an API.
		if oxml.AsPicture(elm).HasVideo() {
			return &Movie{baseShape: baseShape{element: &oxml.BaseShapeElement{Element: elm}, part: part}}
		}
		return &Picture{baseShape: baseShape{element: &oxml.BaseShapeElement{Element: elm}, part: part}}
	case "p:cxnSp":
		return &Connector{baseShape: baseShape{element: &oxml.BaseShapeElement{Element: elm}, part: part}}
	case "p:graphicFrame":
		return &GraphicFrame{baseShape: baseShape{element: &oxml.BaseShapeElement{Element: elm}, part: part}}
	default:
		// contentPart and anything unmodelled still needs to appear in the
		// shape collection, so it gets the base behavior rather than being
		// skipped -- dropping it would make Len() disagree with the XML.
		return &baseShape{element: &oxml.BaseShapeElement{Element: elm}, part: part}
	}
}

// AddPicture appends a picture.
//
// When width or height is nil the missing dimension is derived from the image's
// native aspect ratio; when both are nil the image is placed at its native size,
// computed from its pixel dimensions and dpi.
func (s *baseGroupShapes) AddPicture(imagePath string, left, top util.Length, width, height *util.Length) (*Picture, error) {
	image, err := ImageFromFile(imagePath)
	if err != nil {
		return nil, err
	}
	return s.addPicture(image, left, top, width, height)
}

// AddPictureFromBytes appends a picture held in memory.
func (s *baseGroupShapes) AddPictureFromBytes(blob []byte, filename string, left, top util.Length, width, height *util.Length) (*Picture, error) {
	image, err := ImageFromBlob(blob, filename)
	if err != nil {
		return nil, err
	}
	return s.addPicture(image, left, top, width, height)
}

func (s *baseGroupShapes) addPicture(image *Image, left, top util.Length, width, height *util.Length) (*Picture, error) {
	if s.part == nil {
		return nil, &exc.ValueError{Msg: "pictures can only be added to a slide"}
	}

	imagePart, err := s.part.pkg.getOrAddImagePart(image)
	if err != nil {
		return nil, err
	}
	// The slide relates to the image part; the rId is what the a:blip carries.
	rID := s.part.part.RelateTo(imagePart.Part(), opc.RT_IMAGE)

	cx, cy := image.Scale(width, height)
	id := s.nextShapeID()
	pic := s.spTree.AddPic(id, nextName("Picture", id), imagePart.Desc(), rID,
		left, top, cx, cy)
	s.spTree.RecalculateExtents()

	return &Picture{baseShape: baseShape{
		element: &oxml.BaseShapeElement{Element: pic.Element}, part: s.part,
	}}, nil
}
