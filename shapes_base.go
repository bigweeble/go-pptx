package pptx

import (
	"fmt"

	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/oxml"
	"github.com/bigweeble/go-pptx/util"
)

// Ported from pptx/shapes/base.py.

// Shape is implemented by every shape type on a slide, layout or master.
//
// python-pptx expresses this as a BaseShape class hierarchy; Go uses an
// interface so a shape collection can hold mixed types, with baseShape
// supplying the shared implementation by embedding.
type Shape interface {
	// ShapeID is the shape's integer id, unique within the slide.
	ShapeID() int
	// Name is the shape's name as shown in PowerPoint's selection pane.
	Name() string
	// SetName sets the shape's name.
	SetName(string)
	// ShapeType classifies the shape.
	ShapeType() enum.MSO_SHAPE_TYPE

	// Left is the shape's distance from the left slide edge, nil when
	// inherited from a layout placeholder.
	Left() *util.Length
	// SetLeft sets the shape's left offset.
	SetLeft(util.Length)
	// Top is the shape's distance from the top slide edge, nil when inherited.
	Top() *util.Length
	// SetTop sets the shape's top offset.
	SetTop(util.Length)
	// Width is the shape's width, nil when inherited.
	Width() *util.Length
	// SetWidth sets the shape's width.
	SetWidth(util.Length)
	// Height is the shape's height, nil when inherited.
	Height() *util.Length
	// SetHeight sets the shape's height.
	SetHeight(util.Length)

	// Rotation is the clockwise rotation in degrees.
	Rotation() float64
	// SetRotation sets the clockwise rotation in degrees.
	SetRotation(float64)

	// HasTextFrame reports whether the shape can contain text.
	HasTextFrame() bool
	// IsPlaceholder reports whether the shape is a placeholder.
	IsPlaceholder() bool

	// Element returns the underlying shape element.
	Element() *oxml.Element
}

// baseShape is the shared implementation behind every shape type.
type baseShape struct {
	element *oxml.BaseShapeElement
	part    *SlidePart
}

// ShapeID is the shape's integer id.
func (s *baseShape) ShapeID() int { return s.element.ShapeID() }

// Name is the shape's name.
func (s *baseShape) Name() string { return s.element.ShapeName() }

// SetName sets the shape's name.
func (s *baseShape) SetName(v string) { s.element.SetShapeName(v) }

// Element returns the underlying shape element.
func (s *baseShape) Element() *oxml.Element { return s.element.Element }

// Left is the shape's left offset, nil when the shape has no transform of its
// own and inherits one.
func (s *baseShape) Left() *util.Length {
	return effectiveLength(s.element, s.part, nil, pickX)
}

// SetLeft sets the shape's left offset.
func (s *baseShape) SetLeft(v util.Length) { s.element.SetX(v) }

// Top is the shape's top offset, nil when inherited.
func (s *baseShape) Top() *util.Length {
	return effectiveLength(s.element, s.part, nil, pickY)
}

// SetTop sets the shape's top offset.
func (s *baseShape) SetTop(v util.Length) { s.element.SetY(v) }

// Width is the shape's width, nil when inherited.
func (s *baseShape) Width() *util.Length {
	return effectiveLength(s.element, s.part, nil, pickCX)
}

// SetWidth sets the shape's width.
func (s *baseShape) SetWidth(v util.Length) { s.element.SetCX(v) }

// Height is the shape's height, nil when inherited.
func (s *baseShape) Height() *util.Length {
	return effectiveLength(s.element, s.part, nil, pickCY)
}

// SetHeight sets the shape's height.
func (s *baseShape) SetHeight(v util.Length) { s.element.SetCY(v) }

// Rotation is the clockwise rotation in degrees.
func (s *baseShape) Rotation() float64 { return s.element.Rot() }

// SetRotation sets the clockwise rotation in degrees.
func (s *baseShape) SetRotation(v float64) { s.element.SetRot(v) }

// HasTextFrame reports whether the shape can contain text. False for the base
// type; overridden where it is true.
func (s *baseShape) HasTextFrame() bool { return false }

// IsPlaceholder reports whether the shape is a placeholder.
func (s *baseShape) IsPlaceholder() bool { return s.element.HasPhElm() }

// PlaceholderFormat returns the placeholder's type and idx.
//
// Returns nil when the shape is not a placeholder, where python-pptx would
// raise on attribute access.
func (s *baseShape) PlaceholderFormat() *PlaceholderFormat {
	ph := s.element.Ph()
	if ph == nil {
		return nil
	}
	return &PlaceholderFormat{ph: ph}
}

// ShapeType classifies the shape. The base implementation reports the
// unhelpful-but-honest MIXED, and every concrete type overrides it.
func (s *baseShape) ShapeType() enum.MSO_SHAPE_TYPE { return enum.MSO_SHAPE_TYPE_MIXED }

// PlaceholderFormat exposes a placeholder's type and index.
type PlaceholderFormat struct{ ph *oxml.CT_Placeholder }

// Idx is the placeholder's index, which links a slide placeholder to the layout
// placeholder it inherits from.
func (p *PlaceholderFormat) Idx() int { return p.ph.Idx() }

// Type is the placeholder's type, e.g. title or body.
func (p *PlaceholderFormat) Type() enum.PP_PLACEHOLDER { return p.ph.Type() }

// Shape_ is an auto shape, text box, or placeholder — a `p:sp` element.
//
// The trailing underscore avoids colliding with the Shape interface. python-pptx
// names the class Shape and the base class BaseShape; Go needs the interface to
// carry the general name so collections can hold mixed shape types.
type Shape_ struct {
	element *oxml.CT_Shape
	part    *SlidePart
	// layout is set only when this shape IS a layout's own placeholder, so
	// that it can inherit its geometry from the master.
	layout *SlideLayout
}

// base returns the shape as the element type the inheritance helpers take.
func (s *Shape_) base() *oxml.BaseShapeElement {
	return &oxml.BaseShapeElement{Element: s.element.Element}
}

// ShapeID is the shape's integer id.
func (s *Shape_) ShapeID() int { return s.element.ShapeID() }

// Name is the shape's name.
func (s *Shape_) Name() string { return s.element.ShapeName() }

// SetName sets the shape's name.
func (s *Shape_) SetName(v string) { s.element.SetShapeName(v) }

// Element returns the underlying `p:sp` element.
func (s *Shape_) Element() *oxml.Element { return s.element.Element }

// Left is the shape's effective left offset.
//
// A placeholder with no offset of its own reports the one it inherits from its
// layout, or from the master where the layout is also silent — which is where
// the values in the bundled template actually live.
func (s *Shape_) Left() *util.Length {
	return effectiveLength(s.base(), s.part, s.layout, pickX)
}

// SetLeft sets the shape's left offset.
func (s *Shape_) SetLeft(v util.Length) { s.element.SetX(v) }

// Top is the shape's effective top offset, inherited from the layout or master when
// the shape has none of its own.
func (s *Shape_) Top() *util.Length {
	return effectiveLength(s.base(), s.part, s.layout, pickY)
}

// SetTop sets the shape's top offset.
func (s *Shape_) SetTop(v util.Length) { s.element.SetY(v) }

// Width is the shape's effective width, inherited from the layout or master when
// the shape has none of its own.
func (s *Shape_) Width() *util.Length {
	return effectiveLength(s.base(), s.part, s.layout, pickCX)
}

// SetWidth sets the shape's width.
func (s *Shape_) SetWidth(v util.Length) { s.element.SetCX(v) }

// Height is the shape's effective height, inherited from the layout or master when
// the shape has none of its own.
func (s *Shape_) Height() *util.Length {
	return effectiveLength(s.base(), s.part, s.layout, pickCY)
}

// SetHeight sets the shape's height.
func (s *Shape_) SetHeight(v util.Length) { s.element.SetCY(v) }

// Rotation is the clockwise rotation in degrees.
func (s *Shape_) Rotation() float64 { return s.element.Rot() }

// SetRotation sets the clockwise rotation in degrees.
func (s *Shape_) SetRotation(v float64) { s.element.SetRot(v) }

// IsPlaceholder reports whether the shape is a placeholder.
func (s *Shape_) IsPlaceholder() bool { return s.element.HasPhElm() }

// PlaceholderFormat returns the placeholder's type and idx, or nil.
func (s *Shape_) PlaceholderFormat() *PlaceholderFormat {
	ph := s.element.Ph()
	if ph == nil {
		return nil
	}
	return &PlaceholderFormat{ph: ph}
}

// HasTextFrame is always true for a `p:sp`: the schema gives it a text body.
func (s *Shape_) HasTextFrame() bool { return true }

// TextFrame returns the shape's text frame, creating the `p:txBody` if needed.
func (s *Shape_) TextFrame() *TextFrame {
	return &TextFrame{txBody: s.element.GetOrAddTxBody(), part: s.part}
}

// Text is the shape's full text, with paragraphs separated by newlines.
func (s *Shape_) Text() string { return s.TextFrame().Text() }

// SetText replaces the shape's text.
func (s *Shape_) SetText(v string) { s.TextFrame().SetText(v) }

// ShapeType classifies the shape as a placeholder, text box, auto shape or
// freeform.
//
// Ported from Shape.shape_type. Order matters: a placeholder is reported as
// such even though it also has preset geometry.
func (s *Shape_) ShapeType() enum.MSO_SHAPE_TYPE {
	switch {
	case s.IsPlaceholder():
		return enum.MSO_SHAPE_TYPE_PLACEHOLDER
	case s.element.IsTextbox():
		return enum.MSO_SHAPE_TYPE_TEXT_BOX
	case s.element.HasCustomGeometry():
		return enum.MSO_SHAPE_TYPE_FREEFORM
	case s.element.IsAutoshape():
		return enum.MSO_SHAPE_TYPE_AUTO_SHAPE
	}
	return enum.MSO_SHAPE_TYPE_MIXED
}

// AutoShapeType returns the shape's preset geometry as an enum member, and
// whether it has one.
func (s *Shape_) AutoShapeType() (enum.MSO_SHAPE, bool) {
	prst, ok := s.element.Prst()
	if !ok {
		return 0, false
	}
	return AutoShapeTypeFromPrst(prst)
}

// GroupShape is a `p:grpSp` element containing other shapes.
type GroupShape struct {
	element *oxml.CT_GroupShape
	part    *SlidePart
}

// ShapeID is the group's integer id.
func (g *GroupShape) ShapeID() int { return g.element.ShapeID() }

// Name is the group's name.
func (g *GroupShape) Name() string { return g.element.ShapeName() }

// SetName sets the group's name.
func (g *GroupShape) SetName(v string) { g.element.SetShapeName(v) }

// Element returns the underlying `p:grpSp` element.
func (g *GroupShape) Element() *oxml.Element { return g.element.Element }

// Left is the group's left offset, nil when it has no transform.
func (g *GroupShape) Left() *util.Length { return g.element.X() }

// SetLeft sets the group's left offset.
func (g *GroupShape) SetLeft(v util.Length) { g.element.GetOrAddXfrm().SetX(v) }

// Top is the group's top offset, nil when it has no transform.
func (g *GroupShape) Top() *util.Length { return g.element.Y() }

// SetTop sets the group's top offset.
func (g *GroupShape) SetTop(v util.Length) { g.element.GetOrAddXfrm().SetY(v) }

// Width is the group's width, nil when it has no transform.
func (g *GroupShape) Width() *util.Length { return g.element.CX() }

// SetWidth sets the group's width.
func (g *GroupShape) SetWidth(v util.Length) { g.element.GetOrAddXfrm().SetCX(v) }

// Height is the group's height, nil when it has no transform.
func (g *GroupShape) Height() *util.Length { return g.element.CY() }

// SetHeight sets the group's height.
func (g *GroupShape) SetHeight(v util.Length) { g.element.GetOrAddXfrm().SetCY(v) }

// Rotation is the clockwise rotation in degrees.
func (g *GroupShape) Rotation() float64 { return g.element.Rot() }

// SetRotation sets the clockwise rotation in degrees.
func (g *GroupShape) SetRotation(v float64) { g.element.GetOrAddXfrm().SetRot(v) }

// HasTextFrame is false: a group shape holds shapes, not text.
func (g *GroupShape) HasTextFrame() bool { return false }

// IsPlaceholder reports whether the group is a placeholder.
func (g *GroupShape) IsPlaceholder() bool { return g.element.HasPhElm() }

// ShapeType reports a group.
func (g *GroupShape) ShapeType() enum.MSO_SHAPE_TYPE { return enum.MSO_SHAPE_TYPE_GROUP }

// Shapes returns the shapes contained in this group.
func (g *GroupShape) Shapes() *GroupShapes {
	return &GroupShapes{baseGroupShapes{baseShapes{spTree: g.element, part: g.part}}}
}

// GroupShapes is the shape collection inside a group shape.
//
// Adding a shape resizes the group, and any group around it, to fit what it
// contains. As in python-pptx, that discards any scaling the group had, such as
// from being resized in PowerPoint. PowerPoint does not allow tables in groups,
// so there is no AddTable.
type GroupShapes struct{ baseGroupShapes }

// Picture is a `p:pic` element.
type Picture struct{ baseShape }

// ShapeType reports a picture.
func (p *Picture) ShapeType() enum.MSO_SHAPE_TYPE { return enum.MSO_SHAPE_TYPE_PICTURE }

// Connector is a `p:cxnSp` element.
type Connector struct{ baseShape }

// ShapeType reports a line, which is how PowerPoint classifies a connector.
func (c *Connector) ShapeType() enum.MSO_SHAPE_TYPE { return enum.MSO_SHAPE_TYPE_LINE }

// GraphicFrame is a `p:graphicFrame` element, the container for a table, chart
// or embedded object.
type GraphicFrame struct{ baseShape }

// HasTable reports whether the frame contains a table.
func (f *GraphicFrame) HasTable() bool {
	return len(f.element.XPath(".//a:tbl")) > 0
}

// HasChart reports whether the frame contains a chart.
func (f *GraphicFrame) HasChart() bool {
	return len(f.element.XPath(".//c:chart")) > 0
}

// ShapeType classifies the frame by what it contains.
func (f *GraphicFrame) ShapeType() enum.MSO_SHAPE_TYPE {
	switch {
	case f.HasTable():
		return enum.MSO_SHAPE_TYPE_TABLE
	case f.HasChart():
		return enum.MSO_SHAPE_TYPE_CHART
	}
	return enum.MSO_SHAPE_TYPE_MIXED
}

// Crop returns the picture's crop insets as fractions of the original image.
func (p *Picture) Crop() (left, top, right, bottom float64) { return cropOf(p.element.Element) }

func cropOf(pic *oxml.Element) (left, top, right, bottom float64) {
	src := oxml.AsPicture(pic).SrcRect()
	if src == nil {
		return 0, 0, 0, 0
	}
	return src.L(), src.T(), src.R(), src.B()
}

// SetCrop sets the picture's crop insets as fractions of the original image.
func (p *Picture) SetCrop(left, top, right, bottom float64) {
	oxml.AsPicture(p.element.Element).Crop(left, top, right, bottom)
}

// Desc returns the picture's alt text.
func (p *Picture) Desc() string { return oxml.AsPicture(p.element.Element).Desc() }

// SetDesc sets the picture's alt text.
func (p *Picture) SetDesc(v string) { oxml.AsPicture(p.element.Element).SetDesc(v) }

// ImageRID returns the relationship id of the image part this picture displays.
func (p *Picture) ImageRID() string {
	blip := oxml.AsPicture(p.element.Element).Blip()
	if blip == nil {
		return ""
	}
	return blip.REmbed()
}

// Image returns the picture's image, with its bytes, format and size.
//
// It is an error when the picture is linked to a file rather than embedded.
func (p *Picture) Image() (*Image, error) {
	rID := p.ImageRID()
	if rID == "" {
		return nil, &exc.ValueError{Msg: "no embedded image"}
	}
	return relatedImage(p.part, rID)
}

// Line returns the picture's outline, which is how it is given a border.
func (p *Picture) Line() *LineFormat { return &LineFormat{spPr: p.element.SpPr()} }

// AutoShapeType returns the shape the picture is cropped to, a rectangle unless
// changed, and false when it is a custom outline.
func (p *Picture) AutoShapeType() (enum.MSO_SHAPE, bool) {
	prstGeom := p.element.SpPr().PrstGeom()
	if prstGeom == nil {
		return 0, false
	}
	return AutoShapeTypeFromPrst(prstGeom.GetDefault("prst", ""))
}

// SetAutoShapeType crops the picture to a shape, such as an ellipse. The part of
// the picture outside the shape is not shown.
//
// Changing the shape clears its adjustments, such as a corner radius, because
// they mean something different on another shape. python-pptx keeps them.
func (p *Picture) SetAutoShapeType(shapeType enum.MSO_SHAPE) error {
	spec, ok := AutoShapeTypeSpec(shapeType)
	if !ok {
		return &exc.ValueError{Msg: fmt.Sprintf("unknown auto shape type %v", shapeType)}
	}
	spPr := p.element.SpPr()
	spPr.RemoveCustGeom()
	geom := &oxml.CT_PresetGeometry2D{Element: spPr.GetOrAddPrstGeom()}
	if prst, _ := geom.Prst(); prst != spec.PrstGeom {
		geom.SetPrst(spec.PrstGeom)
		geom.RewriteGuides(nil)
	}
	return nil
}

// relatedImage returns the image a slide holds under a relationship id.
func relatedImage(part *SlidePart, rID string) (*Image, error) {
	if part == nil {
		return nil, &exc.ValueError{Msg: "shape is not on a slide"}
	}
	image, err := part.part.RelatedPart(rID)
	if err != nil {
		return nil, err
	}
	return ImageFromBlob(image.Blob_, image.Partname.Filename())
}

// A graphic frame keeps its transform in a direct `p:xfrm` child rather than
// under `p:spPr`, which it does not have. oxml resolves that per shape tag, so
// the position and size accessors are inherited from baseShape unchanged.
