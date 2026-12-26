package oxml

import (
	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/util"
)

// BaseShapeElement provides the behavior python-pptx's BaseShapeElement mixes
// into CT_Shape, CT_Picture, CT_Connector, CT_GraphicalObjectFrame and
// CT_GroupShape.
//
// Ported from pptx/oxml/shapes/shared.py. Python gets this by inheritance; Go
// gets it by embedding, so each concrete shape element embeds this struct and
// inherits the methods by promotion.
//
// Where a shape keeps its transform depends on the shape, so Xfrm and
// GetOrAddXfrm dispatch on the element's tag rather than assuming `p:spPr`.
// python-pptx expresses that difference by overriding the two methods in the
// subclasses; Go's embedding does not dispatch back to an outer type, so an
// override there would fix only direct calls and leave the fourteen accessors
// that reach the transform through these two still bound to the base. Keeping
// the knowledge in one place is what makes those fourteen correct for every
// shape type.
type BaseShapeElement struct{ *Element }

// SpPr returns the `p:spPr` child.
//
// Required by the schema for the shape types that have one; a missing one is
// corrupt XML, so this panics rather than returning nil. Group shapes and
// graphic frames have no `p:spPr` — reach their transform via Xfrm instead.
func (e *BaseShapeElement) SpPr() *CT_ShapeProperties {
	return &CT_ShapeProperties{e.MustFind("p:spPr")}
}

// Xfrm returns the shape's transform, or nil when it has none.
func (e *BaseShapeElement) Xfrm() *CT_Transform2D {
	switch e.Tag {
	case "p:grpSp", "p:spTree":
		// A group's transform lives under `p:grpSpPr`, and carries the child
		// offset and extent that map descendant coordinates onto the slide.
		return (&CT_GroupShapeProperties{e.MustFind("p:grpSpPr")}).Xfrm()
	case "p:graphicFrame":
		// A graphic frame has no shape properties at all; its transform is a
		// direct `p:xfrm` child.
		if n := e.Find("p:xfrm"); n != nil {
			return &CT_Transform2D{n}
		}
		return nil
	}
	return e.SpPr().Xfrm()
}

// GetOrAddXfrm returns the shape's transform, adding it if absent.
func (e *BaseShapeElement) GetOrAddXfrm() *CT_Transform2D {
	switch e.Tag {
	case "p:grpSp", "p:spTree":
		return (&CT_GroupShapeProperties{e.MustFind("p:grpSpPr")}).GetOrAddXfrm()
	case "p:graphicFrame":
		return &CT_Transform2D{e.GetOrAdd("p:xfrm", "a:graphic")}
	}
	return e.SpPr().GetOrAddXfrm()
}

// X is the shape's left offset, or nil when it has no transform.
func (e *BaseShapeElement) X() *util.Length {
	if xfrm := e.Xfrm(); xfrm != nil {
		return xfrm.X()
	}
	return nil
}

// SetX sets the shape's left offset.
func (e *BaseShapeElement) SetX(v util.Length) { e.GetOrAddXfrm().SetX(v) }

// Y is the shape's top offset, or nil when it has no transform.
func (e *BaseShapeElement) Y() *util.Length {
	if xfrm := e.Xfrm(); xfrm != nil {
		return xfrm.Y()
	}
	return nil
}

// SetY sets the shape's top offset.
func (e *BaseShapeElement) SetY(v util.Length) { e.GetOrAddXfrm().SetY(v) }

// CX is the shape's width, or nil when it has no transform.
func (e *BaseShapeElement) CX() *util.Length {
	if xfrm := e.Xfrm(); xfrm != nil {
		return xfrm.CX()
	}
	return nil
}

// SetCX sets the shape's width.
func (e *BaseShapeElement) SetCX(v util.Length) { e.GetOrAddXfrm().SetCX(v) }

// CY is the shape's height, or nil when it has no transform.
func (e *BaseShapeElement) CY() *util.Length {
	if xfrm := e.Xfrm(); xfrm != nil {
		return xfrm.CY()
	}
	return nil
}

// SetCY sets the shape's height.
func (e *BaseShapeElement) SetCY(v util.Length) { e.GetOrAddXfrm().SetCY(v) }

// FlipH reports whether the shape is flipped horizontally.
func (e *BaseShapeElement) FlipH() bool {
	if xfrm := e.Xfrm(); xfrm != nil {
		return xfrm.FlipH()
	}
	return false
}

// SetFlipH sets the horizontal flip.
func (e *BaseShapeElement) SetFlipH(v bool) { e.GetOrAddXfrm().SetFlipH(v) }

// FlipV reports whether the shape is flipped vertically.
func (e *BaseShapeElement) FlipV() bool {
	if xfrm := e.Xfrm(); xfrm != nil {
		return xfrm.FlipV()
	}
	return false
}

// SetFlipV sets the vertical flip.
func (e *BaseShapeElement) SetFlipV(v bool) { e.GetOrAddXfrm().SetFlipV(v) }

// Rot is the clockwise rotation in degrees, 0 when the shape has no transform.
func (e *BaseShapeElement) Rot() float64 {
	xfrm := e.Xfrm()
	if xfrm == nil {
		return 0.0
	}
	return xfrm.Rot()
}

// SetRot sets the clockwise rotation in degrees.
func (e *BaseShapeElement) SetRot(v float64) { e.GetOrAddXfrm().SetRot(v) }

// NvXxPr returns the shape's non-visual-properties element, whose tag varies by
// shape type (`p:nvSpPr`, `p:nvPicPr`, …) and which is always the first child.
func (e *BaseShapeElement) NvXxPr() *Element {
	for _, c := range e.Children {
		if c.Kind == NodeElement {
			return c
		}
	}
	panic(&exc.InvalidXmlError{Msg: "shape element " + e.Tag + " has no non-visual properties child"})
}

// CNvPr returns the `p:cNvPr` grandchild carrying the shape's id and name.
func (e *BaseShapeElement) CNvPr() *CT_NonVisualDrawingProps {
	return &CT_NonVisualDrawingProps{e.NvXxPr().MustFind("p:cNvPr")}
}

// ShapeID is the shape's integer id.
func (e *BaseShapeElement) ShapeID() int { return e.CNvPr().ID() }

// ShapeName is the shape's name.
func (e *BaseShapeElement) ShapeName() string { return e.CNvPr().Name() }

// SetShapeName sets the shape's name.
func (e *BaseShapeElement) SetShapeName(v string) { e.CNvPr().SetName(v) }

// Ph returns the `p:ph` descendant when this shape is a placeholder, else nil.
func (e *BaseShapeElement) Ph() *CT_Placeholder {
	nodes := e.XPath("./*[1]/p:nvPr/p:ph")
	if len(nodes) == 0 {
		return nil
	}
	return &CT_Placeholder{nodes[0]}
}

// HasPhElm reports whether this shape is a placeholder.
func (e *BaseShapeElement) HasPhElm() bool { return e.Ph() != nil }

// PhIdx is the placeholder's idx.
//
// python-pptx raises ValueError for a non-placeholder shape; this is a
// programming error at a call site that should have checked HasPhElm first, so
// it panics rather than widening the signature.
func (e *BaseShapeElement) PhIdx() int {
	ph := e.Ph()
	if ph == nil {
		panic(&exc.ValueError{Msg: "not a placeholder shape"})
	}
	return ph.Idx()
}

// PhOrient is the placeholder's orientation, e.g. "vert".
func (e *BaseShapeElement) PhOrient() string {
	ph := e.Ph()
	if ph == nil {
		panic(&exc.ValueError{Msg: "not a placeholder shape"})
	}
	return ph.Orient()
}

// PhSz is the placeholder's size, e.g. "half".
func (e *BaseShapeElement) PhSz() string {
	ph := e.Ph()
	if ph == nil {
		panic(&exc.ValueError{Msg: "not a placeholder shape"})
	}
	return ph.Sz()
}

// TxBody returns the `p:txBody` child, or nil when the shape has no text.
func (e *BaseShapeElement) TxBody() *CT_TextBody {
	if n := e.Find("p:txBody"); n != nil {
		return &CT_TextBody{n}
	}
	return nil
}
