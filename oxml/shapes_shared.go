package oxml

import (
	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/util"
)

// Ported from pptx/oxml/shapes/shared.py.

// CT_Point2D is an `a:off` element — a shape's top-left offset.
type CT_Point2D struct{ *Element }

// X is the required `x` attribute.
func (e *CT_Point2D) X() util.Length { return ST_Coordinate.FromXML(e.MustGet("x")) }

// SetX sets the `x` attribute.
func (e *CT_Point2D) SetX(v util.Length) { e.SetAttr("x", ST_Coordinate.ToXML(v)) }

// Y is the required `y` attribute.
func (e *CT_Point2D) Y() util.Length { return ST_Coordinate.FromXML(e.MustGet("y")) }

// SetY sets the `y` attribute.
func (e *CT_Point2D) SetY(v util.Length) { e.SetAttr("y", ST_Coordinate.ToXML(v)) }

// CT_PositiveSize2D is an `a:ext` element — a shape's width and height.
type CT_PositiveSize2D struct{ *Element }

// CX is the required `cx` (width) attribute.
func (e *CT_PositiveSize2D) CX() util.Length {
	return ST_PositiveCoordinate.FromXML(e.MustGet("cx"))
}

// SetCX sets the `cx` attribute.
func (e *CT_PositiveSize2D) SetCX(v util.Length) {
	e.SetAttr("cx", ST_PositiveCoordinate.ToXML(v))
}

// CY is the required `cy` (height) attribute.
func (e *CT_PositiveSize2D) CY() util.Length {
	return ST_PositiveCoordinate.FromXML(e.MustGet("cy"))
}

// SetCY sets the `cy` attribute.
func (e *CT_PositiveSize2D) SetCY(v util.Length) {
	e.SetAttr("cy", ST_PositiveCoordinate.ToXML(v))
}

// transform2DSeq is CT_Transform2D's child sequence.
var transform2DSeq = []string{"a:off", "a:ext", "a:chOff", "a:chExt"}

// CT_Transform2D is an `a:xfrm` element.
//
// This is a composite that also covers CT_GroupTransform2D, which uses the same
// tag inside a group shape (including a slide's `p:spTree`) and adds the
// child-offset pair.
type CT_Transform2D struct{ *Element }

// Off returns the `a:off` child, or nil.
func (e *CT_Transform2D) Off() *CT_Point2D {
	if n := e.Find("a:off"); n != nil {
		return &CT_Point2D{n}
	}
	return nil
}

// GetOrAddOff returns the `a:off` child, adding it (at 0,0) if absent.
func (e *CT_Transform2D) GetOrAddOff() *CT_Point2D {
	if off := e.Off(); off != nil {
		return off
	}
	off := &CT_Point2D{e.AddChild("a:off", transform2DSeq[1:]...)}
	// python-pptx's _new_off seeds both attributes, so a freshly added a:off is
	// schema-valid even before the caller assigns to it.
	off.SetX(0)
	off.SetY(0)
	return off
}

// Ext returns the `a:ext` child, or nil.
func (e *CT_Transform2D) Ext() *CT_PositiveSize2D {
	if n := e.Find("a:ext"); n != nil {
		return &CT_PositiveSize2D{n}
	}
	return nil
}

// GetOrAddExt returns the `a:ext` child, adding it (at 0x0) if absent.
func (e *CT_Transform2D) GetOrAddExt() *CT_PositiveSize2D {
	if ext := e.Ext(); ext != nil {
		return ext
	}
	ext := &CT_PositiveSize2D{e.AddChild("a:ext", transform2DSeq[2:]...)}
	ext.SetCX(0)
	ext.SetCY(0)
	return ext
}

// ChOff returns the `a:chOff` child, or nil.
func (e *CT_Transform2D) ChOff() *CT_Point2D {
	if n := e.Find("a:chOff"); n != nil {
		return &CT_Point2D{n}
	}
	return nil
}

// GetOrAddChOff returns the `a:chOff` child, adding it if absent.
func (e *CT_Transform2D) GetOrAddChOff() *CT_Point2D {
	return &CT_Point2D{e.GetOrAdd("a:chOff", transform2DSeq[3:]...)}
}

// ChExt returns the `a:chExt` child, or nil.
func (e *CT_Transform2D) ChExt() *CT_PositiveSize2D {
	if n := e.Find("a:chExt"); n != nil {
		return &CT_PositiveSize2D{n}
	}
	return nil
}

// GetOrAddChExt returns the `a:chExt` child, adding it if absent.
func (e *CT_Transform2D) GetOrAddChExt() *CT_PositiveSize2D {
	return &CT_PositiveSize2D{e.GetOrAdd("a:chExt", transform2DSeq[4:]...)}
}

// Rot is the `rot` attribute in degrees, defaulting to 0.
func (e *CT_Transform2D) Rot() float64 {
	if v, ok := e.Get("rot"); ok {
		return ST_Angle.FromXML(v)
	}
	return 0.0
}

// SetRot sets the `rot` attribute, removing it when set to the 0 default.
func (e *CT_Transform2D) SetRot(v float64) {
	if v == 0.0 {
		e.DelAttr("rot")
		return
	}
	e.SetAttr("rot", ST_Angle.ToXML(v))
}

// FlipH is the `flipH` attribute, defaulting to false.
func (e *CT_Transform2D) FlipH() bool {
	if v, ok := e.Get("flipH"); ok {
		return XsdBoolean.FromXML(v)
	}
	return false
}

// SetFlipH sets the `flipH` attribute, removing it when set to the false default.
func (e *CT_Transform2D) SetFlipH(v bool) {
	if !v {
		e.DelAttr("flipH")
		return
	}
	e.SetAttr("flipH", XsdBoolean.ToXML(v))
}

// FlipV is the `flipV` attribute, defaulting to false.
func (e *CT_Transform2D) FlipV() bool {
	if v, ok := e.Get("flipV"); ok {
		return XsdBoolean.FromXML(v)
	}
	return false
}

// SetFlipV sets the `flipV` attribute, removing it when set to the false default.
func (e *CT_Transform2D) SetFlipV(v bool) {
	if !v {
		e.DelAttr("flipV")
		return
	}
	e.SetAttr("flipV", XsdBoolean.ToXML(v))
}

// X returns the offset's x, or nil when there is no `a:off`.
func (e *CT_Transform2D) X() *util.Length {
	if off := e.Off(); off != nil {
		v := off.X()
		return &v
	}
	return nil
}

// SetX sets the offset's x, adding `a:off` if needed.
func (e *CT_Transform2D) SetX(v util.Length) { e.GetOrAddOff().SetX(v) }

// Y returns the offset's y, or nil when there is no `a:off`.
func (e *CT_Transform2D) Y() *util.Length {
	if off := e.Off(); off != nil {
		v := off.Y()
		return &v
	}
	return nil
}

// SetY sets the offset's y, adding `a:off` if needed.
func (e *CT_Transform2D) SetY(v util.Length) { e.GetOrAddOff().SetY(v) }

// CX returns the extent's width, or nil when there is no `a:ext`.
func (e *CT_Transform2D) CX() *util.Length {
	if ext := e.Ext(); ext != nil {
		v := ext.CX()
		return &v
	}
	return nil
}

// SetCX sets the extent's width, adding `a:ext` if needed.
func (e *CT_Transform2D) SetCX(v util.Length) { e.GetOrAddExt().SetCX(v) }

// CY returns the extent's height, or nil when there is no `a:ext`.
func (e *CT_Transform2D) CY() *util.Length {
	if ext := e.Ext(); ext != nil {
		v := ext.CY()
		return &v
	}
	return nil
}

// SetCY sets the extent's height, adding `a:ext` if needed.
func (e *CT_Transform2D) SetCY(v util.Length) { e.GetOrAddExt().SetCY(v) }

// shapePropertiesSeq is CT_ShapeProperties' child sequence.
var shapePropertiesSeq = []string{
	"a:xfrm",
	"a:custGeom",
	"a:prstGeom",
	"a:noFill",
	"a:solidFill",
	"a:gradFill",
	"a:blipFill",
	"a:pattFill",
	"a:grpFill",
	"a:ln",
	"a:effectLst",
	"a:effectDag",
	"a:scene3d",
	"a:sp3d",
	"a:extLst",
}

// fillPropertyTags are the members of the EG_FillProperties element group; at
// most one may appear.
var fillPropertyTags = []string{
	"a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill",
}

// CT_ShapeProperties is a `p:spPr` element, shared by `p:sp`, `p:cxnSp` and
// `p:pic` among others.
type CT_ShapeProperties struct{ *Element }

// Xfrm returns the `a:xfrm` child, or nil.
func (e *CT_ShapeProperties) Xfrm() *CT_Transform2D {
	if n := e.Find("a:xfrm"); n != nil {
		return &CT_Transform2D{n}
	}
	return nil
}

// GetOrAddXfrm returns the `a:xfrm` child, adding it if absent.
func (e *CT_ShapeProperties) GetOrAddXfrm() *CT_Transform2D {
	return &CT_Transform2D{e.GetOrAdd("a:xfrm", shapePropertiesSeq[1:]...)}
}

// PrstGeom returns the `a:prstGeom` child, or nil.
func (e *CT_ShapeProperties) PrstGeom() *Element { return e.Find("a:prstGeom") }

// GetOrAddPrstGeom returns the `a:prstGeom` child, adding it if absent.
func (e *CT_ShapeProperties) GetOrAddPrstGeom() *Element {
	return e.GetOrAdd("a:prstGeom", shapePropertiesSeq[3:]...)
}

// CustGeom returns the `a:custGeom` child, or nil.
func (e *CT_ShapeProperties) CustGeom() *Element { return e.Find("a:custGeom") }

// RemoveCustGeom removes any `a:custGeom` child.
func (e *CT_ShapeProperties) RemoveCustGeom() { e.RemoveAll("a:custGeom") }

// Ln returns the `a:ln` child, or nil.
func (e *CT_ShapeProperties) Ln() *CT_LineProperties {
	if n := e.Find("a:ln"); n != nil {
		return &CT_LineProperties{n}
	}
	return nil
}

// GetOrAddLn returns the `a:ln` child, adding it if absent.
func (e *CT_ShapeProperties) GetOrAddLn() *CT_LineProperties {
	return &CT_LineProperties{e.GetOrAdd("a:ln", shapePropertiesSeq[10:]...)}
}

// EffectLst returns the `a:effectLst` child, or nil.
func (e *CT_ShapeProperties) EffectLst() *Element { return e.Find("a:effectLst") }

// GetOrAddEffectLst returns the `a:effectLst` child, adding it if absent.
func (e *CT_ShapeProperties) GetOrAddEffectLst() *Element {
	return e.GetOrAdd("a:effectLst", shapePropertiesSeq[11:]...)
}

// EgFillProperties returns whichever member of the fill-properties group is
// present, or nil.
func (e *CT_ShapeProperties) EgFillProperties() *Element {
	return e.FirstChildFoundIn(fillPropertyTags...)
}

// RemoveEgFillProperties removes whichever fill-group member is present.
func (e *CT_ShapeProperties) RemoveEgFillProperties() { e.RemoveAll(fillPropertyTags...) }

// GetOrChangeToFill replaces any current fill-group member with one having the
// given tag, and returns it.
//
// This is the get_or_change_to_x() path generated for each Choice in a
// ZeroOrOneChoice: the group holds at most one member, so switching fill type
// means removing the incumbent.
func (e *CT_ShapeProperties) GetOrChangeToFill(tag string) *Element {
	if existing := existingFill(e.Element, tag, fillPropertyTags); existing != nil {
		return existing
	}
	e.RemoveEgFillProperties()
	return e.InsertElementBefore(NewElement(tag), shapePropertiesSeq[9:]...)
}

// X returns the shape's left offset, or nil when no `a:xfrm/a:off` is present.
func (e *CT_ShapeProperties) X() *util.Length { return firstLength(e, "./a:xfrm/a:off/@x") }

// Y returns the shape's top offset, or nil when absent.
func (e *CT_ShapeProperties) Y() *util.Length { return firstLength(e, "./a:xfrm/a:off/@y") }

// CX returns the shape's width, or nil when absent.
func (e *CT_ShapeProperties) CX() *util.Length { return firstLength(e, "./a:xfrm/a:ext/@cx") }

// CY returns the shape's height, or nil when absent.
func (e *CT_ShapeProperties) CY() *util.Length { return firstLength(e, "./a:xfrm/a:ext/@cy") }

// existingFill returns e's child with the given fill tag, or nil when absent.
//
// The schema allows one fill, but a malformed file can hold several. The others
// in the group are removed, or they could still be read as the fill in force.
func existingFill(e *Element, tag string, group []string) *Element {
	existing := e.Find(tag)
	if existing == nil {
		return nil
	}
	for _, other := range group {
		if other != tag {
			e.RemoveAll(other)
		}
	}
	return existing
}

// firstLength evaluates an attribute-selecting XPath and returns the first
// result as a Length, or nil when nothing matched.
func firstLength(e interface{ XPathStrings(string) []string }, expr string) *util.Length {
	vals := e.XPathStrings(expr)
	if len(vals) == 0 {
		return nil
	}
	l := util.Length(int64(mustAtoi(vals[0])))
	return &l
}

// lineFillTags are the members of EG_LineFillProperties.
var lineFillTags = []string{"a:noFill", "a:solidFill", "a:gradFill", "a:pattFill"}

// linePropertiesSeq is CT_LineProperties' child sequence.
var linePropertiesSeq = []string{
	"a:noFill", "a:solidFill", "a:gradFill", "a:pattFill",
	"a:prstDash", "a:custDash", "a:round", "a:bevel", "a:miter",
	"a:headEnd", "a:tailEnd", "a:extLst",
}

// CT_LineProperties is an `a:ln` element.
type CT_LineProperties struct{ *Element }

// W is the `w` (width) attribute, defaulting to 0 EMU.
func (e *CT_LineProperties) W() util.Length {
	if v, ok := e.Get("w"); ok {
		return ST_LineWidth.FromXML(v)
	}
	return util.Length(0)
}

// SetW sets the `w` attribute, removing it when set to the 0 default.
func (e *CT_LineProperties) SetW(v util.Length) {
	if v == 0 {
		e.DelAttr("w")
		return
	}
	e.SetAttr("w", ST_LineWidth.ToXML(v))
}

// EgLineFillProperties returns whichever fill-group member is present, or nil.
func (e *CT_LineProperties) EgLineFillProperties() *Element {
	return e.FirstChildFoundIn(lineFillTags...)
}

// EgFillProperties is an alias for EgLineFillProperties.
//
// python-pptx defines it "to fulfill the interface used by dml.fill", so that
// FillFormat can operate on an a:ln the same way it operates on a p:spPr.
func (e *CT_LineProperties) EgFillProperties() *Element { return e.EgLineFillProperties() }

// RemoveEgFillProperties removes whichever fill-group member is present.
func (e *CT_LineProperties) RemoveEgFillProperties() { e.RemoveAll(lineFillTags...) }

// GetOrChangeToFill replaces any current fill-group member with one having the
// given tag.
func (e *CT_LineProperties) GetOrChangeToFill(tag string) *Element {
	if existing := existingFill(e.Element, tag, lineFillTags); existing != nil {
		return existing
	}
	e.RemoveEgFillProperties()
	return e.InsertElementBefore(NewElement(tag), linePropertiesSeq[4:]...)
}

// PrstDash returns the `a:prstDash` child, or nil.
func (e *CT_LineProperties) PrstDash() *Element { return e.Find("a:prstDash") }

// GetOrAddPrstDash returns the `a:prstDash` child, adding it if absent.
func (e *CT_LineProperties) GetOrAddPrstDash() *Element {
	return e.GetOrAdd("a:prstDash", linePropertiesSeq[5:]...)
}

// PrstDashVal returns the `val` of the `a:prstDash` child, or "" when there is
// no such child.
func (e *CT_LineProperties) PrstDashVal() (string, bool) {
	prstDash := e.PrstDash()
	if prstDash == nil {
		return "", false
	}
	return prstDash.Get("val")
}

// SetPrstDashVal sets the `a:prstDash` child's `val`, removing any `a:custDash`.
func (e *CT_LineProperties) SetPrstDashVal(val string) {
	e.RemoveAll("a:custDash")
	e.GetOrAddPrstDash().SetAttr("val", val)
}

// nonVisualDrawingPropsSeq is CT_NonVisualDrawingProps' child sequence.
var nonVisualDrawingPropsSeq = []string{"a:hlinkClick", "a:hlinkHover", "a:extLst"}

// CT_NonVisualDrawingProps is a `p:cNvPr` element.
type CT_NonVisualDrawingProps struct{ *Element }

// ID is the required `id` attribute.
func (e *CT_NonVisualDrawingProps) ID() int {
	return ST_DrawingElementId.FromXML(e.MustGet("id"))
}

// SetID sets the `id` attribute.
func (e *CT_NonVisualDrawingProps) SetID(v int) {
	e.SetAttr("id", ST_DrawingElementId.ToXML(v))
}

// Name is the required `name` attribute.
func (e *CT_NonVisualDrawingProps) Name() string { return e.MustGet("name") }

// SetName sets the `name` attribute.
func (e *CT_NonVisualDrawingProps) SetName(v string) { e.SetAttr("name", v) }

// HlinkClick returns the `a:hlinkClick` child, or nil.
func (e *CT_NonVisualDrawingProps) HlinkClick() *Element { return e.Find("a:hlinkClick") }

// GetOrAddHlinkClick returns the `a:hlinkClick` child, adding it if absent.
func (e *CT_NonVisualDrawingProps) GetOrAddHlinkClick() *Element {
	return e.GetOrAdd("a:hlinkClick", nonVisualDrawingPropsSeq[1:]...)
}

// HlinkHover returns the `a:hlinkHover` child, or nil.
func (e *CT_NonVisualDrawingProps) HlinkHover() *Element { return e.Find("a:hlinkHover") }

// GetOrAddHlinkHover returns the `a:hlinkHover` child, adding it if absent.
func (e *CT_NonVisualDrawingProps) GetOrAddHlinkHover() *Element {
	return e.GetOrAdd("a:hlinkHover", nonVisualDrawingPropsSeq[2:]...)
}

// placeholderSuccessors are the elements that may follow `p:ph` inside `p:nvPr`.
var placeholderSuccessors = []string{
	"a:audioCd", "a:wavAudioFile", "a:audioFile", "a:videoFile",
	"a:quickTimeFile", "p:custDataLst", "p:extLst",
}

// CT_ApplicationNonVisualDrawingProps is a `p:nvPr` element.
type CT_ApplicationNonVisualDrawingProps struct{ *Element }

// Ph returns the `p:ph` child, or nil.
func (e *CT_ApplicationNonVisualDrawingProps) Ph() *CT_Placeholder {
	if n := e.Find("p:ph"); n != nil {
		return &CT_Placeholder{n}
	}
	return nil
}

// GetOrAddPh returns the `p:ph` child, adding it if absent.
func (e *CT_ApplicationNonVisualDrawingProps) GetOrAddPh() *CT_Placeholder {
	return &CT_Placeholder{e.GetOrAdd("p:ph", placeholderSuccessors...)}
}

// CT_Placeholder is a `p:ph` element.
type CT_Placeholder struct{ *Element }

// Type is the `type` attribute, defaulting to OBJECT.
func (e *CT_Placeholder) Type() enum.PP_PLACEHOLDER {
	v, ok := e.Get("type")
	if !ok {
		return enum.PP_PLACEHOLDER_TYPE_OBJECT
	}
	t, err := enum.PP_PLACEHOLDER_TYPE_FromXML(v)
	if err != nil {
		return enum.PP_PLACEHOLDER_TYPE_OBJECT
	}
	return t
}

// SetType sets the `type` attribute, removing it when set to the OBJECT default.
func (e *CT_Placeholder) SetType(v enum.PP_PLACEHOLDER) error {
	if v == enum.PP_PLACEHOLDER_TYPE_OBJECT {
		e.DelAttr("type")
		return nil
	}
	s, err := v.ToXML()
	if err != nil {
		return err
	}
	e.SetAttr("type", s)
	return nil
}

// Orient is the `orient` attribute, defaulting to "horz".
func (e *CT_Placeholder) Orient() string { return e.GetDefault("orient", "horz") }

// SetOrient sets the `orient` attribute, removing it when set to the default.
func (e *CT_Placeholder) SetOrient(v string) {
	if v == "horz" {
		e.DelAttr("orient")
		return
	}
	e.SetAttr("orient", v)
}

// Sz is the `sz` attribute, defaulting to "full".
func (e *CT_Placeholder) Sz() string { return e.GetDefault("sz", "full") }

// SetSz sets the `sz` attribute, removing it when set to the default.
func (e *CT_Placeholder) SetSz(v string) {
	if v == "full" {
		e.DelAttr("sz")
		return
	}
	e.SetAttr("sz", v)
}

// Idx is the `idx` attribute, defaulting to 0.
func (e *CT_Placeholder) Idx() int {
	if v, ok := e.Get("idx"); ok {
		return XsdUnsignedInt.FromXML(v)
	}
	return 0
}

// SetIdx sets the `idx` attribute, removing it when set to the 0 default.
func (e *CT_Placeholder) SetIdx(v int) {
	if v == 0 {
		e.DelAttr("idx")
		return
	}
	e.SetAttr("idx", XsdUnsignedInt.ToXML(v))
}
