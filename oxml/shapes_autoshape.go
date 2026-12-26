package oxml

import (
	"fmt"

	"github.com/bigweeble/go-pptx/util"
)

// Ported from pptx/oxml/shapes/autoshape.py.

// CT_Shape is a `p:sp` element — an autoshape, textbox, or placeholder.
type CT_Shape struct{ BaseShapeElement }

// AsShape wraps a `p:sp` element.
func AsShape(e *Element) *CT_Shape { return &CT_Shape{BaseShapeElement{e}} }

// NvSpPr returns the required `p:nvSpPr` child.
func (e *CT_Shape) NvSpPr() *CT_ShapeNonVisual {
	return &CT_ShapeNonVisual{e.MustFind("p:nvSpPr")}
}

// TxBody returns the `p:txBody` child, or nil.
func (e *CT_Shape) TxBody() *CT_TextBody {
	if n := e.Find("p:txBody"); n != nil {
		return &CT_TextBody{n}
	}
	return nil
}

// GetOrAddTxBody returns the `p:txBody` child, adding a conformant one if
// absent.
func (e *CT_Shape) GetOrAddTxBody() *CT_TextBody {
	if tx := e.TxBody(); tx != nil {
		return tx
	}
	body := NewPTxBody()
	e.InsertElementBefore(body.Element, "p:extLst")
	return body
}

// PrstGeom returns the `a:prstGeom` grandchild, or nil — a placeholder shape
// typically has none.
func (e *CT_Shape) PrstGeom() *CT_PresetGeometry2D {
	if n := e.SpPr().PrstGeom(); n != nil {
		return &CT_PresetGeometry2D{n}
	}
	return nil
}

// Prst returns the preset geometry name, and whether the shape has one.
func (e *CT_Shape) Prst() (string, bool) {
	g := e.PrstGeom()
	if g == nil {
		return "", false
	}
	return g.Prst()
}

// Ln returns the `a:ln` grandchild, or nil.
func (e *CT_Shape) Ln() *CT_LineProperties { return e.SpPr().Ln() }

// GetOrAddLn returns the `a:ln` grandchild, adding it if absent.
func (e *CT_Shape) GetOrAddLn() *CT_LineProperties { return e.SpPr().GetOrAddLn() }

// HasCustomGeometry reports whether the shape is a freeform, i.e. carries
// `a:custGeom` instead of `a:prstGeom`.
func (e *CT_Shape) HasCustomGeometry() bool { return e.SpPr().CustGeom() != nil }

// IsAutoshape reports whether the shape is an auto shape: it has preset
// geometry and is not marked as a text box.
func (e *CT_Shape) IsAutoshape() bool {
	if e.PrstGeom() == nil {
		return false
	}
	return !e.IsTextbox()
}

// IsTextbox reports whether `p:cNvSpPr` carries txBox="1". A missing attribute
// means false.
func (e *CT_Shape) IsTextbox() bool { return e.NvSpPr().CNvSpPr().TxBox() }

// NewAutoshapeSp returns a new `p:sp` configured as an auto shape.
//
// The style block is copied verbatim from python-pptx's template: PowerPoint
// expects a shape created this way to reference the theme's accent1 color, and
// omitting it produces a shape that renders differently from one python-pptx
// created.
func NewAutoshapeSp(id int, name, prst string, left, top, width, height util.Length) *CT_Shape {
	xml := fmt.Sprintf(`<p:sp %s>
  <p:nvSpPr>
    <p:cNvPr id="%d" name="%s"/>
    <p:cNvSpPr/>
    <p:nvPr/>
  </p:nvSpPr>
  <p:spPr>
    <a:xfrm>
      <a:off x="%d" y="%d"/>
      <a:ext cx="%d" cy="%d"/>
    </a:xfrm>
    <a:prstGeom prst="%s">
      <a:avLst/>
    </a:prstGeom>
  </p:spPr>
  <p:style>
    <a:lnRef idx="1">
      <a:schemeClr val="accent1"/>
    </a:lnRef>
    <a:fillRef idx="3">
      <a:schemeClr val="accent1"/>
    </a:fillRef>
    <a:effectRef idx="2">
      <a:schemeClr val="accent1"/>
    </a:effectRef>
    <a:fontRef idx="minor">
      <a:schemeClr val="lt1"/>
    </a:fontRef>
  </p:style>
  <p:txBody>
    <a:bodyPr rtlCol="0" anchor="ctr"/>
    <a:lstStyle/>
    <a:p>
      <a:pPr algn="ctr"/>
    </a:p>
  </p:txBody>
</p:sp>`, NSDecls("a", "p"), id, escapeAttr(name),
		int64(left), int64(top), int64(width), int64(height), prst)

	return AsShape(mustParseFragment(xml))
}

// NewTextboxSp returns a new `p:sp` configured as a text box.
func NewTextboxSp(id int, name string, left, top, width, height util.Length) *CT_Shape {
	xml := fmt.Sprintf(`<p:sp %s>
  <p:nvSpPr>
    <p:cNvPr id="%d" name="%s"/>
    <p:cNvSpPr txBox="1"/>
    <p:nvPr/>
  </p:nvSpPr>
  <p:spPr>
    <a:xfrm>
      <a:off x="%d" y="%d"/>
      <a:ext cx="%d" cy="%d"/>
    </a:xfrm>
    <a:prstGeom prst="rect">
      <a:avLst/>
    </a:prstGeom>
    <a:noFill/>
  </p:spPr>
  <p:txBody>
    <a:bodyPr wrap="none">
      <a:spAutoFit/>
    </a:bodyPr>
    <a:lstStyle/>
    <a:p/>
  </p:txBody>
</p:sp>`, NSDecls("a", "p"), id, escapeAttr(name),
		int64(left), int64(top), int64(width), int64(height))

	return AsShape(mustParseFragment(xml))
}

// mustParseFragment parses an XML fragment built by the library itself.
//
// A failure means a malformed template literal in this package, which is a
// programming error rather than bad input, so it panics.
func mustParseFragment(xml string) *Element {
	el, err := ParseXML([]byte(xml))
	if err != nil {
		panic(fmt.Sprintf("oxml: internal template failed to parse: %v\n%s", err, xml))
	}
	return el
}

// CT_ShapeNonVisual is a `p:nvSpPr` element.
type CT_ShapeNonVisual struct{ *Element }

// CNvPr returns the required `p:cNvPr` child.
func (e *CT_ShapeNonVisual) CNvPr() *CT_NonVisualDrawingProps {
	return &CT_NonVisualDrawingProps{e.MustFind("p:cNvPr")}
}

// CNvSpPr returns the required `p:cNvSpPr` child.
func (e *CT_ShapeNonVisual) CNvSpPr() *CT_NonVisualDrawingShapeProps {
	return &CT_NonVisualDrawingShapeProps{e.MustFind("p:cNvSpPr")}
}

// NvPr returns the required `p:nvPr` child.
func (e *CT_ShapeNonVisual) NvPr() *CT_ApplicationNonVisualDrawingProps {
	return &CT_ApplicationNonVisualDrawingProps{e.MustFind("p:nvPr")}
}

// CT_NonVisualDrawingShapeProps is a `p:cNvSpPr` element.
type CT_NonVisualDrawingShapeProps struct{ *Element }

// TxBox reports the `txBox` attribute, false when absent.
func (e *CT_NonVisualDrawingShapeProps) TxBox() bool {
	if v, ok := e.Get("txBox"); ok {
		return XsdBoolean.FromXML(v)
	}
	return false
}

// SetTxBox sets the `txBox` attribute.
func (e *CT_NonVisualDrawingShapeProps) SetTxBox(v bool) {
	e.SetAttr("txBox", XsdBoolean.ToXML(v))
}

// CT_PresetGeometry2D is an `a:prstGeom` element.
type CT_PresetGeometry2D struct{ *Element }

// Prst is the `prst` attribute naming the preset shape.
func (e *CT_PresetGeometry2D) Prst() (string, bool) { return e.Get("prst") }

// SetPrst sets the `prst` attribute.
func (e *CT_PresetGeometry2D) SetPrst(v string) { e.SetAttr("prst", v) }

// AvLst returns the `a:avLst` child, or nil.
func (e *CT_PresetGeometry2D) AvLst() *Element { return e.Find("a:avLst") }

// GetOrAddAvLst returns the `a:avLst` child, adding it if absent.
func (e *CT_PresetGeometry2D) GetOrAddAvLst() *Element { return e.GetOrAdd("a:avLst") }

// GdLst returns the `a:gd` adjustment-value children of `a:avLst`.
func (e *CT_PresetGeometry2D) GdLst() []*CT_GeomGuide {
	avLst := e.AvLst()
	if avLst == nil {
		return nil
	}
	nodes := avLst.FindAll("a:gd")
	out := make([]*CT_GeomGuide, 0, len(nodes))
	for _, n := range nodes {
		out = append(out, &CT_GeomGuide{n})
	}
	return out
}

// RewriteGuides replaces the adjustment values with the given name/value pairs.
func (e *CT_PresetGeometry2D) RewriteGuides(guides []GuideValue) {
	avLst := e.GetOrAddAvLst()
	avLst.RemoveAll("a:gd")
	for _, g := range guides {
		gd := avLst.AddChild("a:gd")
		gd.SetAttr("name", g.Name)
		gd.SetAttr("fmla", fmt.Sprintf("val %d", g.Val))
	}
}

// GuideValue is one shape-adjustment value.
type GuideValue struct {
	Name string
	Val  int
}

// CT_GeomGuide is an `a:gd` element — a shape adjustment value.
type CT_GeomGuide struct{ *Element }

// Name is the required `name` attribute.
func (e *CT_GeomGuide) Name() string { return e.MustGet("name") }

// Fmla is the required `fmla` attribute, e.g. "val 50000".
func (e *CT_GeomGuide) Fmla() string { return e.MustGet("fmla") }

// phTypesWithTextFrame are the placeholder types that get a text body when
// created.
//
// Ported from CT_Shape.new_placeholder_sp. Date, footer, slide-number and
// picture placeholders are deliberately absent: PowerPoint populates those
// itself, and giving them an empty text body makes them render as blank boxes.
var phTypesWithTextFrame = map[string]bool{
	"title":    true,
	"ctrTitle": true,
	"subTitle": true,
	"body":     true,
	"obj":      true,
}

// NewPlaceholderSp returns a new `p:sp` configured as a placeholder.
//
// The shape carries no position or size of its own: a slide placeholder
// inherits both from the corresponding layout placeholder, matched by idx.
func NewPlaceholderSp(id int, name, phType string, idx int, orient, sz string) *CT_Shape {
	xml := fmt.Sprintf(`<p:sp %s>
  <p:nvSpPr>
    <p:cNvPr id="%d" name="%s"/>
    <p:cNvSpPr>
      <a:spLocks noGrp="1"/>
    </p:cNvSpPr>
    <p:nvPr/>
  </p:nvSpPr>
  <p:spPr/>
</p:sp>`, NSDecls("a", "p"), id, escapeAttr(name))

	sp := AsShape(mustParseFragment(xml))

	ph := sp.NvSpPr().NvPr().GetOrAddPh()
	// Attributes are assigned in python-pptx's order (type, idx, orient, sz),
	// and each is dropped when it equals its schema default, so a plain body
	// placeholder emits just type and idx.
	if phType != "obj" {
		ph.SetAttr("type", phType)
	}
	ph.SetIdx(idx)
	ph.SetOrient(orient)
	ph.SetSz(sz)

	if phTypesWithTextFrame[phType] {
		sp.Append(NewTxBody().Element)
	}
	return sp
}

// customGeometrySeq is CT_CustomGeometry2D's child sequence.
var customGeometrySeq = []string{
	"a:avLst", "a:gdLst", "a:ahLst", "a:cxnLst", "a:rect", "a:pathLst",
}

// CustGeom returns the `a:custGeom` grandchild, or nil.
func (e *CT_Shape) CustGeom() *CT_CustomGeometry2D {
	if n := e.SpPr().CustGeom(); n != nil {
		return &CT_CustomGeometry2D{n}
	}
	return nil
}

// AddPath appends an `a:path` of the given local size to a freeform shape.
func (e *CT_Shape) AddPath(w, h util.Length) *CT_Path2D {
	custGeom := e.CustGeom()
	if custGeom == nil {
		panic("oxml: AddPath requires a shape with custom geometry")
	}
	pathLst := custGeom.GetOrAddPathLst()
	path := pathLst.AddChild("a:path")
	path.SetAttr("w", ST_PositiveCoordinate.ToXML(w))
	path.SetAttr("h", ST_PositiveCoordinate.ToXML(h))
	return &CT_Path2D{path}
}

// CT_CustomGeometry2D is an `a:custGeom` element.
type CT_CustomGeometry2D struct{ *Element }

// PathLst returns the `a:pathLst` child, or nil.
func (e *CT_CustomGeometry2D) PathLst() *Element { return e.Find("a:pathLst") }

// GetOrAddPathLst returns the `a:pathLst` child, adding it if absent.
func (e *CT_CustomGeometry2D) GetOrAddPathLst() *Element {
	return e.GetOrAdd("a:pathLst", customGeometrySeq[6:]...)
}

// CT_Path2D is an `a:path` element — one closed or open outline.
type CT_Path2D struct{ *Element }

// AddMoveTo appends an `a:moveTo` positioning the pen without drawing.
func (e *CT_Path2D) AddMoveTo(x, y util.Length) {
	moveTo := e.AddChild("a:moveTo")
	addPathPoint(moveTo, x, y)
}

// AddLnTo appends an `a:lnTo` drawing a line to the given point.
func (e *CT_Path2D) AddLnTo(x, y util.Length) {
	lnTo := e.AddChild("a:lnTo")
	addPathPoint(lnTo, x, y)
}

// AddClose appends an `a:close`, joining the last point back to the first.
func (e *CT_Path2D) AddClose() { e.AddChild("a:close") }

// addPathPoint adds the `a:pt` child that carries a path operation's location.
func addPathPoint(parent *Element, x, y util.Length) {
	pt := parent.AddChild("a:pt")
	pt.SetAttr("x", ST_Coordinate.ToXML(x))
	pt.SetAttr("y", ST_Coordinate.ToXML(y))
}

// NewFreeformSp returns a new `p:sp` with custom geometry and an empty path
// list.
func NewFreeformSp(id int, name string, x, y, cx, cy util.Length) *CT_Shape {
	xml := fmt.Sprintf(`<p:sp %s>
  <p:nvSpPr>
    <p:cNvPr id="%d" name="%s"/>
    <p:cNvSpPr/>
    <p:nvPr/>
  </p:nvSpPr>
  <p:spPr>
    <a:xfrm>
      <a:off x="%d" y="%d"/>
      <a:ext cx="%d" cy="%d"/>
    </a:xfrm>
    <a:custGeom>
      <a:avLst/>
      <a:gdLst/>
      <a:ahLst/>
      <a:cxnLst/>
      <a:rect l="l" t="t" r="r" b="b"/>
      <a:pathLst/>
    </a:custGeom>
  </p:spPr>
  <p:style>
    <a:lnRef idx="1">
      <a:schemeClr val="accent1"/>
    </a:lnRef>
    <a:fillRef idx="3">
      <a:schemeClr val="accent1"/>
    </a:fillRef>
    <a:effectRef idx="2">
      <a:schemeClr val="accent1"/>
    </a:effectRef>
    <a:fontRef idx="minor">
      <a:schemeClr val="lt1"/>
    </a:fontRef>
  </p:style>
  <p:txBody>
    <a:bodyPr rtlCol="0" anchor="ctr"/>
    <a:lstStyle/>
    <a:p>
      <a:pPr algn="ctr"/>
    </a:p>
  </p:txBody>
</p:sp>`, NSDecls("a", "p"), id, escapeAttr(name),
		int64(x), int64(y), int64(cx), int64(cy))

	return AsShape(mustParseFragment(xml))
}

// AddFreeformSp appends a freeform shape to a shape tree.
func (e *CT_GroupShape) AddFreeformSp(id int, name string, x, y, cx, cy util.Length) *CT_Shape {
	sp := NewFreeformSp(id, name, x, y, cx, cy)
	e.InsertElementBefore(sp.Element, "p:extLst")
	return sp
}
