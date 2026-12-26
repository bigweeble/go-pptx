package oxml

import (
	"fmt"

	"github.com/bigweeble/go-pptx/util"
)

// Ported from pptx/oxml/shapes/groupshape.py.

// shapeTags are the child tags of a shape tree that represent shapes.
//
// Ported from CT_GroupShape._shape_tags. Anything else in a `p:spTree` —
// `p:nvGrpSpPr`, `p:grpSpPr`, `p:extLst` — is structure, not a shape.
var shapeTags = []string{
	"p:sp", "p:grpSp", "p:graphicFrame", "p:cxnSp", "p:pic", "p:contentPart",
}

func isShapeTag(tag string) bool {
	for _, t := range shapeTags {
		if t == tag {
			return true
		}
	}
	return false
}

// groupShapePropsSeq is CT_GroupShapeProperties' child sequence.
var groupShapePropsSeq = []string{
	"a:xfrm", "a:noFill", "a:solidFill", "a:gradFill", "a:blipFill",
	"a:pattFill", "a:grpFill", "a:effectLst", "a:effectDag", "a:scene3d", "a:extLst",
}

// CT_GroupShape is a `p:spTree` or `p:grpSp` element.
//
// The two share a schema type: a slide's shape tree is a group shape whose
// transform happens not to matter.
type CT_GroupShape struct{ BaseShapeElement }

// AsGroupShape wraps a `p:spTree` or `p:grpSp` element.
func AsGroupShape(e *Element) *CT_GroupShape { return &CT_GroupShape{BaseShapeElement{e}} }

// GrpSpPr returns the required `p:grpSpPr` child.
func (e *CT_GroupShape) GrpSpPr() *CT_GroupShapeProperties {
	return &CT_GroupShapeProperties{e.MustFind("p:grpSpPr")}
}

// A group's transform lives under `p:grpSpPr` rather than `p:spPr`, which a
// group shape does not have at all. That difference is handled once in
// BaseShapeElement.Xfrm, so Xfrm, X, Y, CX, CY and their setters are inherited
// here rather than restated — restating only some of them is what previously
// left SetX, Rot and the other setters reading the wrong element.

// ChOff returns the child-offset element, adding ancestors as needed.
func (e *CT_GroupShape) ChOff() *CT_Point2D { return e.GetOrAddXfrm().GetOrAddChOff() }

// ChExt returns the child-extent element, adding ancestors as needed.
func (e *CT_GroupShape) ChExt() *CT_PositiveSize2D { return e.GetOrAddXfrm().GetOrAddChExt() }

// IterShapeElms returns the child elements that represent shapes, in document
// order.
//
// Unlike python-pptx, this includes shapes inside `mc:AlternateContent` (whose
// namespace nsmap spells "ve"), which PowerPoint wraps around any shape using a
// newer feature, such as a text box holding an equation. See alternateShapes.
func (e *CT_GroupShape) IterShapeElms() []*Element {
	var out []*Element
	for _, c := range e.Children {
		switch {
		case c.Kind != NodeElement:
		case isShapeTag(c.Tag):
			out = append(out, c)
		case c.Tag == "ve:AlternateContent":
			out = append(out, alternateShapes(c)...)
		}
	}
	return out
}

// alternateShapes returns the shapes of the first branch of an
// `mc:AlternateContent` that has any, so each shape is seen once.
//
// Choices come before the fallback, and hold the real content; the fallback for
// an equation is only a picture of it. The exception is `p:contentPart`, used
// for ink: it has none of the properties a shape is read by, so the fallback
// picture stands in for it.
func alternateShapes(alt *Element) []*Element {
	for _, branch := range alt.Children {
		if branch.Tag != "ve:Choice" && branch.Tag != "ve:Fallback" {
			continue
		}
		var out []*Element
		for _, c := range branch.Children {
			if isShapeTag(c.Tag) && c.Tag != "p:contentPart" {
				out = append(out, c)
			}
		}
		if len(out) > 0 {
			return out
		}
	}
	return nil
}

// IterPhElms returns the child shape elements that are placeholders.
func (e *CT_GroupShape) IterPhElms() []*Element {
	var out []*Element
	for _, c := range e.IterShapeElms() {
		if (&BaseShapeElement{c}).HasPhElm() {
			out = append(out, c)
		}
	}
	return out
}

// usedIDs returns every numeric @id value anywhere in the document.
//
// XML ids have document scope, so python-pptx checks all of them rather than
// only shape ids — an id can be assigned to objects that are not shapes.
func (e *CT_GroupShape) usedIDs() []int {
	var out []int
	for _, s := range e.XPathStrings("//@id") {
		if n, ok := allDigits(s); ok {
			out = append(out, n)
		}
	}
	return out
}

// allDigits parses s as a non-negative integer, reporting whether it was one.
//
// python-pptx filters with str.isdigit(), which rejects a leading sign, so a
// plain Atoi would accept ids it skips.
func allDigits(s string) (int, bool) {
	if s == "" {
		return 0, false
	}
	n := 0
	for i := 0; i < len(s); i++ {
		if s[i] < '0' || s[i] > '9' {
			return 0, false
		}
		n = n*10 + int(s[i]-'0')
	}
	return n, true
}

// MaxShapeID is the highest numeric @id in the document, or 0 when there is
// none. In practice at least 1, since a `p:spTree` is always id="1".
func (e *CT_GroupShape) MaxShapeID() int {
	max := 0
	for _, id := range e.usedIDs() {
		if id > max {
			max = id
		}
	}
	return max
}

// NextShapeID returns the lowest unused positive @id, filling gaps.
//
// In practice the minimum is 2, because the shape tree itself holds id="1".
func (e *CT_GroupShape) NextShapeID() int {
	used := map[int]bool{}
	for _, id := range e.usedIDs() {
		used[id] = true
	}
	for n := 1; n <= len(used)+1; n++ {
		if !used[n] {
			return n
		}
	}
	return len(used) + 1
}

// AddAutoshape appends a new auto shape and returns it.
func (e *CT_GroupShape) AddAutoshape(id int, name, prst string, x, y, cx, cy util.Length) *CT_Shape {
	sp := NewAutoshapeSp(id, name, prst, x, y, cx, cy)
	e.InsertElementBefore(sp.Element, "p:extLst")
	return sp
}

// AddTextbox appends a new textbox shape and returns it.
func (e *CT_GroupShape) AddTextbox(id int, name string, x, y, cx, cy util.Length) *CT_Shape {
	sp := NewTextboxSp(id, name, x, y, cx, cy)
	e.InsertElementBefore(sp.Element, "p:extLst")
	return sp
}

// AddGrpSp appends a new empty group shape and returns it.
func (e *CT_GroupShape) AddGrpSp(id int, name string) *CT_GroupShape {
	grpSp := NewGrpSp(id, name)
	e.InsertElementBefore(grpSp.Element, "p:extLst")
	return grpSp
}

// NewGrpSp returns a new loose `p:grpSp` element.
func NewGrpSp(id int, name string) *CT_GroupShape {
	xml := fmt.Sprintf(`<p:grpSp %s>
  <p:nvGrpSpPr>
    <p:cNvPr id="%d" name="%s"/>
    <p:cNvGrpSpPr/>
    <p:nvPr/>
  </p:nvGrpSpPr>
  <p:grpSpPr/>
</p:grpSp>`, NSDecls("a", "p"), id, escapeAttr(name))
	return AsGroupShape(mustParseFragment(xml))
}

// RecalculateExtents adjusts this group's position and size to enclose its
// children, then does the same for its parent group.
//
// A no-op on a `p:spTree`: a slide's shape tree has no meaningful extents, and
// the recursion terminates there. Recursing upward is required because moving a
// shape inside a nested group can change the bounds of every group above it.
func (e *CT_GroupShape) RecalculateExtents() {
	if e.Tag != "p:grpSp" {
		return
	}

	x, y, cx, cy := e.childExtents()

	chOff := e.ChOff()
	chExt := e.ChExt()
	chOff.SetX(x)
	chOff.SetY(y)
	chExt.SetCX(cx)
	chExt.SetCY(cy)

	xfrm := e.GetOrAddXfrm()
	xfrm.SetX(x)
	xfrm.SetY(y)
	xfrm.SetCX(cx)
	xfrm.SetCY(cy)

	parent := e.Parent
	for parent != nil && parent.Prefix() == "ve" {
		parent = parent.Parent // out of any mc:AlternateContent around this group
	}
	if parent != nil {
		AsGroupShape(parent).RecalculateExtents()
	}
}

// childExtents returns the bounding box of the contained shapes.
func (e *CT_GroupShape) childExtents() (x, y, cx, cy util.Length) {
	children := e.IterShapeElms()
	if len(children) == 0 {
		return 0, 0, 0, 0
	}

	var minX, minY, maxX, maxY util.Length
	first := true
	for _, c := range children {
		se := &BaseShapeElement{c}
		sx, sy, scx, scy := se.X(), se.Y(), se.CX(), se.CY()
		if sx == nil || sy == nil || scx == nil || scy == nil {
			// A child with no transform contributes nothing to the bounds;
			// python-pptx would raise on the None arithmetic, but a partially
			// positioned group is not worth failing a save over.
			continue
		}
		if first {
			minX, minY = *sx, *sy
			maxX, maxY = *sx+*scx, *sy+*scy
			first = false
			continue
		}
		if *sx < minX {
			minX = *sx
		}
		if *sy < minY {
			minY = *sy
		}
		if r := *sx + *scx; r > maxX {
			maxX = r
		}
		if b := *sy + *scy; b > maxY {
			maxY = b
		}
	}
	if first {
		return 0, 0, 0, 0
	}
	return minX, minY, maxX - minX, maxY - minY
}

// CT_GroupShapeProperties is a `p:grpSpPr` element.
type CT_GroupShapeProperties struct{ *Element }

// Xfrm returns the `a:xfrm` child, or nil.
func (e *CT_GroupShapeProperties) Xfrm() *CT_Transform2D {
	if n := e.Find("a:xfrm"); n != nil {
		return &CT_Transform2D{n}
	}
	return nil
}

// GetOrAddXfrm returns the `a:xfrm` child, adding it if absent.
func (e *CT_GroupShapeProperties) GetOrAddXfrm() *CT_Transform2D {
	return &CT_Transform2D{e.GetOrAdd("a:xfrm", groupShapePropsSeq[1:]...)}
}

// EffectLst returns the `a:effectLst` child, or nil.
func (e *CT_GroupShapeProperties) EffectLst() *Element { return e.Find("a:effectLst") }

// GetOrAddEffectLst returns the `a:effectLst` child, adding it if absent.
func (e *CT_GroupShapeProperties) GetOrAddEffectLst() *Element {
	return e.GetOrAdd("a:effectLst", groupShapePropsSeq[8:]...)
}

// CT_GroupShapeNonVisual is a `p:nvGrpSpPr` element.
type CT_GroupShapeNonVisual struct{ *Element }

// CNvPr returns the required `p:cNvPr` child.
func (e *CT_GroupShapeNonVisual) CNvPr() *CT_NonVisualDrawingProps {
	return &CT_NonVisualDrawingProps{e.MustFind("p:cNvPr")}
}
