package oxml

import (
	"fmt"

	"github.com/bigweeble/go-pptx/util"
)

// Ported from pptx/oxml/shapes/connector.py.

// CT_Connector is a `p:cxnSp` element — a line or connector shape.
type CT_Connector struct{ BaseShapeElement }

// AsConnector wraps a `p:cxnSp` element.
func AsConnector(e *Element) *CT_Connector { return &CT_Connector{BaseShapeElement{e}} }

// NvCxnSpPr returns the required `p:nvCxnSpPr` child.
func (e *CT_Connector) NvCxnSpPr() *Element { return e.MustFind("p:nvCxnSpPr") }

// Prst returns the connector's preset geometry name.
func (e *CT_Connector) Prst() (string, bool) {
	geom := e.SpPr().PrstGeom()
	if geom == nil {
		return "", false
	}
	return geom.Get("prst")
}

// NewCxnSp returns a new `p:cxnSp` element.
//
// A connector is stored as a bounding box plus flip flags rather than as two
// endpoints: dragging the end above or left of the start flips the box instead
// of giving it a negative extent, which the schema forbids.
func NewCxnSp(id int, name, prst string, x, y, cx, cy util.Length, flipH, flipV bool) *CT_Connector {
	flip := ""
	if flipH {
		flip += ` flipH="1"`
	}
	if flipV {
		flip += ` flipV="1"`
	}

	xml := fmt.Sprintf(`<p:cxnSp %s>
  <p:nvCxnSpPr>
    <p:cNvPr id="%d" name="%s"/>
    <p:cNvCxnSpPr/>
    <p:nvPr/>
  </p:nvCxnSpPr>
  <p:spPr>
    <a:xfrm%s>
      <a:off x="%d" y="%d"/>
      <a:ext cx="%d" cy="%d"/>
    </a:xfrm>
    <a:prstGeom prst="%s">
      <a:avLst/>
    </a:prstGeom>
  </p:spPr>
  <p:style>
    <a:lnRef idx="2">
      <a:schemeClr val="accent1"/>
    </a:lnRef>
    <a:fillRef idx="0">
      <a:schemeClr val="accent1"/>
    </a:fillRef>
    <a:effectRef idx="1">
      <a:schemeClr val="accent1"/>
    </a:effectRef>
    <a:fontRef idx="minor">
      <a:schemeClr val="tx1"/>
    </a:fontRef>
  </p:style>
</p:cxnSp>`, NSDecls("a", "p"), id, escapeAttr(name), flip,
		int64(x), int64(y), int64(cx), int64(cy), prst)

	return AsConnector(mustParseFragment(xml))
}

// AddCxnSp appends a new connector to a shape tree.
func (e *CT_GroupShape) AddCxnSp(id int, name, prst string, x, y, cx, cy util.Length, flipH, flipV bool) *CT_Connector {
	cxnSp := NewCxnSp(id, name, prst, x, y, cx, cy, flipH, flipV)
	e.InsertElementBefore(cxnSp.Element, "p:extLst")
	return cxnSp
}

// CT_Hyperlink is an `a:hlinkClick` or `a:hlinkHover` element.
type CT_Hyperlink struct{ *Element }

// AsHyperlink wraps a hyperlink element.
func AsHyperlink(e *Element) *CT_Hyperlink { return &CT_Hyperlink{e} }

// RID is the `r:id` relationship id, "" when absent.
func (e *CT_Hyperlink) RID() string { return e.GetDefault("r:id", "") }

// SetRID sets the `r:id` relationship id.
func (e *CT_Hyperlink) SetRID(v string) { e.SetAttr("r:id", v) }

// Action is the `action` attribute, "" when absent.
func (e *CT_Hyperlink) Action() string { return e.GetDefault("action", "") }

// SetAction sets the `action` attribute.
func (e *CT_Hyperlink) SetAction(v string) { e.SetAttr("action", v) }
