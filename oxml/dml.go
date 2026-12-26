package oxml

import (
	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/util"
)

// Ported from pptx/oxml/dml/color.py, fill.py and line.py.

// colorChoiceTags are the members of the EG_ColorChoice element group; at most
// one may appear.
var colorChoiceTags = []string{
	"a:scrgbClr", "a:srgbClr", "a:hslClr", "a:sysClr", "a:schemeClr", "a:prstClr",
}

// colorContainer provides the color-choice accessors shared by every element
// that holds one, e.g. `a:solidFill`, `a:fgClr`, `a:gs`.
type colorContainer struct{ *Element }

// EgColorChoice returns whichever color-group member is present, or nil.
func (e *colorContainer) EgColorChoice() *Element {
	return e.FirstChildFoundIn(colorChoiceTags...)
}

// RemoveEgColorChoice removes whichever color-group member is present.
func (e *colorContainer) RemoveEgColorChoice() { e.RemoveAll(colorChoiceTags...) }

// GetOrChangeToSrgbClr replaces any color-group member with an `a:srgbClr`.
func (e *colorContainer) GetOrChangeToSrgbClr() *CT_SRgbColor {
	return &CT_SRgbColor{baseColorElement{e.getOrChangeToColor("a:srgbClr")}}
}

// GetOrChangeToSchemeClr replaces any color-group member with an `a:schemeClr`.
func (e *colorContainer) GetOrChangeToSchemeClr() *CT_SchemeColor {
	return &CT_SchemeColor{baseColorElement{e.getOrChangeToColor("a:schemeClr")}}
}

func (e *colorContainer) getOrChangeToColor(tag string) *Element {
	if existing := e.Find(tag); existing != nil {
		return existing
	}
	e.RemoveEgColorChoice()
	// The color choice is the only child of these elements, so a new member is
	// simply appended.
	return e.AddChild(tag)
}

// baseColorElement provides the luminance-modifier accessors shared by every
// concrete color element.
type baseColorElement struct{ *Element }

// LumMod returns the `a:lumMod` child, or nil.
func (e *baseColorElement) LumMod() *CT_Percentage {
	if n := e.Find("a:lumMod"); n != nil {
		return &CT_Percentage{n}
	}
	return nil
}

// LumOff returns the `a:lumOff` child, or nil.
func (e *baseColorElement) LumOff() *CT_Percentage {
	if n := e.Find("a:lumOff"); n != nil {
		return &CT_Percentage{n}
	}
	return nil
}

// AddLumMod adds an `a:lumMod` child carrying value.
func (e *baseColorElement) AddLumMod(value float64) *CT_Percentage {
	el := e.AddChild("a:lumMod")
	el.SetAttr("val", ST_Percentage.ToXML(value))
	return &CT_Percentage{el}
}

// AddLumOff adds an `a:lumOff` child carrying value.
func (e *baseColorElement) AddLumOff(value float64) *CT_Percentage {
	el := e.AddChild("a:lumOff")
	el.SetAttr("val", ST_Percentage.ToXML(value))
	return &CT_Percentage{el}
}

// ClearLum removes any luminance modifiers, which is how a brightness setting
// is reset.
func (e *baseColorElement) ClearLum() { e.RemoveAll("a:lumMod", "a:lumOff") }

// CT_Percentage is an `a:lumMod` or `a:lumOff` element.
type CT_Percentage struct{ *Element }

// Val is the required `val` attribute, as a fraction.
func (e *CT_Percentage) Val() float64 { return ST_Percentage.FromXML(e.MustGet("val")) }

// SetVal sets the `val` attribute.
func (e *CT_Percentage) SetVal(v float64) { e.SetAttr("val", ST_Percentage.ToXML(v)) }

// CT_SRgbColor is an `a:srgbClr` element — an explicit RGB color.
type CT_SRgbColor struct{ baseColorElement }

// Val is the required six-digit hex `val` attribute.
func (e *CT_SRgbColor) Val() string { return e.MustGet("val") }

// SetVal sets the `val` attribute, uppercasing it as python-pptx does.
func (e *CT_SRgbColor) SetVal(v string) { e.SetAttr("val", ST_HexColorRGB.ToXML(v)) }

// CT_SchemeColor is an `a:schemeClr` element — a theme color reference.
type CT_SchemeColor struct{ baseColorElement }

// Val is the required `val` attribute as a theme-color member.
func (e *CT_SchemeColor) Val() (enum.MSO_THEME_COLOR, error) {
	return enum.MSO_THEME_COLOR_INDEX_FromXML(e.MustGet("val"))
}

// SetVal sets the `val` attribute.
func (e *CT_SchemeColor) SetVal(v enum.MSO_THEME_COLOR) error {
	s, err := v.ToXML()
	if err != nil {
		return err
	}
	e.SetAttr("val", s)
	return nil
}

// CT_SolidColorFillProperties is an `a:solidFill` element.
type CT_SolidColorFillProperties struct{ colorContainer }

// AsSolidFill wraps an `a:solidFill` element.
func AsSolidFill(e *Element) *CT_SolidColorFillProperties {
	return &CT_SolidColorFillProperties{colorContainer{e}}
}

// CT_Color is an `a:fgClr` or `a:bgClr` element.
type CT_Color struct{ colorContainer }

// AsColor wraps a color-holding element.
func AsColor(e *Element) *CT_Color { return &CT_Color{colorContainer{e}} }

// patternFillSeq is CT_PatternFillProperties' child sequence.
var patternFillSeq = []string{"a:fgClr", "a:bgClr"}

// CT_PatternFillProperties is an `a:pattFill` element.
type CT_PatternFillProperties struct{ *Element }

// AsPatternFill wraps an `a:pattFill` element.
func AsPatternFill(e *Element) *CT_PatternFillProperties {
	return &CT_PatternFillProperties{e}
}

// Prst is the pattern type, or nil when not set.
func (e *CT_PatternFillProperties) Prst() *enum.MSO_PATTERN_TYPE {
	v, ok := e.Get("prst")
	if !ok {
		return nil
	}
	p, err := enum.MSO_PATTERN_TYPE_FromXML(v)
	if err != nil {
		return nil
	}
	return &p
}

// SetPrst sets the pattern type.
func (e *CT_PatternFillProperties) SetPrst(v enum.MSO_PATTERN_TYPE) error {
	s, err := v.ToXML()
	if err != nil {
		return err
	}
	e.SetAttr("prst", s)
	return nil
}

// FgClr returns the `a:fgClr` child, or nil.
func (e *CT_PatternFillProperties) FgClr() *CT_Color {
	if n := e.Find("a:fgClr"); n != nil {
		return AsColor(n)
	}
	return nil
}

// GetOrAddFgClr returns the `a:fgClr` child, adding it if absent.
func (e *CT_PatternFillProperties) GetOrAddFgClr() *CT_Color {
	return AsColor(e.GetOrAdd("a:fgClr", patternFillSeq[1:]...))
}

// BgClr returns the `a:bgClr` child, or nil.
func (e *CT_PatternFillProperties) BgClr() *CT_Color {
	if n := e.Find("a:bgClr"); n != nil {
		return AsColor(n)
	}
	return nil
}

// GetOrAddBgClr returns the `a:bgClr` child, adding it if absent.
func (e *CT_PatternFillProperties) GetOrAddBgClr() *CT_Color {
	return AsColor(e.GetOrAdd("a:bgClr"))
}

// gradFillSeq is CT_GradientFillProperties' child sequence.
var gradFillSeq = []string{"a:gsLst", "a:lin", "a:path", "a:tileRect"}

// CT_GradientFillProperties is an `a:gradFill` element.
type CT_GradientFillProperties struct{ *Element }

// AsGradientFill wraps an `a:gradFill` element.
func AsGradientFill(e *Element) *CT_GradientFillProperties {
	return &CT_GradientFillProperties{e}
}

// GsLst returns the `a:gsLst` child, or nil.
func (e *CT_GradientFillProperties) GsLst() *CT_GradientStopList {
	if n := e.Find("a:gsLst"); n != nil {
		return &CT_GradientStopList{n}
	}
	return nil
}

// GetOrAddGsLst returns the `a:gsLst` child, adding the two-stop default when
// absent — a gradient with fewer than two stops is not renderable.
func (e *CT_GradientFillProperties) GetOrAddGsLst() *CT_GradientStopList {
	if lst := e.GsLst(); lst != nil {
		return lst
	}
	lst := NewGsLst()
	e.InsertElementBefore(lst.Element, gradFillSeq[1:]...)
	return lst
}

// Lin returns the `a:lin` child, or nil.
func (e *CT_GradientFillProperties) Lin() *CT_LinearShadeProperties {
	if n := e.Find("a:lin"); n != nil {
		return &CT_LinearShadeProperties{n}
	}
	return nil
}

// GetOrAddLin returns the `a:lin` child, adding it if absent.
func (e *CT_GradientFillProperties) GetOrAddLin() *CT_LinearShadeProperties {
	return &CT_LinearShadeProperties{e.GetOrAdd("a:lin", gradFillSeq[2:]...)}
}

// RemovePath removes any `a:path` child, which a linear gradient must not have.
func (e *CT_GradientFillProperties) RemovePath() { e.RemoveAll("a:path") }

// NewGradFill returns the default gradient subtree python-pptx creates.
//
// Copied verbatim including the tint/shade/satMod modifiers: this is the
// gradient PowerPoint itself produces for a shape, and a bare two-stop version
// renders noticeably differently.
func NewGradFill() *CT_GradientFillProperties {
	xml := `<a:gradFill ` + NSDecls("a") + ` rotWithShape="1">
  <a:gsLst>
    <a:gs pos="0">
      <a:schemeClr val="accent1">
        <a:tint val="100000"/>
        <a:shade val="100000"/>
        <a:satMod val="130000"/>
      </a:schemeClr>
    </a:gs>
    <a:gs pos="100000">
      <a:schemeClr val="accent1">
        <a:tint val="50000"/>
        <a:shade val="100000"/>
        <a:satMod val="350000"/>
      </a:schemeClr>
    </a:gs>
  </a:gsLst>
  <a:lin scaled="0"/>
</a:gradFill>`
	return AsGradientFill(mustParseFragment(xml))
}

// NewGsLst returns the minimum conformant gradient-stop list: two stops.
func NewGsLst() *CT_GradientStopList {
	xml := `<a:gsLst ` + NSDecls("a") + `>
  <a:gs pos="0">
    <a:schemeClr val="accent1"/>
  </a:gs>
  <a:gs pos="100000">
    <a:schemeClr val="accent1"/>
  </a:gs>
</a:gsLst>`
	return &CT_GradientStopList{mustParseFragment(xml)}
}

// CT_GradientStopList is an `a:gsLst` element.
type CT_GradientStopList struct{ *Element }

// GsLst returns the `a:gs` children in document order.
func (e *CT_GradientStopList) GsLst() []*CT_GradientStop {
	nodes := e.FindAll("a:gs")
	out := make([]*CT_GradientStop, 0, len(nodes))
	for _, n := range nodes {
		out = append(out, &CT_GradientStop{colorContainer{n}})
	}
	return out
}

// CT_GradientStop is an `a:gs` element.
type CT_GradientStop struct{ colorContainer }

// Pos is the required `pos` attribute, a fraction along the gradient.
func (e *CT_GradientStop) Pos() float64 {
	return ST_PositiveFixedPercentage.FromXML(e.MustGet("pos"))
}

// SetPos sets the `pos` attribute.
func (e *CT_GradientStop) SetPos(v float64) {
	e.SetAttr("pos", ST_PositiveFixedPercentage.ToXML(v))
}

// CT_LinearShadeProperties is an `a:lin` element.
type CT_LinearShadeProperties struct{ *Element }

// Ang is the gradient angle in degrees, or nil when not set.
func (e *CT_LinearShadeProperties) Ang() *float64 {
	v, ok := e.Get("ang")
	if !ok {
		return nil
	}
	a := ST_PositiveFixedAngle.FromXML(v)
	return &a
}

// SetAng sets the gradient angle in degrees.
func (e *CT_LinearShadeProperties) SetAng(v float64) {
	e.SetAttr("ang", ST_PositiveFixedAngle.ToXML(v))
}

// CT_Blip is an `a:blip` element referencing an image part.
type CT_Blip struct{ *Element }

// REmbed is the `r:embed` relationship id, or "" when absent.
func (e *CT_Blip) REmbed() string { return e.GetDefault("r:embed", "") }

// SetREmbed sets the `r:embed` relationship id.
func (e *CT_Blip) SetREmbed(v string) { e.SetAttr("r:embed", v) }

// blipFillSeq is CT_BlipFillProperties' child sequence.
var blipFillSeq = []string{"a:blip", "a:srcRect", "a:tile", "a:stretch"}

// CT_BlipFillProperties is an `a:blipFill` element.
type CT_BlipFillProperties struct{ *Element }

// AsBlipFill wraps an `a:blipFill` element.
func AsBlipFill(e *Element) *CT_BlipFillProperties { return &CT_BlipFillProperties{e} }

// Blip returns the `a:blip` child, or nil.
func (e *CT_BlipFillProperties) Blip() *CT_Blip {
	if n := e.Find("a:blip"); n != nil {
		return &CT_Blip{n}
	}
	return nil
}

// GetOrAddBlip returns the `a:blip` child, adding it if absent.
func (e *CT_BlipFillProperties) GetOrAddBlip() *CT_Blip {
	return &CT_Blip{e.GetOrAdd("a:blip", blipFillSeq[1:]...)}
}

// SrcRect returns the `a:srcRect` child, or nil.
func (e *CT_BlipFillProperties) SrcRect() *CT_RelativeRect {
	if n := e.Find("a:srcRect"); n != nil {
		return &CT_RelativeRect{n}
	}
	return nil
}

// Crop sets the `a:srcRect` child to the given fractional insets.
func (e *CT_BlipFillProperties) Crop(left, top, right, bottom float64) {
	e.RemoveAll("a:srcRect")
	srcRect := &CT_RelativeRect{e.AddChild("a:srcRect", blipFillSeq[2:]...)}
	srcRect.SetL(left)
	srcRect.SetT(top)
	srcRect.SetR(right)
	srcRect.SetB(bottom)
}

// CT_RelativeRect is an `a:srcRect` element — fractional crop insets.
type CT_RelativeRect struct{ *Element }

func (e *CT_RelativeRect) frac(name string) float64 {
	if v, ok := e.Get(name); ok {
		return ST_Percentage.FromXML(v)
	}
	return 0.0
}

func (e *CT_RelativeRect) setFrac(name string, v float64) {
	if v == 0.0 {
		e.DelAttr(name)
		return
	}
	e.SetAttr(name, ST_Percentage.ToXML(v))
}

// L is the left inset fraction.
func (e *CT_RelativeRect) L() float64 { return e.frac("l") }

// SetL sets the left inset fraction.
func (e *CT_RelativeRect) SetL(v float64) { e.setFrac("l", v) }

// T is the top inset fraction.
func (e *CT_RelativeRect) T() float64 { return e.frac("t") }

// SetT sets the top inset fraction.
func (e *CT_RelativeRect) SetT(v float64) { e.setFrac("t", v) }

// R is the right inset fraction.
func (e *CT_RelativeRect) R() float64 { return e.frac("r") }

// SetR sets the right inset fraction.
func (e *CT_RelativeRect) SetR(v float64) { e.setFrac("r", v) }

// B is the bottom inset fraction.
func (e *CT_RelativeRect) B() float64 { return e.frac("b") }

// SetB sets the bottom inset fraction.
func (e *CT_RelativeRect) SetB(v float64) { e.setFrac("b", v) }

// CT_PresetLineDashProperties is an `a:prstDash` element.
type CT_PresetLineDashProperties struct{ *Element }

// Val is the `val` attribute naming the dash style, or "" when absent.
func (e *CT_PresetLineDashProperties) Val() (string, bool) { return e.Get("val") }

// SetVal sets the `val` attribute.
func (e *CT_PresetLineDashProperties) SetVal(v string) { e.SetAttr("val", v) }

// LineWidth returns an `a:ln` element's width, for callers that hold the raw
// element rather than the wrapper.
func LineWidth(ln *Element) util.Length { return (&CT_LineProperties{ln}).W() }

// AsSRgbColor wraps an `a:srgbClr` element.
func AsSRgbColor(e *Element) *CT_SRgbColor { return &CT_SRgbColor{baseColorElement{e}} }

// AsSchemeColor wraps an `a:schemeClr` element.
func AsSchemeColor(e *Element) *CT_SchemeColor { return &CT_SchemeColor{baseColorElement{e}} }

// AsGradientStop wraps an `a:gs` element.
func AsGradientStop(e *Element) *CT_GradientStop { return &CT_GradientStop{colorContainer{e}} }
