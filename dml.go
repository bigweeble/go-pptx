package pptx

import (
	"fmt"
	"strings"

	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/oxml"
	"github.com/bigweeble/go-pptx/util"
)

// Ported from pptx/dml/color.py, fill.py, line.py.

// RGBColor is an explicit color as red, green and blue components.
type RGBColor struct{ R, G, B uint8 }

// NewRGBColor returns an RGBColor.
func NewRGBColor(r, g, b uint8) RGBColor { return RGBColor{r, g, b} }

// RGBColorFromString parses a six-digit hex string such as "3F2CDA".
func RGBColorFromString(s string) (RGBColor, error) {
	if len(s) != 6 {
		return RGBColor{}, &exc.ValueError{Msg: fmt.Sprintf(
			"RGB string must be six characters long, got '%s'", s)}
	}
	var c RGBColor
	if _, err := fmt.Sscanf(strings.ToUpper(s), "%02X%02X%02X", &c.R, &c.G, &c.B); err != nil {
		return RGBColor{}, &exc.ValueError{Msg: fmt.Sprintf(
			"RGB string must be valid hex string, got '%s'", s)}
	}
	return c, nil
}

// String returns the uppercase six-digit hex form, matching how python-pptx
// writes the value into XML.
func (c RGBColor) String() string { return fmt.Sprintf("%02X%02X%02X", c.R, c.G, c.B) }

// fillHost is implemented by every element that can carry a fill: `p:spPr`,
// `a:ln`, `a:rPr`, `p:bgPr`.
//
// python-pptx relies on those element classes sharing an `eg_fillProperties`
// interface; Go states it explicitly.
type fillHost interface {
	EgFillProperties() *oxml.Element
	RemoveEgFillProperties()
	GetOrChangeToFill(tag string) *oxml.Element
}

// FillFormat provides access to a shape's fill.
type FillFormat struct{ host fillHost }

// Type reports the kind of fill, or nil when the element specifies none and
// the fill is therefore inherited.
func (f *FillFormat) Type() *enum.MSO_FILL_TYPE {
	elm := f.host.EgFillProperties()
	if elm == nil {
		return nil
	}
	var t enum.MSO_FILL_TYPE
	switch elm.Tag {
	case "a:noFill":
		t = enum.MSO_FILL_TYPE_BACKGROUND
	case "a:solidFill":
		t = enum.MSO_FILL_TYPE_SOLID
	case "a:gradFill":
		t = enum.MSO_FILL_TYPE_GRADIENT
	case "a:blipFill":
		t = enum.MSO_FILL_TYPE_PICTURE
	case "a:pattFill":
		t = enum.MSO_FILL_TYPE_PATTERNED
	case "a:grpFill":
		t = enum.MSO_FILL_TYPE_GROUP
	default:
		return nil
	}
	return &t
}

// Solid switches the fill to a solid color.
//
// The color itself is then set through ForeColor; python-pptx works the same
// way, because a solid fill with no color element is still valid XML.
func (f *FillFormat) Solid() { f.host.GetOrChangeToFill("a:solidFill") }

// Background switches the fill off, letting whatever is behind show through.
func (f *FillFormat) Background() { f.host.GetOrChangeToFill("a:noFill") }

// Patterned switches the fill to a pattern.
func (f *FillFormat) Patterned() { f.host.GetOrChangeToFill("a:pattFill") }

// Gradient switches the fill to a gradient, seeded with the default two-stop
// subtree PowerPoint produces.
func (f *FillFormat) Gradient() {
	f.host.RemoveEgFillProperties()
	elm := f.host.GetOrChangeToFill("a:gradFill")
	// Replace the bare element with the full default subtree: a gradFill with
	// no stops is not renderable.
	defaults := oxml.NewGradFill()
	for _, attr := range defaults.Attrs {
		elm.SetAttr(attr.Name, attr.Value)
	}
	for _, child := range defaults.Children {
		elm.Append(child)
	}
}

// ForeColor returns the fill's foreground color.
//
// Errors when the fill type has no foreground color — a background (none) fill
// or an inherited fill — matching python-pptx, which raises TypeError.
func (f *FillFormat) ForeColor() (*ColorFormat, error) {
	elm := f.host.EgFillProperties()
	if elm == nil {
		return nil, &exc.TypeError{Msg: "fill type is inherited; call Solid() first"}
	}
	switch elm.Tag {
	case "a:solidFill":
		return &ColorFormat{host: oxml.AsSolidFill(elm)}, nil
	case "a:pattFill":
		return &ColorFormat{host: oxml.AsPatternFill(elm).GetOrAddFgClr()}, nil
	}
	return nil, &exc.TypeError{Msg: fmt.Sprintf(
		"fill type %s has no foreground color", elm.Tag)}
}

// BackColor returns a patterned fill's background color.
func (f *FillFormat) BackColor() (*ColorFormat, error) {
	elm := f.host.EgFillProperties()
	if elm == nil || elm.Tag != "a:pattFill" {
		return nil, &exc.TypeError{Msg: "fill type has no background color"}
	}
	return &ColorFormat{host: oxml.AsPatternFill(elm).GetOrAddBgClr()}, nil
}

// PatternType reports a patterned fill's pattern, or nil when unset.
func (f *FillFormat) PatternType() *enum.MSO_PATTERN_TYPE {
	elm := f.host.EgFillProperties()
	if elm == nil || elm.Tag != "a:pattFill" {
		return nil
	}
	return oxml.AsPatternFill(elm).Prst()
}

// SetPatternType sets a patterned fill's pattern.
func (f *FillFormat) SetPatternType(v enum.MSO_PATTERN_TYPE) error {
	elm := f.host.EgFillProperties()
	if elm == nil || elm.Tag != "a:pattFill" {
		return &exc.TypeError{Msg: "fill is not patterned; call Patterned() first"}
	}
	return oxml.AsPatternFill(elm).SetPrst(v)
}

// GradientAngle reports the angle of a linear gradient in degrees.
func (f *FillFormat) GradientAngle() (float64, error) {
	elm := f.host.EgFillProperties()
	if elm == nil || elm.Tag != "a:gradFill" {
		return 0, &exc.TypeError{Msg: "fill is not a gradient"}
	}
	lin := oxml.AsGradientFill(elm).Lin()
	if lin == nil {
		return 0, &exc.ValueError{Msg: "gradient fill is not linear"}
	}
	ang := lin.Ang()
	if ang == nil {
		return 0, nil
	}
	// PowerPoint measures gradient angle clockwise; python-pptx presents it
	// counter-clockwise, so the two disagree by a sign and a wrap.
	return counterClockwise(*ang), nil
}

// SetGradientAngle sets the angle of a linear gradient in degrees.
func (f *FillFormat) SetGradientAngle(v float64) error {
	elm := f.host.EgFillProperties()
	if elm == nil || elm.Tag != "a:gradFill" {
		return &exc.TypeError{Msg: "fill is not a gradient"}
	}
	grad := oxml.AsGradientFill(elm)
	grad.RemovePath()
	grad.GetOrAddLin().SetAng(counterClockwise(v))
	return nil
}

// counterClockwise converts between PowerPoint's clockwise gradient angle and
// the counter-clockwise convention python-pptx exposes. The mapping is its own
// inverse.
func counterClockwise(deg float64) float64 {
	v := -deg
	for v < 0 {
		v += 360.0
	}
	for v >= 360.0 {
		v -= 360.0
	}
	return v
}

// GradientStops returns the stops of a gradient fill.
func (f *FillFormat) GradientStops() ([]*GradientStop, error) {
	elm := f.host.EgFillProperties()
	if elm == nil || elm.Tag != "a:gradFill" {
		return nil, &exc.TypeError{Msg: "fill is not a gradient"}
	}
	gsLst := oxml.AsGradientFill(elm).GetOrAddGsLst()
	stops := gsLst.GsLst()
	out := make([]*GradientStop, 0, len(stops))
	for _, gs := range stops {
		out = append(out, &GradientStop{gs: gs})
	}
	return out, nil
}

// GradientStop is one color stop in a gradient fill.
type GradientStop struct{ gs *oxml.CT_GradientStop }

// Position is the stop's position along the gradient, 0.0 to 1.0.
func (g *GradientStop) Position() float64 { return g.gs.Pos() }

// SetPosition sets the stop's position, which must be between 0.0 and 1.0.
func (g *GradientStop) SetPosition(v float64) error {
	if v < 0.0 || v > 1.0 {
		return &exc.ValueError{Msg: fmt.Sprintf(
			"gradient stop position must be in range 0.0 to 1.0, got %v", v)}
	}
	g.gs.SetPos(v)
	return nil
}

// Color returns the stop's color.
func (g *GradientStop) Color() *ColorFormat {
	return &ColorFormat{host: g.gs}
}

// colorHost is implemented by every element that holds a color choice.
type colorHost interface {
	EgColorChoice() *oxml.Element
	RemoveEgColorChoice()
	GetOrChangeToSrgbClr() *oxml.CT_SRgbColor
	GetOrChangeToSchemeClr() *oxml.CT_SchemeColor
}

// ColorFormat provides access to a color: either an explicit RGB value or a
// theme color reference.
type ColorFormat struct{ host colorHost }

// Type reports how the color is specified, or nil when no color is present.
func (c *ColorFormat) Type() *enum.MSO_COLOR_TYPE {
	elm := c.host.EgColorChoice()
	if elm == nil {
		return nil
	}
	var t enum.MSO_COLOR_TYPE
	switch elm.Tag {
	case "a:srgbClr":
		t = enum.MSO_COLOR_TYPE_RGB
	case "a:schemeClr":
		t = enum.MSO_COLOR_TYPE_SCHEME
	case "a:hslClr":
		t = enum.MSO_COLOR_TYPE_HSL
	case "a:prstClr":
		t = enum.MSO_COLOR_TYPE_PRESET
	case "a:scrgbClr":
		t = enum.MSO_COLOR_TYPE_SCRGB
	case "a:sysClr":
		t = enum.MSO_COLOR_TYPE_SYSTEM
	default:
		return nil
	}
	return &t
}

// RGB returns the explicit color value.
//
// Errors unless the color is an explicit RGB one, matching python-pptx's
// AttributeError for a theme color.
func (c *ColorFormat) RGB() (RGBColor, error) {
	elm := c.host.EgColorChoice()
	if elm == nil || elm.Tag != "a:srgbClr" {
		return RGBColor{}, &exc.TypeError{Msg: "color is not an explicit RGB value"}
	}
	return RGBColorFromString(oxml.AsSRgbColor(elm).Val())
}

// SetRGB sets an explicit color value, replacing a theme color if present.
func (c *ColorFormat) SetRGB(v RGBColor) {
	c.host.GetOrChangeToSrgbClr().SetVal(v.String())
}

// ThemeColor returns the theme color this color references.
func (c *ColorFormat) ThemeColor() (enum.MSO_THEME_COLOR, error) {
	elm := c.host.EgColorChoice()
	if elm == nil || elm.Tag != "a:schemeClr" {
		return 0, &exc.TypeError{Msg: "color is not a theme color"}
	}
	return oxml.AsSchemeColor(elm).Val()
}

// SetThemeColor sets a theme color, replacing an explicit value if present.
func (c *ColorFormat) SetThemeColor(v enum.MSO_THEME_COLOR) error {
	// Checked first so that a rejected value leaves the color as it was.
	if _, err := v.ToXML(); err != nil {
		return err
	}
	return c.host.GetOrChangeToSchemeClr().SetVal(v)
}

// Brightness reports the color's brightness adjustment, -1.0 to 1.0.
//
// Negative values darken, positive lighten; 0 means no adjustment. The value
// is stored as a pair of luminance modifiers rather than a single attribute.
func (c *ColorFormat) Brightness() float64 {
	elm := c.host.EgColorChoice()
	if elm == nil {
		return 0.0
	}
	lumMod := elm.Find("a:lumMod")
	lumOff := elm.Find("a:lumOff")

	if lumOff != nil {
		// Lightening: lumOff carries the amount directly.
		if v, ok := lumOff.Get("val"); ok {
			return oxml.ST_Percentage.FromXML(v)
		}
	}
	if lumMod != nil {
		// Darkening: lumMod scales luminance, so brightness is its complement.
		if v, ok := lumMod.Get("val"); ok {
			return oxml.ST_Percentage.FromXML(v) - 1.0
		}
	}
	return 0.0
}

// SetBrightness sets the color's brightness adjustment, -1.0 to 1.0.
func (c *ColorFormat) SetBrightness(v float64) error {
	if v < -1.0 || v > 1.0 {
		return &exc.ValueError{Msg: fmt.Sprintf(
			"brightness must be in range -1.0 to 1.0, got %v", v)}
	}
	elm := c.host.EgColorChoice()
	if elm == nil {
		return &exc.TypeError{Msg: "no color is set; set an RGB or theme color first"}
	}
	elm.RemoveAll("a:lumMod", "a:lumOff")

	switch {
	case v > 0:
		// Lighten: scale luminance down and add the remainder back.
		elm.AddChild("a:lumMod").SetAttr("val", oxml.ST_Percentage.ToXML(1.0-v))
		elm.AddChild("a:lumOff").SetAttr("val", oxml.ST_Percentage.ToXML(v))
	case v < 0:
		// Darken: scale luminance only.
		elm.AddChild("a:lumMod").SetAttr("val", oxml.ST_Percentage.ToXML(1.0+v))
	}
	return nil
}

// LineFormat provides access to a shape's outline.
type LineFormat struct {
	spPr *oxml.CT_ShapeProperties
}

// Fill returns the line's fill, which is how its color is set.
func (l *LineFormat) Fill() *FillFormat {
	return &FillFormat{host: &lineFillHost{spPr: l.spPr}}
}

// lineFillHost holds a line's fill, creating the `a:ln` around it only when a
// fill is assigned.
type lineFillHost struct{ spPr *oxml.CT_ShapeProperties }

func (h *lineFillHost) EgFillProperties() *oxml.Element {
	if ln := h.spPr.Ln(); ln != nil {
		return ln.EgFillProperties()
	}
	return nil
}

func (h *lineFillHost) RemoveEgFillProperties() {
	if ln := h.spPr.Ln(); ln != nil {
		ln.RemoveEgFillProperties()
	}
}

func (h *lineFillHost) GetOrChangeToFill(tag string) *oxml.Element {
	return h.spPr.GetOrAddLn().GetOrChangeToFill(tag)
}

// Color is shorthand for the line's foreground color.
//
// Assigning a color switches the line to a solid fill, so no separate Solid()
// is needed. python-pptx makes that switch on access; here, as for Font.Color,
// reading changes nothing.
func (l *LineFormat) Color() (*ColorFormat, error) {
	return &ColorFormat{host: &lazyColorHost{fill: l.Fill()}}, nil
}

// Width is the line width, 0 when not set.
func (l *LineFormat) Width() util.Length {
	ln := l.spPr.Ln()
	if ln == nil {
		return 0
	}
	return ln.W()
}

// SetWidth sets the line width.
func (l *LineFormat) SetWidth(v util.Length) { l.spPr.GetOrAddLn().SetW(v) }

// DashStyle reports the line's dash style, or nil when unset.
func (l *LineFormat) DashStyle() *enum.MSO_LINE_DASH_STYLE {
	ln := l.spPr.Ln()
	if ln == nil {
		return nil
	}
	v, ok := ln.PrstDashVal()
	if !ok {
		return nil
	}
	d, err := enum.MSO_LINE_DASH_STYLE_FromXML(v)
	if err != nil {
		return nil
	}
	return &d
}

// SetDashStyle sets the line's dash style.
func (l *LineFormat) SetDashStyle(v enum.MSO_LINE_DASH_STYLE) error {
	s, err := v.ToXML()
	if err != nil {
		return err
	}
	l.spPr.GetOrAddLn().SetPrstDashVal(s)
	return nil
}

// Fill returns the shape's fill format.
func (s *Shape_) Fill() *FillFormat {
	return &FillFormat{host: s.element.SpPr()}
}

// Line returns the shape's outline format.
func (s *Shape_) Line() *LineFormat {
	return &LineFormat{spPr: s.element.SpPr()}
}

// Fill returns the run font's fill, which is how text color is set.
func (f *Font) Fill() *FillFormat { return &FillFormat{host: f.rPr} }

// Color returns the font's color.
//
// Reading it changes nothing: the run switches to a solid fill only when a
// color is assigned. python-pptx adds an empty `a:solidFill` on access, which
// overrides the color the run would have inherited from the theme.
func (f *Font) Color() (*ColorFormat, error) {
	return &ColorFormat{host: &lazyColorHost{fill: f.Fill()}}, nil
}

// lazyColorHost holds the color of a run or line, creating the `a:solidFill`
// around it only when a color is assigned.
type lazyColorHost struct{ fill *FillFormat }

// existing returns the solid fill, or nil when there is none.
func (h *lazyColorHost) existing() colorHost {
	elm := h.fill.host.EgFillProperties()
	if elm == nil || elm.Tag != "a:solidFill" {
		return nil
	}
	return oxml.AsSolidFill(elm)
}

// solid switches the fill to a solid one and returns it.
func (h *lazyColorHost) solid() colorHost {
	return oxml.AsSolidFill(h.fill.host.GetOrChangeToFill("a:solidFill"))
}

func (h *lazyColorHost) EgColorChoice() *oxml.Element {
	if solid := h.existing(); solid != nil {
		return solid.EgColorChoice()
	}
	return nil
}

func (h *lazyColorHost) RemoveEgColorChoice() {
	if solid := h.existing(); solid != nil {
		solid.RemoveEgColorChoice()
	}
}

func (h *lazyColorHost) GetOrChangeToSrgbClr() *oxml.CT_SRgbColor {
	return h.solid().GetOrChangeToSrgbClr()
}

func (h *lazyColorHost) GetOrChangeToSchemeClr() *oxml.CT_SchemeColor {
	return h.solid().GetOrChangeToSchemeClr()
}

// LanguageID returns the font's language.
//
// python-pptx reports MSO_LANGUAGE_ID.NONE rather than a null for a run with no
// language set, so an unset language and an explicit "none" are the same value
// here too.
func (f *Font) LanguageID() enum.MSO_LANGUAGE_ID {
	if v := f.rPr.Lang(); v != nil {
		return *v
	}
	return enum.MSO_LANGUAGE_ID_NONE
}

// SetLanguageID sets the font's language.
//
// Assigning NONE removes the attribute rather than writing it, which is what
// makes the run inherit the language again instead of asserting it has none.
func (f *Font) SetLanguageID(v enum.MSO_LANGUAGE_ID) error {
	if v == enum.MSO_LANGUAGE_ID_NONE {
		f.rPr.DelAttr("lang")
		return nil
	}
	return f.rPr.SetLang(v)
}
