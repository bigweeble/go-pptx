package oxml

import (
	"fmt"
	"math"
	"strconv"
	"strings"

	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/util"
)

// Ported from pptx/oxml/simpletypes.py.
//
// Each ST_/Xsd type in python-pptx is a bundle of classmethods with no state.
// Here each becomes a zero-size struct with methods, exposed as a package-level
// value, so `ST_Percentage.ToXML(v)` reads the same as the Python.
//
// Error policy follows spec §9: FromXML panics with *exc.InvalidXmlError when
// the document contains a value the schema does not allow (corrupt input),
// while Validate returns an error for caller-supplied values (recoverable).

// ---------------------------------------------------------------------------
// Numeric helpers whose behavior is measured, not assumed
// ---------------------------------------------------------------------------

// roundHalfEven rounds to the nearest integer, ties to even — Python's round().
//
// Five conversions in simpletypes.py go through `int(round(x))`, and Go's
// math.Round is ties-away-from-zero, so using it would disagree with
// python-pptx on every exact .5. Note this is the opposite of util.Length's
// constructors, which truncate; the two must not be conflated.
func roundHalfEven(f float64) float64 { return math.RoundToEven(f) }

// pyFloatStr formats a float the way Python's str()/repr() does.
//
// python-pptx's BaseFloatType.convert_to_xml is `str(float(value))`, and Go's
// strconv disagrees with Python in two ways that would corrupt attribute
// values: Python always writes a fractional part for integral floats ("1.0",
// not "1"), and Python switches to exponent notation at a different threshold
// (|x| >= 1e16 or < 1e-4) with a zero-padded two-digit exponent ("1e+16",
// "1e-05").
func pyFloatStr(f float64) string {
	switch {
	case math.IsNaN(f):
		return "nan"
	case math.IsInf(f, 1):
		return "inf"
	case math.IsInf(f, -1):
		return "-inf"
	case f == 0:
		if math.Signbit(f) {
			return "-0.0"
		}
		return "0.0"
	}

	// Shortest round-trip digits plus decimal exponent, e.g. "1.2345e+16".
	sci := strconv.FormatFloat(f, 'e', -1, 64)
	mantissa, expStr, _ := strings.Cut(sci, "e")
	exp, err := strconv.Atoi(expStr)
	if err != nil {
		return strconv.FormatFloat(f, 'g', -1, 64)
	}

	if exp >= -4 && exp < 16 {
		s := strconv.FormatFloat(f, 'f', -1, 64)
		if !strings.Contains(s, ".") {
			s += ".0"
		}
		return s
	}

	sign := "+"
	if exp < 0 {
		sign = "-"
		exp = -exp
	}
	return fmt.Sprintf("%se%s%02d", mantissa, sign, exp)
}

// mustAtoi parses an integer attribute value, panicking on malformed input.
func mustAtoi(s string) int {
	v, err := strconv.Atoi(strings.TrimSpace(s))
	if err != nil {
		panic(&exc.InvalidXmlError{Msg: fmt.Sprintf("value must be an integer, got %q", s)})
	}
	return v
}

// mustAtof parses a float attribute value, panicking on malformed input.
func mustAtof(s string) float64 {
	v, err := strconv.ParseFloat(strings.TrimSpace(s), 64)
	if err != nil {
		panic(&exc.InvalidXmlError{Msg: fmt.Sprintf("value must be a number, got %q", s)})
	}
	return v
}

func intInRange(v, lo, hi int, name string) error {
	if v < lo || v > hi {
		return &exc.ValueError{Msg: fmt.Sprintf(
			"%s must be in range %d to %d inclusive, got %d", name, lo, hi, v)}
	}
	return nil
}

func floatInRange(v, lo, hi float64, name string) error {
	if v < lo || v > hi {
		return &exc.ValueError{Msg: fmt.Sprintf(
			"%s must be in range %v to %v inclusive, got %v", name, lo, hi, v)}
	}
	return nil
}

func oneOf(v string, members []string, name string) error {
	for _, m := range members {
		if v == m {
			return nil
		}
	}
	return &exc.ValueError{Msg: fmt.Sprintf("%s must be one of %v, got %q", name, members, v)}
}

// ---------------------------------------------------------------------------
// xsd base types
// ---------------------------------------------------------------------------

type xsdString struct{ name string }

func (t xsdString) FromXML(s string) string { return s }
func (t xsdString) ToXML(v string) string   { return v }
func (t xsdString) Validate(v string) error { return nil }

type xsdBoolean struct{}

// FromXML accepts exactly the four lexical forms xsd:boolean allows.
func (xsdBoolean) FromXML(s string) bool {
	switch s {
	case "1", "true":
		return true
	case "0", "false":
		return false
	}
	panic(&exc.InvalidXmlError{Msg: fmt.Sprintf(
		"value must be one of '1', '0', 'true' or 'false', got '%s'", s)})
}

// ToXML writes the numeric form, matching python-pptx's {True: "1", False: "0"}.
func (xsdBoolean) ToXML(v bool) string {
	if v {
		return "1"
	}
	return "0"
}
func (xsdBoolean) Validate(bool) error { return nil }

type xsdDouble struct{ name string }

func (t xsdDouble) FromXML(s string) float64 { return mustAtof(s) }
func (t xsdDouble) ToXML(v float64) string   { return pyFloatStr(v) }
func (t xsdDouble) Validate(float64) error   { return nil }

type xsdIntRange struct {
	name   string
	lo, hi int
}

func (t xsdIntRange) FromXML(s string) int { return mustAtoi(s) }
func (t xsdIntRange) ToXML(v int) string   { return strconv.Itoa(v) }
func (t xsdIntRange) Validate(v int) error { return intInRange(v, t.lo, t.hi, t.name) }

type stringEnum struct {
	name    string
	members []string
}

func (t stringEnum) FromXML(s string) string { return s }
func (t stringEnum) ToXML(v string) string   { return v }
func (t stringEnum) Validate(v string) error { return oneOf(v, t.members, t.name) }

// Exported xsd base types.
var (
	XsdAnyUri        = xsdString{"XsdAnyUri"}
	XsdBoolean       = xsdBoolean{}
	XsdDouble        = xsdDouble{"XsdDouble"}
	XsdId            = xsdString{"XsdId"}
	XsdInt           = xsdIntRange{"XsdInt", -2147483648, 2147483647}
	XsdLong          = xsdIntRange{"XsdLong", math.MinInt64, math.MaxInt64}
	XsdString        = xsdString{"XsdString"}
	XsdToken         = xsdString{"XsdToken"}
	XsdUnsignedByte  = xsdIntRange{"XsdUnsignedByte", 0, 255}
	XsdUnsignedInt   = xsdIntRange{"XsdUnsignedInt", 0, 4294967295}
	XsdUnsignedShort = xsdIntRange{"XsdUnsignedShort", 0, 65535}
)

// ---------------------------------------------------------------------------
// ST_ types — string enumerations
// ---------------------------------------------------------------------------

var (
	// ST_BarDir is the `val` of `<c:barDir>`.
	ST_BarDir = stringEnum{"ST_BarDir", []string{"bar", "col"}}
	// ST_Direction is the `orient` of `<p:ph>`.
	ST_Direction = stringEnum{"ST_Direction", []string{"horz", "vert"}}
	// ST_Grouping is the `val` of `<c:grouping>`, also used for bar grouping.
	ST_Grouping = stringEnum{"ST_Grouping",
		[]string{"clustered", "percentStacked", "stacked", "standard"}}
	// ST_LayoutMode is the `val` of `<c:xMode>` and friends.
	ST_LayoutMode = stringEnum{"ST_LayoutMode", []string{"edge", "factor"}}
	// ST_Orientation is the `val` of `<c:orientation>`.
	ST_Orientation = stringEnum{"ST_Orientation", []string{"maxMin", "minMax"}}
	// ST_PlaceholderSize is the `sz` of `<p:ph>`.
	ST_PlaceholderSize = stringEnum{"ST_PlaceholderSize", []string{"full", "half", "quarter"}}
	// ST_TextWrappingType is the `wrap` of `<a:bodyPr>`.
	ST_TextWrappingType = stringEnum{"ST_TextWrappingType", []string{"none", "square"}}
	// ST_TargetMode is the `TargetMode` of a `<Relationship>`.
	ST_TargetMode = stringEnum{"ST_TargetMode", []string{"External", "Internal"}}
)

// ---------------------------------------------------------------------------
// ST_ types — plain strings
// ---------------------------------------------------------------------------

var (
	ST_ContentType    = xsdString{"ST_ContentType"}
	ST_Extension      = xsdString{"ST_Extension"}
	ST_RelationshipId = xsdString{"ST_RelationshipId"}
	ST_TextTypeface   = xsdString{"ST_TextTypeface"}
)

// stHexColorRGB is the six-digit hex color used by `<a:srgbClr val="...">`.
type stHexColorRGB struct{}

func (stHexColorRGB) FromXML(s string) string { return s }

// ToXML uppercases the value, matching python-pptx's stated preference for
// consistency in the emitted XML.
func (stHexColorRGB) ToXML(v string) string { return strings.ToUpper(v) }

func (stHexColorRGB) Validate(v string) error {
	if len(v) != 6 {
		return &exc.ValueError{Msg: fmt.Sprintf(
			"RGB string must be six characters long, got '%s'", v)}
	}
	if _, err := strconv.ParseUint(v, 16, 32); err != nil {
		return &exc.ValueError{Msg: fmt.Sprintf(
			"RGB string must be valid hex string, got '%s'", v)}
	}
	return nil
}

// ST_HexColorRGB is a six-character hex RGB string such as "3F2CDA".
var ST_HexColorRGB = stHexColorRGB{}

// ---------------------------------------------------------------------------
// ST_ types — integers with a constrained range
// ---------------------------------------------------------------------------

// percentSuffixInt reads an integer that may carry a trailing '%'.
type percentSuffixInt struct {
	name   string
	lo, hi int
}

func (t percentSuffixInt) FromXML(s string) int {
	if strings.Contains(s, "%") {
		return mustAtoi(strings.ReplaceAll(s, "%", ""))
	}
	return mustAtoi(s)
}
func (t percentSuffixInt) ToXML(v int) string   { return strconv.Itoa(v) }
func (t percentSuffixInt) Validate(v int) error { return intInRange(v, t.lo, t.hi, t.name) }

var (
	// ST_BubbleScale is a percent in 0..300, optionally '%'-suffixed.
	ST_BubbleScale = percentSuffixInt{"ST_BubbleScale", 0, 300}
	// ST_GapAmount is a percent in 0..500, optionally '%'-suffixed.
	ST_GapAmount = percentSuffixInt{"ST_GapAmount", 0, 500}
	// ST_Overlap is a percent in -100..100, optionally '%'-suffixed.
	ST_Overlap = percentSuffixInt{"ST_Overlap", -100, 100}
	// ST_LblOffset is 0..1000, optionally '%'-suffixed.
	ST_LblOffset = percentSuffixInt{"ST_LblOffset", 0, 1000}

	ST_DrawingElementId    = xsdIntRange{"ST_DrawingElementId", 0, 4294967295}
	ST_MarkerSize          = xsdIntRange{"ST_MarkerSize", 2, 72}
	ST_SlideId             = xsdIntRange{"ST_SlideId", 256, 2147483647}
	ST_Style               = xsdIntRange{"ST_Style", 1, 48}
	ST_TextFontSize        = xsdIntRange{"ST_TextFontSize", 100, 400000}
	ST_TextIndentLevelType = xsdIntRange{"ST_TextIndentLevelType", 0, 8}

	// ST_CoordinateUnqualified is a plain EMU integer with the OOXML coordinate
	// range, used where the value is not wrapped as a Length.
	ST_CoordinateUnqualified = xsdIntRange{"ST_CoordinateUnqualified", -27273042329600, 27273042316900}
)

// ---------------------------------------------------------------------------
// ST_ types — lengths (util.Length)
// ---------------------------------------------------------------------------

// universalMeasure parses forms like "12.5pt" or "2in".
//
// python-pptx applies int(round(...)) here, so ties go to even.
var universalMeasureMultipliers = map[string]float64{
	"mm": 36000,
	"cm": 360000,
	"in": 914400,
	"pt": 12700,
	"pc": 152400,
	"pi": 152400,
}

type stUniversalMeasure struct{}

func (stUniversalMeasure) FromXML(s string) util.Length {
	if len(s) < 3 {
		panic(&exc.InvalidXmlError{Msg: fmt.Sprintf("invalid universal measure %q", s)})
	}
	floatPart, unitsPart := s[:len(s)-2], s[len(s)-2:]
	mult, ok := universalMeasureMultipliers[unitsPart]
	if !ok {
		panic(&exc.InvalidXmlError{Msg: fmt.Sprintf("unknown measurement unit %q in %q", unitsPart, s)})
	}
	return util.Length(int64(roundHalfEven(mustAtof(floatPart) * mult)))
}
func (stUniversalMeasure) ToXML(v util.Length) string { return strconv.FormatInt(int64(v), 10) }
func (stUniversalMeasure) Validate(util.Length) error { return nil }

// ST_UniversalMeasure is a length with an explicit unit suffix, e.g. "2.5in".
var ST_UniversalMeasure = stUniversalMeasure{}

// hasMeasureSuffix reports whether a coordinate string carries a unit suffix.
// python-pptx tests for the letters i, m and p, which together cover in, mm,
// cm, pt, pc and pi.
func hasMeasureSuffix(s string) bool {
	return strings.ContainsAny(s, "imp")
}

type stCoordinate struct {
	name   string
	lo, hi int64
}

func (t stCoordinate) FromXML(s string) util.Length {
	if hasMeasureSuffix(s) {
		return ST_UniversalMeasure.FromXML(s)
	}
	return util.Length(int64(mustAtoi(s)))
}
func (t stCoordinate) ToXML(v util.Length) string { return strconv.FormatInt(int64(v), 10) }
func (t stCoordinate) Validate(v util.Length) error {
	if int64(v) < t.lo || int64(v) > t.hi {
		return &exc.ValueError{Msg: fmt.Sprintf(
			"%s must be in range %d to %d inclusive, got %d", t.name, t.lo, t.hi, int64(v))}
	}
	return nil
}

var (
	// ST_Coordinate is an EMU length, optionally written with a unit suffix.
	ST_Coordinate = stCoordinate{"ST_Coordinate", -27273042329600, 27273042316900}
	// ST_Coordinate32 is the 32-bit variant of ST_Coordinate.
	ST_Coordinate32 = stCoordinate{"ST_Coordinate32", -2147483648, 2147483647}
	// ST_Coordinate32Unqualified is a 32-bit EMU length with no unit suffix.
	ST_Coordinate32Unqualified = stCoordinate{"ST_Coordinate32Unqualified", -2147483648, 2147483647}
	// ST_PositiveCoordinate is a non-negative EMU length.
	ST_PositiveCoordinate = stCoordinate{"ST_PositiveCoordinate", 0, 27273042316900}
	// ST_LineWidth is a line width in EMU, 0..20116800 (0..1584 points).
	ST_LineWidth = stCoordinate{"ST_LineWidth", 0, 20116800}
	// ST_SlideSizeCoordinate is a slide dimension, 914400..51206400 (1..56 in).
	ST_SlideSizeCoordinate = stCoordinate{"ST_SlideSizeCoordinate", 914400, 51206400}
)

// stTextSpacingPoint reads and writes centipoints as a Length.
type stTextSpacingPoint struct{}

func (stTextSpacingPoint) FromXML(s string) util.Length {
	return util.Centipoints(int64(mustAtoi(s)))
}
func (stTextSpacingPoint) ToXML(v util.Length) string {
	return strconv.FormatInt(v.Centipoints(), 10)
}
func (stTextSpacingPoint) Validate(v util.Length) error {
	if int64(v) < 0 || int64(v) > 20116800 {
		return &exc.ValueError{Msg: fmt.Sprintf(
			"ST_TextSpacingPoint must be in range 0 to 20116800 inclusive, got %d", int64(v))}
	}
	return nil
}

// ST_TextSpacingPoint is a spacing distance stored in centipoints.
var ST_TextSpacingPoint = stTextSpacingPoint{}

// ---------------------------------------------------------------------------
// ST_ types — floats
// ---------------------------------------------------------------------------

const (
	degreeIncrements = 60000
	threeSixty       = 360 * degreeIncrements
)

// stAngle is a rotation in 60000ths of a degree, presented as float degrees.
type stAngle struct{}

func (stAngle) FromXML(s string) float64 {
	rot := mustAtoi(s) % threeSixty
	// Go's % keeps the sign of the dividend; Python's is always non-negative
	// for a positive modulus, and the normalization below depends on that.
	if rot < 0 {
		rot += threeSixty
	}
	return float64(rot) / degreeIncrements
}

func (stAngle) ToXML(v float64) string {
	rot := int(roundHalfEven(v*degreeIncrements)) % threeSixty
	if rot < 0 {
		rot += threeSixty
	}
	return strconv.Itoa(rot)
}
func (stAngle) Validate(float64) error { return nil }

// ST_Angle is the `rot` of `<a:xfrm>`, in degrees.
var ST_Angle = stAngle{}

// stPositiveFixedAngle normalizes to [0, 360) before conversion.
type stPositiveFixedAngle struct{}

func (stPositiveFixedAngle) FromXML(s string) float64 { return ST_Angle.FromXML(s) }

func (stPositiveFixedAngle) ToXML(degrees float64) string {
	switch {
	case degrees < 0:
		degrees = math.Mod(degrees, -360) + 360
	case degrees > 0:
		degrees = math.Mod(degrees, 360)
	}
	return strconv.Itoa(int(roundHalfEven(degrees * degreeIncrements)))
}
func (stPositiveFixedAngle) Validate(float64) error { return nil }

// ST_PositiveFixedAngle is `a:lin@ang`, constrained to [0, 360) degrees.
var ST_PositiveFixedAngle = stPositiveFixedAngle{}

// stPercentage reads "42000" or "42.0%" and presents a float fraction.
type stPercentage struct {
	name   string
	lo, hi float64
}

func (t stPercentage) FromXML(s string) float64 {
	if strings.Contains(s, "%") {
		return mustAtof(strings.TrimSuffix(s, "%")) / 100.0
	}
	return float64(mustAtoi(s)) / 100000.0
}
func (t stPercentage) ToXML(v float64) string {
	return strconv.Itoa(int(roundHalfEven(v * 100000.0)))
}
func (t stPercentage) Validate(v float64) error { return floatInRange(v, t.lo, t.hi, t.name) }

var (
	// ST_Percentage is a percentage in 1000ths of a percent, presented as a
	// fraction (42000 -> 0.42).
	ST_Percentage = stPercentage{"ST_Percentage", -21474.83648, 21474.83647}
	// ST_PositiveFixedPercentage is ST_Percentage constrained to 0.0..1.0.
	ST_PositiveFixedPercentage = stPercentage{"ST_PositiveFixedPercentage", 0.0, 1.0}
)

// stAxisUnit is a positive double.
type stAxisUnit struct{}

func (stAxisUnit) FromXML(s string) float64 { return mustAtof(s) }
func (stAxisUnit) ToXML(v float64) string   { return pyFloatStr(v) }
func (stAxisUnit) Validate(v float64) error {
	if v <= 0.0 {
		return &exc.ValueError{Msg: fmt.Sprintf("must be positive numeric value, got %v", v)}
	}
	return nil
}

// ST_AxisUnit is `val` on `<c:majorUnit>` and similar.
var ST_AxisUnit = stAxisUnit{}

// stTextFontScale is `fontScale` on `<a:normAutofit>`, a percent 1.0..100.0.
type stTextFontScale struct{}

func (stTextFontScale) FromXML(s string) float64 {
	if strings.HasSuffix(s, "%") {
		return mustAtof(strings.TrimSuffix(s, "%"))
	}
	return float64(mustAtoi(s)) / 1000.0
}

// ToXML truncates rather than rounding — python-pptx uses int(value * 1000.0)
// here, unlike the round() used by the percentage and angle types.
func (stTextFontScale) ToXML(v float64) string { return strconv.Itoa(int(v * 1000.0)) }

func (stTextFontScale) Validate(v float64) error {
	if v < 1.0 || v > 100.0 {
		return &exc.ValueError{Msg: fmt.Sprintf(
			"value must be in range 1.0..100.0 (percent), got %v", v)}
	}
	return nil
}

// ST_TextFontScalePercentOrPercentString is `a:normAutofit@fontScale`.
var ST_TextFontScalePercentOrPercentString = stTextFontScale{}

// stTextSpacingPercent is line spacing as a multiple of line height.
type stTextSpacingPercent struct{}

func (stTextSpacingPercent) FromXML(s string) float64 {
	if strings.HasSuffix(s, "%") {
		return mustAtof(strings.TrimSuffix(s, "%")) / 100.0
	}
	return float64(mustAtoi(s)) / 100000.0
}
func (stTextSpacingPercent) ToXML(v float64) string {
	return strconv.Itoa(int(roundHalfEven(v * 100000.0)))
}
func (stTextSpacingPercent) Validate(v float64) error {
	return floatInRange(v, 0.0, 132.0, "ST_TextSpacingPercentOrPercentString")
}

// ST_TextSpacingPercentOrPercentString is `a:lnSpc/a:spcPct@val`.
var ST_TextSpacingPercentOrPercentString = stTextSpacingPercent{}
