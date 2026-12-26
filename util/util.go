// Package util provides the length value type and unit constructors.
//
// Ported from pptx/util.py.
package util

// EMU-per-unit constants, from pptx.util.Length.
const (
	emusPerInch       = 914400
	emusPerCentipoint = 127
	emusPerCm         = 360000
	emusPerMm         = 36000
	emusPerPt         = 12700
)

// Length is a length in English Metric Units (EMU), the unit OOXML stores.
//
// Ported from pptx.util.Length, which subclasses int. Go cannot subclass, so
// Length is a defined int64 type; python-pptx's Inches, Cm, Mm, Pt and
// Centipoints subclasses exist only as constructors and become the functions
// below.
type Length int64

// Inches returns the length in inches.
func (l Length) Inches() float64 { return float64(l) / float64(emusPerInch) }

// Centipoints returns the length in hundredths of a point (1/7200 inch).
// PowerPoint stores font size in centipoints.
//
// python-pptx computes this with `//`, which floors. Go's `/` truncates toward
// zero, so the two disagree for negative lengths — hence the explicit floor.
func (l Length) Centipoints() int64 { return floorDiv(int64(l), emusPerCentipoint) }

// Cm returns the length in centimeters.
func (l Length) Cm() float64 { return float64(l) / float64(emusPerCm) }

// Emu returns the length in English Metric Units.
func (l Length) Emu() int64 { return int64(l) }

// Mm returns the length in millimeters.
func (l Length) Mm() float64 { return float64(l) / float64(emusPerMm) }

// Pt returns the length in points.
func (l Length) Pt() float64 { return float64(l) / float64(emusPerPt) }

// Inches returns a Length of the given number of inches.
//
// The conversion truncates toward zero, matching python-pptx's int(inches *
// 914400). It does not round.
func Inches(inches float64) Length { return Length(int64(inches * emusPerInch)) }

// Centipoints returns a Length of the given number of hundredths of a point.
func Centipoints(centipoints int64) Length { return Length(centipoints * emusPerCentipoint) }

// Cm returns a Length of the given number of centimeters.
func Cm(cm float64) Length { return Length(int64(cm * emusPerCm)) }

// Emu returns a Length of the given number of English Metric Units.
func Emu(emu int64) Length { return Length(emu) }

// Mm returns a Length of the given number of millimeters.
func Mm(mm float64) Length { return Length(int64(mm * emusPerMm)) }

// Pt returns a Length of the given number of points.
func Pt(points float64) Length { return Length(int64(points * emusPerPt)) }

// floorDiv divides a by b rounding toward negative infinity, matching Python's
// `//` operator. b must be positive.
func floorDiv(a, b int64) int64 {
	q := a / b
	if a%b != 0 && (a < 0) != (b < 0) {
		q--
	}
	return q
}
