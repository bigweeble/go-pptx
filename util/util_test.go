package util_test

import (
	"fmt"
	"testing"

	"github.com/bigweeble/go-pptx/util"
)

// TestLengthFormatsAsABareInteger pins Length's default formatting, which the
// XML writer depends on.
//
// python-pptx's ST_Coordinate.convert_to_xml is `str(value)`, and because
// Length subclasses int that yields bare digits. Length has no String method,
// so fmt's %v/Sprint fall through to the underlying int64 and produce the same
// thing. Length must never gain a String method: the moment it does, every
// `%v` call site formatting a length into an XML attribute would silently
// start emitting decorated text ("1 in", "914400 EMU", …) and write corrupt
// documents, while the `%d` call sites kept working — a divergence no
// compile error and no type check would catch. Use an explicit conversion
// (Inches(), Pt(), …) for human-readable output instead.
func TestLengthFormatsAsABareInteger(t *testing.T) {
	for _, tc := range []struct {
		l    util.Length
		want string
	}{
		{util.Emu(914400), "914400"},
		{util.Emu(0), "0"},
		{util.Emu(-914400), "-914400"},
		{util.Inches(1), "914400"},
	} {
		if got := fmt.Sprint(tc.l); got != tc.want {
			t.Errorf("fmt.Sprint(%d) = %q, want %q; "+
				"Length must not define a String method", int64(tc.l), got, tc.want)
		}
		if got := fmt.Sprintf("%v", tc.l); got != tc.want {
			t.Errorf("%%v of %d = %q, want %q", int64(tc.l), got, tc.want)
		}
	}
}

func TestConstructorsTruncateTowardZero(t *testing.T) {
	// python-pptx uses int(x), which truncates toward zero. The Pt(±0.0625)
	// and Pt(±0.125) cases are the ones that matter: their raw products are
	// 793.75 and 1587.5, so truncation, rounding and flooring all disagree.
	//   Pt(0.0625):  raw  793.75  -> trunc  793, round  794
	//   Pt(-0.0625): raw -793.75  -> trunc -793, floor -794
	//   Pt(0.125):   raw 1587.5   -> trunc 1587, round-half-even 1588
	// All expected values below were read from python-pptx 1.0.2, not derived.
	for _, tc := range []struct {
		name string
		got  util.Length
		want util.Length
	}{
		{"Inches(1)", util.Inches(1), 914400},
		{"Inches(1.5)", util.Inches(1.5), 1371600},
		{"Inches(-1.5)", util.Inches(-1.5), -1371600},
		{"Pt(18)", util.Pt(18), 228600},
		{"Pt(0.7)", util.Pt(0.7), 8890},
		{"Pt(-0.7)", util.Pt(-0.7), -8890},
		{"Pt(0.0625)", util.Pt(0.0625), 793},
		{"Pt(-0.0625)", util.Pt(-0.0625), -793},
		{"Pt(0.125)", util.Pt(0.125), 1587},
		{"Pt(-0.125)", util.Pt(-0.125), -1587},
		{"Pt(0.3125)", util.Pt(0.3125), 3968},
		{"Cm(2.54)", util.Cm(2.54), 914400},
		{"Mm(25.4)", util.Mm(25.4), 914400},
		{"Emu(4242)", util.Emu(4242), 4242},
		{"Centipoints(1800)", util.Centipoints(1800), 228600},
	} {
		if tc.got != tc.want {
			t.Errorf("%s = %d, want %d", tc.name, tc.got, tc.want)
		}
	}
}

func TestCentipointsUsesFloorDivision(t *testing.T) {
	// Python's // floors; Go's / truncates toward zero. They differ for
	// negatives, and Length is signed.
	for _, tc := range []struct {
		emu  util.Length
		want int64
	}{
		{254000, 2000},
		{127, 1},
		{126, 0},
		{0, 0},
		{-126, -1},
		{-127, -1},
		{-300, -3},
		{-254000, -2000},
	} {
		if got := tc.emu.Centipoints(); got != tc.want {
			t.Errorf("Length(%d).Centipoints() = %d, want %d", tc.emu, got, tc.want)
		}
	}
}

func TestUnitConversions(t *testing.T) {
	l := util.Inches(1)
	if got := l.Inches(); got != 1.0 {
		t.Errorf("Inches() = %v, want 1.0", got)
	}
	if got := l.Emu(); got != 914400 {
		t.Errorf("Emu() = %v, want 914400", got)
	}
	if got := l.Pt(); got != 72.0 {
		t.Errorf("Pt() = %v, want 72.0", got)
	}
	if got := l.Cm(); got != 2.54 {
		t.Errorf("Cm() = %v, want 2.54", got)
	}
	if got := l.Mm(); got != 25.4 {
		t.Errorf("Mm() = %v, want 25.4", got)
	}
	if got := l.Centipoints(); got != 7200 {
		t.Errorf("Centipoints() = %v, want 7200", got)
	}
}
