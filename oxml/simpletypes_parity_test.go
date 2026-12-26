package oxml_test

import (
	"strconv"
	"strings"
	"testing"

	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/oxml"
	"github.com/bigweeble/go-pptx/util"
)

// TestPyFloatStrParity pins Go's float formatting to Python's str(float), which
// is what BaseFloatType.convert_to_xml emits. Go's strconv disagrees on
// integral values ("1" vs "1.0") and on the exponent threshold, so every
// float-valued attribute would differ without this.
func TestPyFloatStrParity(t *testing.T) {
	vals := []float64{
		0, 1, -1, 0.5, 1.5, 100, 0.1, 2.5, 12700,
		1e15, 1e16, 1e17, 1e20, 1e21,
		1e-4, 1e-5, 1e-6, 1e-7,
		0.3333333333333333, 3.14159265358979, -2, -0.0001,
	}

	var lits []string
	for _, v := range vals {
		lits = append(lits, strconv.FormatFloat(v, 'g', -1, 64))
	}
	script := `
vals = [` + strings.Join(lits, ", ") + `]
print("\n".join(str(float(v)) for v in vals))
`
	want := strings.Split(pyexec.Run(t, script), "\n")
	if len(want) != len(vals) {
		t.Fatalf("python produced %d lines for %d values", len(want), len(vals))
	}

	for i, v := range vals {
		if got := oxml.PyFloatStrForTest(v); got != want[i] {
			t.Errorf("pyFloatStr(%v) = %q, python str(float) = %q", v, got, want[i])
		}
	}
}

// TestRoundHalfEvenParity pins the tie-breaking rule. Five conversions in
// simpletypes.py use int(round(x)); Go's math.Round is ties-away-from-zero and
// would disagree on every exact .5.
func TestRoundHalfEvenParity(t *testing.T) {
	vals := []float64{0.5, 1.5, 2.5, 3.5, 4.5, -0.5, -1.5, -2.5, -3.5, 0.4, 0.6, -0.4, -0.6}

	var lits []string
	for _, v := range vals {
		lits = append(lits, strconv.FormatFloat(v, 'g', -1, 64))
	}
	want := strings.Split(pyexec.Run(t, `
vals = [`+strings.Join(lits, ", ")+`]
print("\n".join(str(int(round(v))) for v in vals))
`), "\n")

	for i, v := range vals {
		got := strconv.Itoa(int(oxml.RoundHalfEvenForTest(v)))
		if got != want[i] {
			t.Errorf("roundHalfEven(%v) = %s, python int(round(v)) = %s", v, got, want[i])
		}
	}
}

// TestSimpleTypeToXMLParity runs each simple type's ToXML against the same
// conversion in python-pptx.
func TestSimpleTypeToXMLParity(t *testing.T) {
	t.Run("ST_Percentage", func(t *testing.T) {
		vals := []float64{0, 0.42, 1.0, -0.5, 0.000005, 0.123456, -1.0}
		assertFloatToXML(t, "ST_Percentage", vals, func(v float64) string {
			return oxml.ST_Percentage.ToXML(v)
		})
	})

	t.Run("ST_TextSpacingPercentOrPercentString", func(t *testing.T) {
		vals := []float64{0, 1.0, 1.75, 2.5, 0.000005, 131.0}
		assertFloatToXML(t, "ST_TextSpacingPercentOrPercentString", vals, func(v float64) string {
			return oxml.ST_TextSpacingPercentOrPercentString.ToXML(v)
		})
	})

	t.Run("ST_Angle", func(t *testing.T) {
		vals := []float64{0, 42.42, -42.42, 360, 361.5, -720.25, 0.000005}
		assertFloatToXML(t, "ST_Angle", vals, func(v float64) string {
			return oxml.ST_Angle.ToXML(v)
		})
	})

	t.Run("ST_PositiveFixedAngle", func(t *testing.T) {
		vals := []float64{0, 42.42, -42.42, 359.9, -427.42, 720.5}
		assertFloatToXML(t, "ST_PositiveFixedAngle", vals, func(v float64) string {
			return oxml.ST_PositiveFixedAngle.ToXML(v)
		})
	})

	t.Run("ST_TextFontScalePercentOrPercentString", func(t *testing.T) {
		vals := []float64{1.0, 25.0, 62.5, 100.0, 33.333}
		assertFloatToXML(t, "ST_TextFontScalePercentOrPercentString", vals, func(v float64) string {
			return oxml.ST_TextFontScalePercentOrPercentString.ToXML(v)
		})
	})

	t.Run("XsdDouble", func(t *testing.T) {
		vals := []float64{0, 1, 2.5, -3.75, 1e16, 1e-5}
		assertFloatToXML(t, "XsdDouble", vals, func(v float64) string {
			return oxml.XsdDouble.ToXML(v)
		})
	})

	t.Run("XsdBoolean", func(t *testing.T) {
		want := pyexec.Run(t, `
from pptx.oxml.simpletypes import XsdBoolean
print(XsdBoolean.to_xml(True)); print(XsdBoolean.to_xml(False))
`)
		got := oxml.XsdBoolean.ToXML(true) + "\n" + oxml.XsdBoolean.ToXML(false)
		if got != want {
			t.Errorf("XsdBoolean.ToXML = %q, python = %q", got, want)
		}
	})
}

// assertFloatToXML compares a Go ToXML against the same python-pptx simple type.
func assertFloatToXML(t *testing.T, typeName string, vals []float64, toXML func(float64) string) {
	t.Helper()

	var lits []string
	for _, v := range vals {
		lits = append(lits, strconv.FormatFloat(v, 'g', -1, 64))
	}
	want := strings.Split(pyexec.Run(t, `
from pptx.oxml.simpletypes import `+typeName+`
vals = [`+strings.Join(lits, ", ")+`]
print("\n".join(`+typeName+`.convert_to_xml(v) for v in vals))
`), "\n")

	if len(want) != len(vals) {
		t.Fatalf("python produced %d lines for %d values", len(want), len(vals))
	}
	for i, v := range vals {
		if got := toXML(v); got != want[i] {
			t.Errorf("%s.ToXML(%v) = %q, python convert_to_xml = %q", typeName, v, got, want[i])
		}
	}
}

// TestSimpleTypeFromXMLParity checks the read direction for the types whose
// parsing is more than an integer conversion.
func TestSimpleTypeFromXMLParity(t *testing.T) {
	t.Run("ST_Percentage", func(t *testing.T) {
		for _, in := range []string{"42000", "-50000", "0", "42.0%", "12.5%", "100000"} {
			want := pyexec.Run(t, `
from pptx.oxml.simpletypes import ST_Percentage
print(repr(ST_Percentage.convert_from_xml(`+strconv.Quote(in)+`)))
`)
			got := oxml.ST_Percentage.FromXML(in)
			if pyRepr := strconv.FormatFloat(got, 'g', -1, 64); !floatReprEqual(want, got) {
				t.Errorf("ST_Percentage.FromXML(%q) = %v (%s), python = %s", in, got, pyRepr, want)
			}
		}
	})

	t.Run("ST_UniversalMeasure", func(t *testing.T) {
		for _, in := range []string{"1in", "2.5in", "10pt", "25.4mm", "2.54cm", "1pc", "1pi", "0.5in"} {
			want := pyexec.Run(t, `
from pptx.oxml.simpletypes import ST_UniversalMeasure
print(int(ST_UniversalMeasure.convert_from_xml(`+strconv.Quote(in)+`)))
`)
			got := oxml.ST_UniversalMeasure.FromXML(in)
			if strconv.FormatInt(int64(got), 10) != want {
				t.Errorf("ST_UniversalMeasure.FromXML(%q) = %d, python = %s", in, int64(got), want)
			}
		}
	})

	t.Run("ST_Coordinate", func(t *testing.T) {
		for _, in := range []string{"914400", "-914400", "0", "2in", "12.5pt"} {
			want := pyexec.Run(t, `
from pptx.oxml.simpletypes import ST_Coordinate
print(int(ST_Coordinate.convert_from_xml(`+strconv.Quote(in)+`)))
`)
			got := oxml.ST_Coordinate.FromXML(in)
			if strconv.FormatInt(int64(got), 10) != want {
				t.Errorf("ST_Coordinate.FromXML(%q) = %d, python = %s", in, int64(got), want)
			}
		}
	})

	t.Run("ST_Angle", func(t *testing.T) {
		for _, in := range []string{"0", "2545200", "-2545200", "21600000", "60000"} {
			want := pyexec.Run(t, `
from pptx.oxml.simpletypes import ST_Angle
print(repr(ST_Angle.convert_from_xml(`+strconv.Quote(in)+`)))
`)
			got := oxml.ST_Angle.FromXML(in)
			if !floatReprEqual(want, got) {
				t.Errorf("ST_Angle.FromXML(%q) = %v, python = %s", in, got, want)
			}
		}
	})

	t.Run("ST_TextSpacingPoint", func(t *testing.T) {
		for _, in := range []string{"0", "1800", "-1800", "127000"} {
			want := pyexec.Run(t, `
from pptx.oxml.simpletypes import ST_TextSpacingPoint
print(int(ST_TextSpacingPoint.convert_from_xml(`+strconv.Quote(in)+`)))
`)
			got := oxml.ST_TextSpacingPoint.FromXML(in)
			if strconv.FormatInt(int64(got), 10) != want {
				t.Errorf("ST_TextSpacingPoint.FromXML(%q) = %d, python = %s", in, int64(got), want)
			}
		}
	})

	t.Run("ST_TextSpacingPoint round trip", func(t *testing.T) {
		for _, l := range []util.Length{0, util.Centipoints(1800), util.Pt(18)} {
			want := pyexec.Run(t, `
from pptx.oxml.simpletypes import ST_TextSpacingPoint
print(ST_TextSpacingPoint.convert_to_xml(`+strconv.FormatInt(int64(l), 10)+`))
`)
			if got := oxml.ST_TextSpacingPoint.ToXML(l); got != want {
				t.Errorf("ST_TextSpacingPoint.ToXML(%d) = %q, python = %q", int64(l), got, want)
			}
		}
	})
}

// floatReprEqual compares a Python repr of a float against a Go float64.
func floatReprEqual(pyRepr string, got float64) bool {
	want, err := strconv.ParseFloat(strings.TrimSpace(pyRepr), 64)
	if err != nil {
		return false
	}
	return want == got
}
