package util_test

import (
	"strconv"
	"strings"
	"testing"

	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/util"
)

// TestConstructorParity compares every constructor against python-pptx across
// positive, negative, zero and fractional inputs.
func TestConstructorParity(t *testing.T) {
	inputs := []float64{0, 1, 1.5, 0.7, 0.0625, 0.125, 0.3125, 2.54, 25.4, 33.3333,
		-1, -1.5, -0.7, -0.0625, -0.125, -33.3333}

	var args []string
	for _, v := range inputs {
		args = append(args, strconv.FormatFloat(v, 'g', -1, 64))
	}
	script := `
from pptx.util import Inches, Cm, Mm, Pt
vals = [` + strings.Join(args, ", ") + `]
out = []
for v in vals:
    out += [int(Inches(v)), int(Cm(v)), int(Mm(v)), int(Pt(v))]
print(",".join(str(x) for x in out))
`
	want := strings.Split(pyexec.Run(t, script), ",")

	var got []string
	for _, v := range inputs {
		got = append(got,
			strconv.FormatInt(int64(util.Inches(v)), 10),
			strconv.FormatInt(int64(util.Cm(v)), 10),
			strconv.FormatInt(int64(util.Mm(v)), 10),
			strconv.FormatInt(int64(util.Pt(v)), 10),
		)
	}

	if len(got) != len(want) {
		t.Fatalf("got %d values, python produced %d", len(got), len(want))
	}
	names := []string{"Inches", "Cm", "Mm", "Pt"}
	for i := range got {
		if got[i] != want[i] {
			t.Errorf("%s(%v) = %s, python-pptx = %s",
				names[i%4], inputs[i/4], got[i], want[i])
		}
	}
}

// TestCentipointsParity pins the floor-vs-truncate divergence against Python.
func TestCentipointsParity(t *testing.T) {
	emus := []int64{254000, 12700, 127, 126, 1, 0, -1, -126, -127, -300, -12700, -254000}

	var args []string
	for _, v := range emus {
		args = append(args, strconv.FormatInt(v, 10))
	}
	script := `
from pptx.util import Emu
vals = [` + strings.Join(args, ", ") + `]
print(",".join(str(Emu(v).centipoints) for v in vals))
`
	want := strings.Split(pyexec.Run(t, script), ",")

	for i, emu := range emus {
		got := strconv.FormatInt(util.Length(emu).Centipoints(), 10)
		if got != want[i] {
			t.Errorf("Length(%d).Centipoints() = %s, python-pptx = %s", emu, got, want[i])
		}
	}
}
