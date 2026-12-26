package pptx_test

import (
	"fmt"
	"path/filepath"
	"strconv"
	"strings"
	"testing"

	pptx "github.com/bigweeble/go-pptx"
	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/util"
)

// newChartFor builds a slide with one chart of the given type.
func newChartFor(t *testing.T, ct enum.XL_CHART_TYPE) (*pptx.Presentation, *pptx.Chart) {
	t.Helper()
	prs, slide := newChartSlide(t)
	frame, err := slide.Shapes().AddChart(ct,
		0, 0, util.Inches(6), util.Inches(4), sampleChartData())
	if err != nil {
		t.Fatalf("AddChart: %v", err)
	}
	chart, err := frame.Chart()
	if err != nil {
		t.Fatalf("Chart: %v", err)
	}
	return prs, chart
}

func f64(v float64) *float64 { return &v }

// TestAxisDefaultsMatchPythonPptx checks the values read from an untouched
// chart, which is where the defaults hide.
//
// Several of these defaults are counter-intuitive — an axis with no `c:delete`
// element reports as not visible, and a missing tick-mark element reports CROSS
// rather than nothing — so they are compared against the reference rather than
// asserted from the schema.
func TestAxisDefaultsMatchPythonPptx(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, chart := newChartFor(t, enum.XL_CHART_TYPE_COLUMN_CLUSTERED)

	cat, err := chart.CategoryAxis()
	if err != nil {
		t.Fatalf("CategoryAxis: %v", err)
	}
	val, err := chart.ValueAxis()
	if err != nil {
		t.Fatalf("ValueAxis: %v", err)
	}

	path := filepath.Join(t.TempDir(), "defaults.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
chart = Presentation(sys.argv[1]).slides[0].shapes[0].chart
c, v = chart.category_axis, chart.value_axis
print("|".join(str(x) for x in (
    c.visible, c.has_major_gridlines, c.has_minor_gridlines, c.has_title,
    c.major_tick_mark, c.minor_tick_mark, c.tick_label_position,
    c.maximum_scale, c.minimum_scale, c.reverse_order,
    c.category_type, c.tick_labels.offset, c.tick_labels.number_format_is_linked,
    v.visible, v.has_major_gridlines, v.major_unit, v.minor_unit, v.crosses)))
`, path)

	catType, err := cat.CategoryType()
	if err != nil {
		t.Fatalf("CategoryType: %v", err)
	}
	crosses, err := val.Crosses()
	if err != nil {
		t.Fatalf("Crosses: %v", err)
	}

	want := joinPy(
		cat.Visible(), cat.HasMajorGridlines(), cat.HasMinorGridlines(), cat.HasTitle(),
		cat.MajorTickMark(), cat.MinorTickMark(), cat.TickLabelPosition(),
		cat.MaximumScale(), cat.MinimumScale(), cat.ReverseOrder(),
		catType, cat.TickLabels().Offset(), cat.TickLabels().NumberFormatIsLinked(),
		val.Visible(), val.HasMajorGridlines(), val.MajorUnit(), val.MinorUnit(), crosses,
	)

	if got != want {
		t.Errorf("axis defaults differ from python-pptx:\n  go:     %s\n  python: %s", want, got)
	}
}

// TestAxisSettersReadBackByPython writes every axis setting from Go and has
// python-pptx read them back out of the saved file.
func TestAxisSettersReadBackByPython(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, chart := newChartFor(t, enum.XL_CHART_TYPE_COLUMN_CLUSTERED)

	cat, err := chart.CategoryAxis()
	if err != nil {
		t.Fatalf("CategoryAxis: %v", err)
	}
	val, err := chart.ValueAxis()
	if err != nil {
		t.Fatalf("ValueAxis: %v", err)
	}

	cat.SetVisible(true)
	cat.SetHasMajorGridlines(true)
	cat.SetHasMinorGridlines(true)
	cat.SetReverseOrder(true)
	if err := cat.SetMajorTickMark(enum.XL_TICK_MARK_OUTSIDE); err != nil {
		t.Fatalf("SetMajorTickMark: %v", err)
	}
	if err := cat.SetMinorTickMark(enum.XL_TICK_MARK_NONE); err != nil {
		t.Fatalf("SetMinorTickMark: %v", err)
	}
	if err := cat.SetTickLabelPosition(enum.XL_TICK_LABEL_POSITION_LOW); err != nil {
		t.Fatalf("SetTickLabelPosition: %v", err)
	}
	if err := cat.TickLabels().SetOffset(250); err != nil {
		t.Fatalf("SetOffset: %v", err)
	}
	cat.AxisTitle().TextFrame().SetText("Quarter")

	val.SetVisible(true)
	val.SetMaximumScale(f64(500))
	val.SetMinimumScale(f64(-100))
	if err := val.SetMajorUnit(f64(100)); err != nil {
		t.Fatalf("SetMajorUnit: %v", err)
	}
	if err := val.SetMinorUnit(f64(25)); err != nil {
		t.Fatalf("SetMinorUnit: %v", err)
	}
	val.TickLabels().SetNumberFormat(`#,##0.00`)
	val.AxisTitle().TextFrame().SetText("Revenue")

	path := filepath.Join(t.TempDir(), "axes.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
chart = Presentation(sys.argv[1]).slides[0].shapes[0].chart
c, v = chart.category_axis, chart.value_axis
print("|".join(str(x) for x in (
    c.visible, c.has_major_gridlines, c.has_minor_gridlines, c.reverse_order,
    c.major_tick_mark, c.minor_tick_mark, c.tick_label_position,
    c.tick_labels.offset, c.axis_title.text_frame.text,
    v.visible, v.maximum_scale, v.minimum_scale, v.major_unit, v.minor_unit,
    v.tick_labels.number_format, v.tick_labels.number_format_is_linked,
    v.axis_title.text_frame.text)))
`, path)

	want := "True|True|True|True|OUTSIDE (3)|NONE (-4142)|LOW (-4134)|250|Quarter|" +
		"True|500.0|-100.0|100.0|25.0|#,##0.00|False|Revenue"

	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestAxisSettingsSurviveGoRoundTrip writes the settings, saves, reopens with
// this library and reads them back, checking the reader and writer agree.
func TestAxisSettingsSurviveGoRoundTrip(t *testing.T) {
	prs, chart := newChartFor(t, enum.XL_CHART_TYPE_COLUMN_CLUSTERED)

	val, err := chart.ValueAxis()
	if err != nil {
		t.Fatalf("ValueAxis: %v", err)
	}
	val.SetVisible(true)
	val.SetMaximumScale(f64(12.5))
	val.SetMinimumScale(f64(-2.5))
	val.SetReverseOrder(true)
	if err := val.SetMajorUnit(f64(2.5)); err != nil {
		t.Fatalf("SetMajorUnit: %v", err)
	}
	if err := val.SetCrossesAt(f64(3)); err != nil {
		t.Fatalf("SetCrossesAt: %v", err)
	}

	path := filepath.Join(t.TempDir(), "roundtrip.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	reopened, err := pptx.Open(path)
	if err != nil {
		t.Fatalf("Open: %v", err)
	}
	slide := reopened.Slides().At(0)
	frame, ok := slide.Shapes().At(0).(*pptx.GraphicFrame)
	if !ok {
		t.Fatalf("shape 0 is %T, want *pptx.GraphicFrame", slide.Shapes().At(0))
	}
	chart2, err := frame.Chart()
	if err != nil {
		t.Fatalf("Chart: %v", err)
	}
	val2, err := chart2.ValueAxis()
	if err != nil {
		t.Fatalf("ValueAxis after reopen: %v", err)
	}

	if !val2.Visible() {
		t.Error("Visible did not survive the round trip")
	}
	if !val2.ReverseOrder() {
		t.Error("ReverseOrder did not survive the round trip")
	}
	if got := val2.MaximumScale(); got == nil || *got != 12.5 {
		t.Errorf("MaximumScale = %v, want 12.5", deref(got))
	}
	if got := val2.MinimumScale(); got == nil || *got != -2.5 {
		t.Errorf("MinimumScale = %v, want -2.5", deref(got))
	}
	if got := val2.MajorUnit(); got == nil || *got != 2.5 {
		t.Errorf("MajorUnit = %v, want 2.5", deref(got))
	}
	got, err := val2.CrossesAt()
	if err != nil {
		t.Fatalf("CrossesAt: %v", err)
	}
	if got == nil || *got != 3 {
		t.Errorf("CrossesAt = %v, want 3", deref(got))
	}
}

// TestAxisNilClearsSetting checks that assigning nil restores the automatic
// behaviour, rather than leaving the previous value in place.
func TestAxisNilClearsSetting(t *testing.T) {
	_, chart := newChartFor(t, enum.XL_CHART_TYPE_COLUMN_CLUSTERED)
	val, err := chart.ValueAxis()
	if err != nil {
		t.Fatalf("ValueAxis: %v", err)
	}

	val.SetMaximumScale(f64(10))
	val.SetMaximumScale(nil)
	if got := val.MaximumScale(); got != nil {
		t.Errorf("MaximumScale = %v after clearing, want nil", *got)
	}

	if err := val.SetMajorUnit(f64(5)); err != nil {
		t.Fatal(err)
	}
	if err := val.SetMajorUnit(nil); err != nil {
		t.Fatal(err)
	}
	if got := val.MajorUnit(); got != nil {
		t.Errorf("MajorUnit = %v after clearing, want nil", *got)
	}

	// Turning gridlines back off must remove the element, not leave an empty
	// one that PowerPoint would still draw.
	val.SetHasMajorGridlines(true)
	val.SetHasMajorGridlines(false)
	if val.HasMajorGridlines() {
		t.Error("major gridlines still present after being removed")
	}
}

// TestAxisRejectsInvalidValues checks the guards on values the schema bounds.
func TestAxisRejectsInvalidValues(t *testing.T) {
	_, chart := newChartFor(t, enum.XL_CHART_TYPE_COLUMN_CLUSTERED)
	val, err := chart.ValueAxis()
	if err != nil {
		t.Fatalf("ValueAxis: %v", err)
	}
	cat, err := chart.CategoryAxis()
	if err != nil {
		t.Fatalf("CategoryAxis: %v", err)
	}

	// A major unit must be positive; zero would make PowerPoint hang or
	// reject the file.
	if err := val.SetMajorUnit(f64(0)); err == nil {
		t.Error("SetMajorUnit(0) should be rejected")
	}
	if err := val.SetMinorUnit(f64(-1)); err == nil {
		t.Error("SetMinorUnit(-1) should be rejected")
	}
	// Label offset is bounded 0..1000 by the schema.
	if err := cat.TickLabels().SetOffset(2000); err == nil {
		t.Error("SetOffset(2000) should be rejected")
	}
	// A value axis has no label offset element at all.
	if err := val.TickLabels().SetOffset(100); err == nil {
		t.Error("SetOffset on a value axis should be rejected")
	}
}

// TestXyChartCategoryAxisIsValueAxis pins the fallback in Chart.CategoryAxis.
//
// An XY chart has two value axes and no category axis, and python-pptx returns
// the first value axis from category_axis rather than raising. Getting this
// wrong would make the horizontal axis of every scatter chart unreachable.
func TestXyChartCategoryAxisIsValueAxis(t *testing.T) {
	_, chart := newChartFor(t, enum.XL_CHART_TYPE_XY_SCATTER)

	cat, err := chart.CategoryAxis()
	if err != nil {
		t.Fatalf("CategoryAxis on an XY chart: %v", err)
	}
	if _, err := cat.CategoryType(); err == nil {
		t.Error("CategoryType should report an error for a value axis")
	}
	asValue, ok := cat.AsValueAxis()
	if !ok {
		t.Fatal("the category axis of an XY chart should be a value axis")
	}
	if err := asValue.SetMajorUnit(f64(5)); err != nil {
		t.Fatalf("SetMajorUnit on the horizontal value axis: %v", err)
	}

	// The two axes must be distinct elements, or settings on one would leak
	// into the other.
	val, err := chart.ValueAxis()
	if err != nil {
		t.Fatalf("ValueAxis: %v", err)
	}
	if val.Element() == cat.Element() {
		t.Error("value axis and category axis resolved to the same element")
	}
}

// TestPieChartHasNoAxes checks the error path, since a pie chart genuinely has
// no axes and callers need a clear signal rather than a panic.
func TestPieChartHasNoAxes(t *testing.T) {
	_, chart := newChartFor(t, enum.XL_CHART_TYPE_PIE)

	if _, err := chart.CategoryAxis(); err == nil {
		t.Error("a pie chart should report no category axis")
	}
	if _, err := chart.ValueAxis(); err == nil {
		t.Error("a pie chart should report no value axis")
	}
}

// TestAxisChildOrderAcceptedByPython checks that children land in schema order.
//
// The axis children must appear in a fixed sequence, and writing them in the
// order a caller happens to use would produce a file PowerPoint rejects. Adding
// them in a deliberately awkward order and having python-pptx read every value
// back is the cheapest check that insertion respects the schema.
func TestAxisChildOrderAcceptedByPython(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, chart := newChartFor(t, enum.XL_CHART_TYPE_COLUMN_CLUSTERED)
	val, err := chart.ValueAxis()
	if err != nil {
		t.Fatalf("ValueAxis: %v", err)
	}

	// Deliberately reverse-ordered relative to the schema sequence.
	if err := val.SetMinorUnit(f64(1)); err != nil {
		t.Fatal(err)
	}
	if err := val.SetMajorUnit(f64(5)); err != nil {
		t.Fatal(err)
	}
	if err := val.SetCrossesAt(f64(2)); err != nil {
		t.Fatal(err)
	}
	val.Format().Line().Fill().Solid()
	if err := val.SetTickLabelPosition(enum.XL_TICK_LABEL_POSITION_HIGH); err != nil {
		t.Fatal(err)
	}
	if err := val.SetMinorTickMark(enum.XL_TICK_MARK_INSIDE); err != nil {
		t.Fatal(err)
	}
	if err := val.SetMajorTickMark(enum.XL_TICK_MARK_OUTSIDE); err != nil {
		t.Fatal(err)
	}
	val.SetHasMajorGridlines(true)
	val.SetVisible(true)
	val.SetMaximumScale(f64(50))

	path := filepath.Join(t.TempDir(), "ordered.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
chart = Presentation(sys.argv[1]).slides[0].shapes[0].chart
v = chart.value_axis
# Read the element order back so a misplaced child is visible as such.
tags = [c.tag.split("}")[1] for c in v._element]
print("%s;%s;%s" % (
    ",".join(tags),
    "|".join(str(x) for x in (v.visible, v.maximum_scale, v.major_unit,
                              v.minor_unit, v.major_tick_mark,
                              v.minor_tick_mark, v.tick_label_position,
                              v.has_major_gridlines)),
    v.crosses_at))
`, path)

	// Only the children actually set appear, each in its schema position. Note
	// what is NOT here: c:crossesAt. The crossing point belongs to the axis
	// that crosses this one, so SetCrossesAt writes it onto the category axis —
	// the reference does the same, via _cross_xAx. python-pptx nonetheless
	// reads it back through the value axis, which is the check that this port
	// put it on the same element the reference would look at.
	wantOrder := "axId,scaling,delete,axPos,majorGridlines," +
		"majorTickMark,minorTickMark,tickLblPos,spPr,crossAx,crosses," +
		"majorUnit,minorUnit"
	wantValues := "True|50.0|5.0|1.0|OUTSIDE (3)|INSIDE (2)|HIGH (-4127)|True"
	wantCrossesAt := "2.0"

	want := wantOrder + ";" + wantValues + ";" + wantCrossesAt
	if got != want {
		t.Errorf("axis children or values wrong:\n  got:  %s\n  want: %s", got, want)
	}
}

// The helpers below render Go values the way Python's str() renders the
// equivalent, so a default read from this library can be compared against one
// read from python-pptx without hand-writing the expected string. Doing it this
// way means the test states "these agree" rather than restating constants that
// would need updating alongside the reference.

// deref renders a *float64 for an error message.
func deref(p *float64) any {
	if p == nil {
		return "nil"
	}
	return *p
}

// pyFloat formats a float as Python's str() does, which always shows a decimal
// point: 500 renders as "500.0", not "500".
func pyFloat(v float64) string {
	s := strconv.FormatFloat(v, 'g', -1, 64)
	if !strings.ContainsAny(s, ".eE") {
		s += ".0"
	}
	return s
}

// pyStr renders one value Python-style.
func pyStr(v any) string {
	switch x := v.(type) {
	case bool:
		if x {
			return "True"
		}
		return "False"
	case *float64:
		if x == nil {
			return "None"
		}
		return pyFloat(*x)
	case float64:
		return pyFloat(x)
	case int:
		return strconv.Itoa(x)
	case string:
		return x
	case fmt.Stringer:
		// Our enum String() already matches Python's "NAME (value)" form.
		return x.String()
	}
	return fmt.Sprint(v)
}

// joinPy renders values Python-style and joins them with "|", matching the
// separator the Python side prints.
func joinPy(vals ...any) string {
	parts := make([]string, len(vals))
	for i, v := range vals {
		parts[i] = pyStr(v)
	}
	return strings.Join(parts, "|")
}
