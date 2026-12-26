package pptx_test

import (
	"path/filepath"
	"testing"

	pptx "github.com/bigweeble/go-pptx"
	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/internal/pyexec"
)

func intp(v int) *int { return &v }

// onlyPlot returns the chart's single plot, failing if there is not exactly one.
func onlyPlot(t *testing.T, chart *pptx.Chart) *pptx.Plot {
	t.Helper()
	plots := chart.Plots()
	if len(plots) != 1 {
		t.Fatalf("chart has %d plots, want 1", len(plots))
	}
	return plots[0]
}

// TestPlotDefaultsMatchPythonPptx compares the untouched values, where the
// defaults live.
//
// Two of these are inverted from what the element suggests: an absent
// c:varyColors reads as true, and an absent c:invertIfNegative also reads as
// true, so they are compared against the reference rather than assumed.
func TestPlotDefaultsMatchPythonPptx(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, chart := newChartFor(t, enum.XL_CHART_TYPE_COLUMN_CLUSTERED)
	plot := onlyPlot(t, chart)
	bar, ok := plot.AsBarPlot()
	if !ok {
		t.Fatal("a column chart's plot should be a bar plot")
	}

	path := filepath.Join(t.TempDir(), "plotdefaults.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
chart = Presentation(sys.argv[1]).slides[0].shapes[0].chart
p = chart.plots[0]
s = p.series[0]
print("|".join(str(x) for x in (
    len(chart.plots), p.has_data_labels, p.vary_by_categories,
    p.gap_width, p.overlap, s.invert_if_negative)))
`, path)

	want := joinPy(
		len(chart.Plots()), plot.HasDataLabels(), plot.VaryByCategories(),
		bar.GapWidth(), bar.Overlap(), plot.Series().At(0).InvertIfNegative(),
	)

	if got != want {
		t.Errorf("plot defaults differ from python-pptx:\n  go:     %s\n  python: %s", want, got)
	}
}

// TestPlotAndLabelSettersReadBackByPython writes every plot, data-label and
// series setting from Go and has python-pptx read them back.
func TestPlotAndLabelSettersReadBackByPython(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, chart := newChartFor(t, enum.XL_CHART_TYPE_COLUMN_CLUSTERED)
	plot := onlyPlot(t, chart)
	bar, _ := plot.AsBarPlot()

	if err := bar.SetGapWidth(75); err != nil {
		t.Fatalf("SetGapWidth: %v", err)
	}
	if err := bar.SetOverlap(-25); err != nil {
		t.Fatalf("SetOverlap: %v", err)
	}
	plot.SetVaryByCategories(false)
	plot.SetHasDataLabels(true)

	labels, err := plot.DataLabels()
	if err != nil {
		t.Fatalf("DataLabels: %v", err)
	}
	labels.SetShowValue(true)
	labels.SetShowCategoryName(true)
	labels.SetShowSeriesName(false)
	labels.SetShowLegendKey(true)
	labels.SetNumberFormat("0.0%")
	pos := enum.XL_DATA_LABEL_POSITION_INSIDE_END
	if err := labels.SetPosition(&pos); err != nil {
		t.Fatalf("SetPosition: %v", err)
	}
	labels.Font().SetBold(true)

	series := plot.Series().At(0)
	series.SetInvertIfNegative(false)

	path := filepath.Join(t.TempDir(), "plots.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
chart = Presentation(sys.argv[1]).slides[0].shapes[0].chart
p = chart.plots[0]
d = p.data_labels
print("|".join(str(x) for x in (
    p.gap_width, p.overlap, p.vary_by_categories, p.has_data_labels,
    d.show_value, d.show_category_name, d.show_series_name, d.show_legend_key,
    d.number_format, d.number_format_is_linked, d.position, d.font.bold,
    p.series[0].invert_if_negative)))
`, path)

	want := "75|-25|False|True|True|True|False|True|0.0%|False|INSIDE_END (3)|True|False"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestLineSeriesMarkerAndSmoothReadBackByPython covers the settings that only
// line and XY charts have.
func TestLineSeriesMarkerAndSmoothReadBackByPython(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, chart := newChartFor(t, enum.XL_CHART_TYPE_LINE_MARKERS)
	plot := onlyPlot(t, chart)
	series := plot.Series().At(0)

	series.SetSmooth(true)
	style := enum.XL_MARKER_STYLE_DIAMOND
	if err := series.Marker().SetStyle(&style); err != nil {
		t.Fatalf("SetStyle: %v", err)
	}
	if err := series.Marker().SetSize(intp(12)); err != nil {
		t.Fatalf("SetSize: %v", err)
	}

	path := filepath.Join(t.TempDir(), "line.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
s = Presentation(sys.argv[1]).slides[0].shapes[0].chart.plots[0].series[0]
print("%s|%s|%s" % (s.smooth, s.marker.style, s.marker.size))
`, path)

	want := "True|DIAMOND (2)|12"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestBubblePlotScaleReadBackByPython covers the bubble-only setting.
func TestBubblePlotScaleReadBackByPython(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, chart := newChartFor(t, enum.XL_CHART_TYPE_BUBBLE)
	plot := onlyPlot(t, chart)
	bubble, ok := plot.AsBubblePlot()
	if !ok {
		t.Fatal("a bubble chart's plot should be a bubble plot")
	}
	if got := bubble.BubbleScale(); got != 100 {
		t.Errorf("default BubbleScale = %d, want 100", got)
	}
	if err := bubble.SetBubbleScale(intp(200)); err != nil {
		t.Fatalf("SetBubbleScale: %v", err)
	}

	path := filepath.Join(t.TempDir(), "bubble.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
print(Presentation(sys.argv[1]).slides[0].shapes[0].chart.plots[0].bubble_scale)
`, path)

	if got != "200" {
		t.Errorf("bubble scale read back as %q, want \"200\"", got)
	}
}

// TestPlotTypeMismatchIsReported checks that the type guards actually guard,
// rather than silently writing an element the chart type has no place for.
func TestPlotTypeMismatchIsReported(t *testing.T) {
	_, chart := newChartFor(t, enum.XL_CHART_TYPE_LINE)
	plot := onlyPlot(t, chart)

	if _, ok := plot.AsBarPlot(); ok {
		t.Error("a line chart's plot should not be a bar plot")
	}
	if _, ok := plot.AsBubblePlot(); ok {
		t.Error("a line chart's plot should not be a bubble plot")
	}
}

// TestDataLabelsRequireEnabling pins the reference's behaviour of refusing to
// hand out data labels that do not exist yet.
func TestDataLabelsRequireEnabling(t *testing.T) {
	_, chart := newChartFor(t, enum.XL_CHART_TYPE_COLUMN_CLUSTERED)
	plot := onlyPlot(t, chart)

	if _, err := plot.DataLabels(); err == nil {
		t.Error("DataLabels should report an error before SetHasDataLabels(true)")
	}
	plot.SetHasDataLabels(true)
	if _, err := plot.DataLabels(); err != nil {
		t.Errorf("DataLabels after enabling: %v", err)
	}

	// Removing them must take the element away, not leave one with everything
	// switched off — python-pptx reports has_data_labels from presence alone.
	plot.SetHasDataLabels(false)
	if plot.HasDataLabels() {
		t.Error("data labels still reported after being removed")
	}
	if _, err := plot.DataLabels(); err == nil {
		t.Error("DataLabels should report an error again after removal")
	}
}

// TestPlotRejectsOutOfRangeValues checks the schema bounds are enforced.
func TestPlotRejectsOutOfRangeValues(t *testing.T) {
	_, chart := newChartFor(t, enum.XL_CHART_TYPE_COLUMN_CLUSTERED)
	bar, _ := onlyPlot(t, chart).AsBarPlot()

	if err := bar.SetGapWidth(600); err == nil {
		t.Error("SetGapWidth(600) should be rejected, the schema allows 0..500")
	}
	if err := bar.SetOverlap(150); err == nil {
		t.Error("SetOverlap(150) should be rejected, the schema allows -100..100")
	}

	_, chart2 := newChartFor(t, enum.XL_CHART_TYPE_BUBBLE)
	bubble, _ := onlyPlot(t, chart2).AsBubblePlot()
	if err := bubble.SetBubbleScale(intp(400)); err == nil {
		t.Error("SetBubbleScale(400) should be rejected, the schema allows 0..300")
	}

	_, chart3 := newChartFor(t, enum.XL_CHART_TYPE_LINE_MARKERS)
	marker := onlyPlot(t, chart3).Series().At(0).Marker()
	if err := marker.SetSize(intp(1)); err == nil {
		t.Error("SetSize(1) should be rejected, the schema allows 2..72")
	}
}

// TestSeriesDataLabelsOverridePlot checks a series can carry its own labels
// independently of the plot's, since that is how a single series is singled
// out.
func TestSeriesDataLabelsOverridePlot(t *testing.T) {
	_, chart := newChartFor(t, enum.XL_CHART_TYPE_COLUMN_CLUSTERED)
	plot := onlyPlot(t, chart)
	series := plot.Series().At(0)

	if series.HasDataLabels() {
		t.Error("a new series should have no data labels of its own")
	}
	series.SetHasDataLabels(true)
	if !series.HasDataLabels() {
		t.Fatal("series should have data labels after enabling")
	}
	// The plot must be unaffected: enabling labels on one series should not
	// turn them on for every series in the plot.
	if plot.HasDataLabels() {
		t.Error("enabling series data labels also enabled the plot's")
	}

	labels, err := series.DataLabels()
	if err != nil {
		t.Fatalf("series DataLabels: %v", err)
	}
	labels.SetShowSeriesName(true)
	if !labels.ShowSeriesName() {
		t.Error("ShowSeriesName did not stick")
	}
}
