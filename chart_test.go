package pptx_test

import (
	"path/filepath"
	"testing"

	pptx "github.com/bigweeble/go-pptx"
	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/util"
)

// sampleChartData returns simple two-series category data.
func sampleChartData() *pptx.ChartData {
	d := pptx.NewChartData()
	d.AddCategory("East")
	d.AddCategory("West")
	d.AddCategory("Midwest")
	d.AddSeriesFloats("Q1", []float64{19.2, 21.4, 16.7})
	d.AddSeriesFloats("Q2", []float64{22.3, 28.6, 15.2})
	return d
}

// newChartSlide returns a presentation with one blank slide.
func newChartSlide(t *testing.T) (*pptx.Presentation, *pptx.Slide) {
	t.Helper()
	prs, err := pptx.New()
	if err != nil {
		t.Fatalf("New: %v", err)
	}
	layouts, _ := prs.SlideLayouts()
	blank, _ := layouts.At(6)
	slide, err := prs.Slides().Add(blank)
	if err != nil {
		t.Fatalf("Add slide: %v", err)
	}
	return prs, slide
}

// TestAddChart builds a clustered column chart and inspects the object model.
func TestAddChart(t *testing.T) {
	_, slide := newChartSlide(t)

	frame, err := slide.Shapes().AddChart(enum.XL_CHART_TYPE_COLUMN_CLUSTERED,
		util.Inches(1), util.Inches(1), util.Inches(6), util.Inches(4), sampleChartData())
	if err != nil {
		t.Fatalf("AddChart: %v", err)
	}
	if !frame.HasChart() {
		t.Fatal("graphic frame does not report a chart")
	}
	if frame.ShapeType() != enum.MSO_SHAPE_TYPE_CHART {
		t.Errorf("shape type = %v, want CHART", frame.ShapeType())
	}

	chart, err := frame.Chart()
	if err != nil {
		t.Fatalf("Chart: %v", err)
	}
	if got := chart.SeriesCount(); got != 2 {
		t.Errorf("chart has %d series, want 2", got)
	}
	ct, err := chart.ChartType()
	if err != nil {
		t.Fatalf("ChartType: %v", err)
	}
	if ct != enum.XL_CHART_TYPE_COLUMN_CLUSTERED {
		t.Errorf("chart type = %v, want COLUMN_CLUSTERED", ct)
	}

	cats := chart.Categories()
	want := []string{"East", "West", "Midwest"}
	if len(cats) != len(want) {
		t.Fatalf("categories = %v, want %v", cats, want)
	}
	for i := range want {
		if cats[i] != want[i] {
			t.Errorf("category %d = %q, want %q", i, cats[i], want[i])
		}
	}
}

// TestChartReadBackByPython is the parity gate: python-pptx must read the chart
// go-pptx wrote, with matching type, series names and values.
func TestChartReadBackByPython(t *testing.T) {
	prs, slide := newChartSlide(t)

	_, err := slide.Shapes().AddChart(enum.XL_CHART_TYPE_COLUMN_CLUSTERED,
		util.Inches(1), util.Inches(1), util.Inches(6), util.Inches(4), sampleChartData())
	if err != nil {
		t.Fatalf("AddChart: %v", err)
	}

	path := filepath.Join(t.TempDir(), "chart.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
prs = Presentation(sys.argv[1])
frame = prs.slides[0].shapes[0]
chart = frame.chart
plot = chart.plots[0]
sers = []
for s in chart.series:
    sers.append("%s=%s" % (s.name, ",".join(str(v) for v in s.values)))
print("|".join([
    str(frame.shape_type),
    str(chart.chart_type),
    ",".join(plot.categories),
    ";".join(sers),
]))
`, path)

	want := "CHART (3)|COLUMN_CLUSTERED (51)|East,West,Midwest|Q1=19.2,21.4,16.7;Q2=22.3,28.6,15.2"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestChartTypesRoundTrip checks each supported chart type is written such that
// python-pptx identifies it as the same type.
func TestChartTypesRoundTrip(t *testing.T) {
	types := []struct {
		t    enum.XL_CHART_TYPE
		name string
	}{
		{enum.XL_CHART_TYPE_COLUMN_CLUSTERED, "COLUMN_CLUSTERED (51)"},
		{enum.XL_CHART_TYPE_COLUMN_STACKED, "COLUMN_STACKED (52)"},
		{enum.XL_CHART_TYPE_BAR_CLUSTERED, "BAR_CLUSTERED (57)"},
		{enum.XL_CHART_TYPE_BAR_STACKED, "BAR_STACKED (58)"},
		{enum.XL_CHART_TYPE_LINE, "LINE (4)"},
		{enum.XL_CHART_TYPE_LINE_MARKERS, "LINE_MARKERS (65)"},
		{enum.XL_CHART_TYPE_PIE, "PIE (5)"},
		{enum.XL_CHART_TYPE_DOUGHNUT, "DOUGHNUT (-4120)"},
		{enum.XL_CHART_TYPE_AREA, "AREA (1)"},
		{enum.XL_CHART_TYPE_AREA_STACKED, "AREA_STACKED (76)"},
		{enum.XL_CHART_TYPE_RADAR, "RADAR (-4151)"},
		{enum.XL_CHART_TYPE_RADAR_MARKERS, "RADAR_MARKERS (81)"},
	}

	for _, tc := range types {
		t.Run(tc.name, func(t *testing.T) {
			prs, slide := newChartSlide(t)
			if _, err := slide.Shapes().AddChart(tc.t,
				util.Inches(1), util.Inches(1), util.Inches(6), util.Inches(4),
				sampleChartData()); err != nil {
				t.Fatalf("AddChart: %v", err)
			}

			path := filepath.Join(t.TempDir(), "c.pptx")
			if err := prs.Save(path); err != nil {
				t.Fatalf("Save: %v", err)
			}

			got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
chart = Presentation(sys.argv[1]).slides[0].shapes[0].chart
print(str(chart.chart_type))
`, path)

			if got != tc.name {
				t.Errorf("python-pptx reports chart type %q, want %q", got, tc.name)
			}
		})
	}
}

// TestChartTitleAndLegend exercises the title and legend API.
func TestChartTitleAndLegend(t *testing.T) {
	prs, slide := newChartSlide(t)
	frame, _ := slide.Shapes().AddChart(enum.XL_CHART_TYPE_COLUMN_CLUSTERED,
		0, 0, util.Inches(6), util.Inches(4), sampleChartData())
	chart, _ := frame.Chart()

	if chart.HasTitle() {
		t.Error("new chart should have no title")
	}
	if err := chart.SetTitle("Quarterly Revenue"); err != nil {
		t.Fatalf("SetTitle: %v", err)
	}
	if !chart.HasTitle() {
		t.Error("chart should have a title after SetTitle")
	}
	if got := chart.Title(); got != "Quarterly Revenue" {
		t.Errorf("title = %q, want %q", got, "Quarterly Revenue")
	}

	if err := chart.SetLegendPosition(enum.XL_LEGEND_POSITION_BOTTOM); err != nil {
		t.Fatalf("SetLegendPosition: %v", err)
	}
	if !chart.HasLegend() {
		t.Error("chart should have a legend")
	}

	path := filepath.Join(t.TempDir(), "titled.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
chart = Presentation(sys.argv[1]).slides[0].shapes[0].chart
print("%s|%s|%s" % (
    chart.has_title,
    chart.chart_title.text_frame.text if chart.has_title else "",
    str(chart.legend.position) if chart.has_legend else "none"))
`, path)

	want := "True|Quarterly Revenue|BOTTOM (-4107)"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestChartGapsInData checks that a nil value produces a gap rather than a zero.
func TestChartGapsInData(t *testing.T) {
	prs, slide := newChartSlide(t)

	d := pptx.NewChartData()
	d.AddCategory("A")
	d.AddCategory("B")
	d.AddCategory("C")
	v1, v3 := 10.0, 30.0
	d.AddSeries("S", []*float64{&v1, nil, &v3})

	if _, err := slide.Shapes().AddChart(enum.XL_CHART_TYPE_LINE,
		0, 0, util.Inches(6), util.Inches(4), d); err != nil {
		t.Fatalf("AddChart: %v", err)
	}

	path := filepath.Join(t.TempDir(), "gaps.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
chart = Presentation(sys.argv[1]).slides[0].shapes[0].chart
print(",".join("None" if v is None else str(v) for v in chart.series[0].values))
`, path)

	if got != "10.0,None,30.0" {
		t.Errorf("python-pptx read values %q, want %q", got, "10.0,None,30.0")
	}
}

// TestReplaceChartData rewrites a chart's data in place.
func TestReplaceChartData(t *testing.T) {
	prs, slide := newChartSlide(t)
	frame, _ := slide.Shapes().AddChart(enum.XL_CHART_TYPE_COLUMN_CLUSTERED,
		0, 0, util.Inches(6), util.Inches(4), sampleChartData())
	chart, _ := frame.Chart()

	d := pptx.NewChartData()
	d.AddCategory("North")
	d.AddCategory("South")
	d.AddSeriesFloats("Revised", []float64{5, 7})

	if err := chart.ReplaceData(d); err != nil {
		t.Fatalf("ReplaceData: %v", err)
	}

	path := filepath.Join(t.TempDir(), "replaced.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
chart = Presentation(sys.argv[1]).slides[0].shapes[0].chart
plot = chart.plots[0]
print("%s|%s|%s" % (
    ",".join(plot.categories),
    chart.series[0].name,
    ",".join(str(v) for v in chart.series[0].values)))
`, path)

	want := "North,South|Revised|5.0,7.0"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestUnsupportedChartTypeRejected checks the guard for types with no writer.
func TestUnsupportedChartTypeRejected(t *testing.T) {
	_, slide := newChartSlide(t)
	_, err := slide.Shapes().AddChart(enum.XL_CHART_TYPE_THREE_D_PIE,
		0, 0, util.Inches(4), util.Inches(3), sampleChartData())
	if err == nil {
		t.Error("AddChart accepted an unsupported chart type, want an error")
	}
}
