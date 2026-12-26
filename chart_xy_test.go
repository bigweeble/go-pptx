package pptx_test

import (
	"path/filepath"
	"testing"

	pptx "github.com/bigweeble/go-pptx"
	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/util"
)

// An XY chart has no categories: each point carries its own X value, so two
// points may share an X and the order given is the order plotted. A bubble
// chart adds a third value scaling each marker. Building either from category
// data — the only option this library used to offer — cannot express a repeated
// X, and gives every bubble the same size.

// TestXyChartDataReadBackByPython builds a scatter chart from explicit points.
func TestXyChartDataReadBackByPython(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, slide := newChartSlide(t)

	d := pptx.NewChartData()
	// Two points share x=1.0, which category-derived X values cannot express.
	d.AddXYSeries("Alpha", []pptx.XYPoint{
		{X: 1.0, Y: 10.0}, {X: 1.0, Y: 20.0}, {X: 3.5, Y: 15.0},
	})
	d.AddXYSeries("Beta", []pptx.XYPoint{
		{X: 2.0, Y: 5.0}, {X: 4.0, Y: 25.0},
	})

	frame, err := slide.Shapes().AddChart(enum.XL_CHART_TYPE_XY_SCATTER_LINES,
		0, 0, util.Inches(6), util.Inches(4), d)
	if err != nil {
		t.Fatalf("AddChart: %v", err)
	}
	if _, err := frame.Chart(); err != nil {
		t.Fatal(err)
	}

	path := filepath.Join(t.TempDir(), "xy.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatal(err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
plot = Presentation(sys.argv[1]).slides[0].shapes[0].chart.plots[0]
out = []
for s in plot.series:
    xs = [v for v in s.iter_values()]
    out.append("%s:%s" % (s.name, ",".join("%g" % v for v in xs)))
print(" | ".join(out))
`, path)

	// iter_values yields the Y values of each series.
	want := "Alpha:10,20,15 | Beta:5,25"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestXyChartXValuesReachTheFile checks the X values themselves, since a chart
// with correct Y values and wrong X values still plots wrongly.
func TestXyChartXValuesReachTheFile(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, slide := newChartSlide(t)
	d := pptx.NewChartData()
	d.AddXYSeries("Alpha", []pptx.XYPoint{
		{X: 1.0, Y: 10.0}, {X: 1.0, Y: 20.0}, {X: 3.5, Y: 15.0},
	})
	if _, err := slide.Shapes().AddChart(enum.XL_CHART_TYPE_XY_SCATTER,
		0, 0, util.Inches(6), util.Inches(4), d); err != nil {
		t.Fatal(err)
	}

	path := filepath.Join(t.TempDir(), "xyvals.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatal(err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
ser = Presentation(sys.argv[1]).slides[0].shapes[0].chart.plots[0].series[0]
ns = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
xs = [pt.find(ns+"v").text for pt in ser._element.find(ns+"xVal").iter(ns+"pt")]
ys = [pt.find(ns+"v").text for pt in ser._element.find(ns+"yVal").iter(ns+"pt")]
xref = ser._element.find(ns+"xVal").find(ns+"numRef").find(ns+"f").text
print("%s|%s|%s" % (",".join(xs), ",".join(ys), xref))
`, path)

	// The X reference points at column A of this series' own table, which is
	// the layout XyWorkbookWriter uses.
	want := "1,1,3.5|10,20,15|Sheet1!$A$2:$A$4"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestBubbleChartSizesReachTheFile checks the third dimension survives.
func TestBubbleChartSizesReachTheFile(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, slide := newChartSlide(t)
	d := pptx.NewChartData()
	d.AddBubbleSeries("Sizes", []pptx.BubblePoint{
		{X: 1, Y: 2, Size: 30}, {X: 2, Y: 4, Size: 60}, {X: 3, Y: 6, Size: 90},
	})
	if _, err := slide.Shapes().AddChart(enum.XL_CHART_TYPE_BUBBLE,
		0, 0, util.Inches(6), util.Inches(4), d); err != nil {
		t.Fatal(err)
	}

	path := filepath.Join(t.TempDir(), "bubble.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatal(err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
ser = Presentation(sys.argv[1]).slides[0].shapes[0].chart.plots[0].series[0]
ns = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
sizes = ser._element.find(ns+"bubbleSize")
vals = [pt.find(ns+"v").text for pt in sizes.iter(ns+"pt")]
ref = sizes.find(ns+"numRef").find(ns+"f").text
print("%s|%s" % (",".join(vals), ref))
`, path)

	want := "30,60,90|Sheet1!$C$2:$C$4"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestXyWorkbookMatchesPythonLayout compares the embedded worksheet against the
// one python-pptx writes, since the chart XML references cells by address and a
// different layout would point at the wrong numbers.
func TestXyWorkbookMatchesPythonLayout(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, slide := newChartSlide(t)
	d := pptx.NewChartData()
	d.AddXYSeries("Alpha", []pptx.XYPoint{{X: 1, Y: 10}, {X: 2, Y: 20}})
	d.AddXYSeries("Beta", []pptx.XYPoint{{X: 3, Y: 30}, {X: 4, Y: 40}, {X: 5, Y: 50}})
	if _, err := slide.Shapes().AddChart(enum.XL_CHART_TYPE_XY_SCATTER,
		0, 0, util.Inches(6), util.Inches(4), d); err != nil {
		t.Fatal(err)
	}

	path := filepath.Join(t.TempDir(), "xywb.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatal(err)
	}

	got := pyexec.RunArgs(t, `
import sys, io
from pptx import Presentation
from openpyxl import load_workbook

chart = Presentation(sys.argv[1]).slides[0].shapes[0].chart
wb = load_workbook(io.BytesIO(chart.part.chart_workbook.xlsx_part.blob))
ws = wb.active
rows = []
for row in ws.iter_rows(values_only=True):
    rows.append(",".join("" if c is None else str(c) for c in row))
print(";".join(rows))
`, path)

	want := pyexec.Run(t, `
from pptx.chart.data import XyChartData
import io
from openpyxl import load_workbook

d = XyChartData()
a = d.add_series("Alpha"); a.add_data_point(1, 10); a.add_data_point(2, 20)
b = d.add_series("Beta")
b.add_data_point(3, 30); b.add_data_point(4, 40); b.add_data_point(5, 50)
wb = load_workbook(io.BytesIO(d.xlsx_blob))
ws = wb.active
rows = []
for row in ws.iter_rows(values_only=True):
    rows.append(",".join("" if c is None else str(c) for c in row))
print(";".join(rows))
`)

	if got != want {
		t.Errorf("XY worksheet layout differs from python-pptx:\n  go:     %s\n  python: %s",
			got, want)
	}
}

// TestXyDataRejectsMixedSeries checks the guard against half-XY data, which
// would otherwise produce a chart whose series disagree about where their X
// values come from.
func TestXyDataRejectsMixedSeries(t *testing.T) {
	_, slide := newChartSlide(t)

	d := pptx.NewChartData()
	d.AddCategory("A")
	d.AddSeriesFloats("Categorical", []float64{1})
	d.AddXYSeries("Scatter", []pptx.XYPoint{{X: 1, Y: 2}})

	if _, err := slide.Shapes().AddChart(enum.XL_CHART_TYPE_XY_SCATTER,
		0, 0, util.Inches(6), util.Inches(4), d); err == nil {
		t.Error("mixing category and XY series should be rejected")
	}
}

// TestChartLinksItsEmbeddedWorkbook pins a bug this file's other tests
// uncovered.
//
// The workbook part was being added and related to the chart, but the chart XML
// carried no `c:externalData`, which is how PowerPoint actually finds it. The
// package looked complete and "Edit Data" opened an empty sheet. python-pptx
// writes `<c:externalData r:id="..."><c:autoUpdate val="0"/></c:externalData>`,
// and the relationship alone is not a substitute.
func TestChartLinksItsEmbeddedWorkbook(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, slide := newChartSlide(t)
	if _, err := slide.Shapes().AddChart(enum.XL_CHART_TYPE_COLUMN_CLUSTERED,
		0, 0, util.Inches(6), util.Inches(4), sampleChartData()); err != nil {
		t.Fatal(err)
	}

	path := filepath.Join(t.TempDir(), "extdata.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatal(err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
chart = Presentation(sys.argv[1]).slides[0].shapes[0].chart
part = chart.part.chart_workbook.xlsx_part
ns = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
ext = chart._chartSpace.find(ns+"externalData")
auto = None if ext is None else ext.find(ns+"autoUpdate").get("val")
print("%s|%s|%s" % (
    part is not None,
    part.content_type if part is not None else "none",
    auto))
`, path)

	want := "True|application/vnd.openxmlformats-officedocument.spreadsheetml.sheet|0"
	if got != want {
		t.Errorf("python-pptx could not reach the embedded workbook:\n  got:  %s\n  want: %s",
			got, want)
	}
}
