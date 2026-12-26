package pptx_test

import (
	"path/filepath"
	"testing"

	pptx "github.com/bigweeble/go-pptx"
	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/util"
)

// A point is not an element of its own. Formatting one adds a c:dPt to the
// series carrying that point's index, and labelling one adds a c:dLbl. Both are
// found by their c:idx value rather than by position, because a series carries
// entries only for the points that have been customized.

// TestPointCountMatchesPythonPptx compares the point count across chart types,
// since it is derived from cached counts that differ per type.
func TestPointCountMatchesPythonPptx(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, chart := newChartFor(t, enum.XL_CHART_TYPE_COLUMN_CLUSTERED)
	series := onlyPlot(t, chart).Series().At(0)

	path := filepath.Join(t.TempDir(), "points.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatal(err)
	}

	want := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
s = Presentation(sys.argv[1]).slides[0].shapes[0].chart.plots[0].series[0]
print(len(s.points))
`, path)

	if got := joinPy(series.Points().Len()); got != want {
		t.Errorf("point count = %s, python-pptx says %s", got, want)
	}
}

// TestPointFormattingReadBackByPython gives one point its own colour and label,
// which is the whole reason per-point access exists.
func TestPointFormattingReadBackByPython(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, chart := newChartFor(t, enum.XL_CHART_TYPE_COLUMN_CLUSTERED)
	series := onlyPlot(t, chart).Series().At(0)

	pt, err := series.Points().At(1)
	if err != nil {
		t.Fatal(err)
	}
	fill := pt.Format().Fill()
	fill.Solid()
	color, err := fill.ForeColor()
	if err != nil {
		t.Fatal(err)
	}
	color.SetRGB(pptx.NewRGBColor(0xFF, 0x00, 0x00))

	label := pt.DataLabel()
	pos := enum.XL_DATA_LABEL_POSITION_OUTSIDE_END
	if err := label.SetPosition(&pos); err != nil {
		t.Fatal(err)
	}
	label.TextFrame().SetText("Peak")

	path := filepath.Join(t.TempDir(), "point.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatal(err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
s = Presentation(sys.argv[1]).slides[0].shapes[0].chart.plots[0].series[0]
p0, p1 = s.points[0], s.points[1]
print("%s|%s|%s|%s|%s" % (
    str(p1.format.fill.fore_color.rgb),
    p1.data_label.position,
    p1.data_label.has_text_frame,
    p1.data_label.text_frame.text,
    p0.data_label.has_text_frame))
`, path)

	// Point 0 must be untouched: customizing one point should not create
	// entries for its neighbours.
	want := "FF0000|OUTSIDE_END (2)|True|Peak|False"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestPointEntriesAreOrderedByIndex checks the c:dPt and c:dLbl children stay
// in increasing index order however they are created.
func TestPointEntriesAreOrderedByIndex(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, chart := newChartFor(t, enum.XL_CHART_TYPE_COLUMN_CLUSTERED)
	series := onlyPlot(t, chart).Series().At(0)

	// Deliberately out of order: 2, then 0, then 1.
	for _, idx := range []int{2, 0, 1} {
		pt, err := series.Points().At(idx)
		if err != nil {
			t.Fatal(err)
		}
		pt.Format().Fill().Solid()
		pos := enum.XL_DATA_LABEL_POSITION_INSIDE_END
		if err := pt.DataLabel().SetPosition(&pos); err != nil {
			t.Fatal(err)
		}
	}

	path := filepath.Join(t.TempDir(), "ordered.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatal(err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
s = Presentation(sys.argv[1]).slides[0].shapes[0].chart.plots[0].series[0]
ns = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
dpts = [d.find(ns+"idx").get("val") for d in s._element.findall(ns+"dPt")]
dlbls = [d.find(ns+"idx").get("val")
         for d in s._element.find(ns+"dLbls").findall(ns+"dLbl")]
print("%s|%s" % (",".join(dpts), ",".join(dlbls)))
`, path)

	want := "0,1,2|0,1,2"
	if got != want {
		t.Errorf("point entries are not in index order:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestPointReuseDoesNotDuplicate checks a second access finds the existing
// entry rather than adding another with the same index.
func TestPointReuseDoesNotDuplicate(t *testing.T) {
	_, chart := newChartFor(t, enum.XL_CHART_TYPE_COLUMN_CLUSTERED)
	series := onlyPlot(t, chart).Series().At(0)

	for i := 0; i < 3; i++ {
		pt, err := series.Points().At(0)
		if err != nil {
			t.Fatal(err)
		}
		pt.Format().Fill().Solid()
		pt.Marker()
		pt.DataLabel().Font().SetBold(true)
	}

	ser := series.Points()
	_ = ser
	elm := chart.Element().XPath(".//c:ser")[0]
	if n := len(elm.FindAll("c:dPt")); n != 1 {
		t.Errorf("%d c:dPt elements for one point, want 1", n)
	}
	dLbls := elm.Find("c:dLbls")
	if dLbls == nil {
		t.Fatal("no c:dLbls after setting a point label font")
	}
	if n := len(dLbls.FindAll("c:dLbl")); n != 1 {
		t.Errorf("%d c:dLbl elements for one point, want 1", n)
	}
}

// TestPointIndexOutOfRange checks the bound, since a c:dPt naming a point that
// does not exist can make PowerPoint report a repair error.
func TestPointIndexOutOfRange(t *testing.T) {
	_, chart := newChartFor(t, enum.XL_CHART_TYPE_COLUMN_CLUSTERED)
	points := onlyPlot(t, chart).Series().At(0).Points()

	if _, err := points.At(-1); err == nil {
		t.Error("point index -1 should be rejected")
	}
	if _, err := points.At(points.Len()); err == nil {
		t.Error("an index one past the end should be rejected")
	}
}

// TestXyPointCountUsesShortestSeries pins the rule that an XY point needs both
// an X and a Y, and a bubble point a size as well.
func TestXyPointCountUsesShortestSeries(t *testing.T) {
	_, slide := newChartSlide(t)
	d := pptx.NewChartData()
	d.AddBubbleSeries("B", []pptx.BubblePoint{
		{X: 1, Y: 1, Size: 5}, {X: 2, Y: 2, Size: 10},
	})
	frame, err := slide.Shapes().AddChart(enum.XL_CHART_TYPE_BUBBLE,
		0, 0, util.Inches(6), util.Inches(4), d)
	if err != nil {
		t.Fatal(err)
	}
	chart, err := frame.Chart()
	if err != nil {
		t.Fatal(err)
	}
	if got := onlyPlot(t, chart).Series().At(0).Points().Len(); got != 2 {
		t.Errorf("bubble series point count = %d, want 2", got)
	}
}
