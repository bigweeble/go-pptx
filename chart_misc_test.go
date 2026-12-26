package pptx_test

import (
	"path/filepath"
	"testing"

	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/util"
)

// TestChartStyleAndFontReadBackByPython covers the chart-level settings.
func TestChartStyleAndFontReadBackByPython(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, chart := newChartFor(t, enum.XL_CHART_TYPE_COLUMN_CLUSTERED)

	if got := chart.ChartStyle(); got != nil {
		t.Errorf("a new chart should have no explicit style, got %d", *got)
	}
	if err := chart.SetChartStyle(intp(42)); err != nil {
		t.Fatal(err)
	}
	chart.Font().SetSize(util.Pt(14))
	chart.Font().SetBold(true)

	path := filepath.Join(t.TempDir(), "style.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatal(err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
chart = Presentation(sys.argv[1]).slides[0].shapes[0].chart
print("%s|%s|%s" % (chart.chart_style, chart.font.size.pt, chart.font.bold))
`, path)

	if got != "42|14.0|True" {
		t.Errorf("python-pptx read back %q, want %q", got, "42|14.0|True")
	}
}

// TestChartStyleRejectsOutOfRange checks the 1..48 bound, which is the range of
// PowerPoint's style gallery.
func TestChartStyleRejectsOutOfRange(t *testing.T) {
	_, chart := newChartFor(t, enum.XL_CHART_TYPE_COLUMN_CLUSTERED)

	if err := chart.SetChartStyle(intp(0)); err == nil {
		t.Error("style 0 should be rejected; the gallery is 1..48")
	}
	if err := chart.SetChartStyle(intp(49)); err == nil {
		t.Error("style 49 should be rejected; the gallery is 1..48")
	}

	if err := chart.SetChartStyle(intp(10)); err != nil {
		t.Fatal(err)
	}
	if err := chart.SetChartStyle(nil); err != nil {
		t.Fatal(err)
	}
	if got := chart.ChartStyle(); got != nil {
		t.Errorf("ChartStyle = %d after clearing, want nil", *got)
	}
}

// TestLegendDetailReadBackByPython covers the legend placement settings.
func TestLegendDetailReadBackByPython(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, chart := newChartFor(t, enum.XL_CHART_TYPE_COLUMN_CLUSTERED)

	if chart.Legend() != nil {
		t.Error("a new chart should have no legend")
	}
	if err := chart.SetLegendPosition(enum.XL_LEGEND_POSITION_RIGHT); err != nil {
		t.Fatal(err)
	}

	legend := chart.Legend()
	if legend == nil {
		t.Fatal("no legend after SetLegendPosition")
	}
	if !legend.IncludeInLayout() {
		t.Error("an absent c:overlay should read as included in layout")
	}
	legend.SetIncludeInLayout(false)
	if err := legend.SetHorzOffset(-0.25); err != nil {
		t.Fatal(err)
	}
	legend.Font().SetSize(util.Pt(10))

	path := filepath.Join(t.TempDir(), "legend.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatal(err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
lg = Presentation(sys.argv[1]).slides[0].shapes[0].chart.legend
print("%s|%s|%s|%s" % (lg.position, lg.include_in_layout, lg.horz_offset, lg.font.size.pt))
`, path)

	want := "RIGHT (-4152)|False|-0.25|10.0"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestLegendOffsetBounds checks the -1.0..1.0 range and that zero clears the
// manual layout rather than pinning the legend at an offset of nothing.
func TestLegendOffsetBounds(t *testing.T) {
	_, chart := newChartFor(t, enum.XL_CHART_TYPE_COLUMN_CLUSTERED)
	if err := chart.SetLegendPosition(enum.XL_LEGEND_POSITION_BOTTOM); err != nil {
		t.Fatal(err)
	}
	legend := chart.Legend()

	if err := legend.SetHorzOffset(1.5); err == nil {
		t.Error("an offset of 1.5 should be rejected; the range is -1.0..1.0")
	}
	if err := legend.SetHorzOffset(-2); err == nil {
		t.Error("an offset of -2 should be rejected")
	}

	if err := legend.SetHorzOffset(0.5); err != nil {
		t.Fatal(err)
	}
	if got := legend.HorzOffset(); got != 0.5 {
		t.Errorf("HorzOffset = %v, want 0.5", got)
	}
	if err := legend.SetHorzOffset(0); err != nil {
		t.Fatal(err)
	}
	if got := legend.HorzOffset(); got != 0 {
		t.Errorf("HorzOffset = %v after clearing, want 0", got)
	}
	if legend.Element().XPathFirst("./c:layout/c:manualLayout") != nil {
		t.Error("a zero offset should remove the manual layout, not write one")
	}
}

// TestChartTitleObjectReadBackByPython covers the object form of the title,
// which reaches formatting the string form cannot.
func TestChartTitleObjectReadBackByPython(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, chart := newChartFor(t, enum.XL_CHART_TYPE_COLUMN_CLUSTERED)

	if chart.HasTitle() {
		t.Error("a new chart should have no title")
	}
	title, err := chart.ChartTitle()
	if err != nil {
		t.Fatal(err)
	}
	title.TextFrame().SetText("Revenue by Quarter")
	title.Format().Line().Fill().Solid()

	if !chart.HasTitle() {
		t.Error("chart should have a title after ChartTitle()")
	}

	path := filepath.Join(t.TempDir(), "charttitle.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatal(err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
chart = Presentation(sys.argv[1]).slides[0].shapes[0].chart
print("%s|%s|%s" % (
    chart.has_title,
    chart.chart_title.text_frame.text,
    chart.chart_title.has_text_frame))
`, path)

	want := "True|Revenue by Quarter|True"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}
