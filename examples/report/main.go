// Command report builds a three-slide widescreen report with a native,
// editable chart. The figures are made up.
package main

import (
	"fmt"

	pptx "github.com/bigweeble/go-pptx"
	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/util"
)

var (
	in    = util.Inches
	navy  = pptx.NewRGBColor(0x10, 0x24, 0x3E)
	teal  = pptx.NewRGBColor(0x00, 0xA2, 0xB8)
	gray  = pptx.NewRGBColor(0x5B, 0x67, 0x78)
	pale  = pptx.NewRGBColor(0xF1, 0xF5, 0xF9)
	white = pptx.NewRGBColor(0xFF, 0xFF, 0xFF)
)

func main() {
	prs := must(pptx.New())
	prs.SetSlideWidth(in(13.333))
	prs.SetSlideHeight(in(7.5))
	blank := must(must(prs.SlideLayouts()).At(6))

	addCover(must(prs.Slides().Add(blank)))
	addChart(must(prs.Slides().Add(blank)))
	addTable(must(prs.Slides().Add(blank)))

	check(prs.Save("report.pptx"))
	fmt.Println("wrote report.pptx")
}

func addCover(slide *pptx.Slide) {
	paint(slide.Background().Fill(), navy)
	bar := must(slide.Shapes().AddShape(enum.MSO_SHAPE_RECTANGLE, in(0.9), in(2.5), in(0.12), in(2.1)))
	paint(bar.Fill(), teal)
	bar.Line().Fill().Background()
	write(slide, "Q3 Business Review", 1.3, 2.4, 11, 54, true, white)
	write(slide, "Subscriptions overtake services for the first time", 1.3, 3.7, 11, 26, false, teal)
}

func addChart(slide *pptx.Slide) {
	write(slide, "Subscriptions now lead revenue", 0.8, 0.5, 11.7, 36, true, navy)

	data := pptx.NewChartData()
	for _, quarter := range []string{"Q4", "Q1", "Q2", "Q3"} {
		data.AddCategory(quarter)
	}
	data.AddSeriesFloats("Services", []float64{5.1, 5.3, 5.2, 5.4})
	data.AddSeriesFloats("Subscriptions", []float64{2.8, 3.9, 5.0, 6.7})

	frame := must(slide.Shapes().AddChart(enum.XL_CHART_TYPE_COLUMN_CLUSTERED,
		in(0.8), in(1.6), in(11.7), in(5.4), data))
	chart := must(frame.Chart())
	check(chart.SetLegendPosition(enum.XL_LEGEND_POSITION_TOP))
	chart.Font().SetSize(util.Pt(18))
	styleBars(chart)
}

func styleBars(chart *pptx.Chart) {
	colors := []pptx.RGBColor{gray, teal}
	for i, color := range colors {
		series := chart.Series().At(i)
		paint(series.Format().Fill(), color)
		series.SetHasDataLabels(true)
		labels := must(series.DataLabels())
		labels.SetShowValue(true)
		labels.SetNumberFormat("$0.0M")
		labels.SetNumberFormatIsLinked(false)
	}
	axis := must(chart.ValueAxis())
	axis.SetVisible(false)
	axis.SetHasMajorGridlines(false)
}

func addTable(slide *pptx.Slide) {
	write(slide, "Every region grew", 0.8, 0.5, 11.7, 36, true, navy)
	rows := [][]string{
		{"Region", "Q2", "Q3", "Change"},
		{"North America", "$5.6M", "$6.6M", "+18%"},
		{"Europe", "$3.1M", "$3.7M", "+19%"},
		{"Asia Pacific", "$1.5M", "$1.8M", "+20%"},
	}
	frame := must(slide.Shapes().AddTable(len(rows), 4, in(0.8), in(1.7), in(11.7), in(4)))
	table := must(frame.Table())
	for r, row := range rows {
		for c, text := range row {
			cell := must(table.Cell(r, c))
			cell.SetText(text)
			check(cell.SetVerticalAnchor(enum.MSO_VERTICAL_ANCHOR_MIDDLE))
			fill, ink := white, navy
			switch {
			case r == 0:
				fill, ink = navy, white
			case r%2 == 0:
				fill = pale
			}
			if r > 0 && c == 3 {
				ink = teal
			}
			paint(cell.Fill(), fill)
			style(cell.TextFrame(), 22, r == 0 || c == 3, ink)
		}
	}
}

// write adds one line of text. Positions are in inches and size is in points.
func write(slide *pptx.Slide, text string, x, y, width, size float64, bold bool, color pptx.RGBColor) {
	box := slide.Shapes().AddTextbox(in(x), in(y), in(width), in(size/50))
	box.SetText(text)
	style(box.TextFrame(), size, bold, color)
}

func style(frame *pptx.TextFrame, size float64, bold bool, color pptx.RGBColor) {
	font := frame.Paragraphs().At(0).Runs().At(0).Font()
	font.SetSize(util.Pt(size))
	font.SetBold(bold)
	must(font.Color()).SetRGB(color)
}

func paint(fill *pptx.FillFormat, color pptx.RGBColor) {
	fill.Solid()
	must(fill.ForeColor()).SetRGB(color)
}

func must[T any](v T, err error) T {
	check(err)
	return v
}

func check(err error) {
	if err != nil {
		panic(err)
	}
}
