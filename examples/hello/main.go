// Command hello builds a small presentation demonstrating the main features of
// go-pptx: slides from layouts, text, shapes, a picture, a table and a chart.
package main

import (
	"fmt"
	"log"

	pptx "github.com/bigweeble/go-pptx"
	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/util"
)

func main() {
	if err := run("example.pptx"); err != nil {
		log.Fatal(err)
	}
	fmt.Println("wrote example.pptx")
}

func run(path string) error {
	prs, err := pptx.New()
	if err != nil {
		return err
	}
	layouts, err := prs.SlideLayouts()
	if err != nil {
		return err
	}

	if err := addTitleSlide(prs, layouts); err != nil {
		return err
	}
	if err := addShapesSlide(prs, layouts); err != nil {
		return err
	}
	if err := addTableSlide(prs, layouts); err != nil {
		return err
	}
	if err := addChartSlide(prs, layouts); err != nil {
		return err
	}

	cp := prs.CoreProperties()
	cp.SetTitle("go-pptx example")
	cp.SetAuthor("go-pptx")

	return prs.Save(path)
}

// addTitleSlide uses the title layout and fills its placeholders.
func addTitleSlide(prs *pptx.Presentation, layouts *pptx.SlideLayouts) error {
	layout, err := layouts.At(0) // "Title Slide"
	if err != nil {
		return err
	}
	slide, err := prs.Slides().Add(layout)
	if err != nil {
		return err
	}

	if title, ok := slide.Shapes().Title().(*pptx.Shape_); ok {
		title.SetText("go-pptx")
	}
	// The subtitle is the placeholder with idx 1 on this layout.
	if sub, err := slide.Placeholders().Get(1); err == nil {
		if sp, ok := sub.(*pptx.Shape_); ok {
			sp.SetText("A Go port of python-pptx")
		}
	}

	notes, err := slide.NotesSlide()
	if err != nil {
		return err
	}
	notes.NotesTextFrame().SetText("Speaker notes go here.")
	return nil
}

// addShapesSlide demonstrates auto shapes, text formatting and a connector.
func addShapesSlide(prs *pptx.Presentation, layouts *pptx.SlideLayouts) error {
	blank, err := layouts.At(6)
	if err != nil {
		return err
	}
	slide, err := prs.Slides().Add(blank)
	if err != nil {
		return err
	}

	heading := slide.Shapes().AddTextbox(
		util.Inches(0.5), util.Inches(0.4), util.Inches(9), util.Inches(0.8))
	heading.SetText("Shapes and formatting")
	headingFont := heading.TextFrame().Paragraphs().At(0).Runs().At(0).Font()
	headingFont.SetSize(util.Pt(32))
	headingFont.SetBold(true)

	box, err := slide.Shapes().AddShape(enum.MSO_SHAPE_ROUNDED_RECTANGLE,
		util.Inches(1), util.Inches(2), util.Inches(3), util.Inches(1.5))
	if err != nil {
		return err
	}
	box.SetText("Rounded")
	fill := box.Fill()
	fill.Solid()
	color, err := fill.ForeColor()
	if err != nil {
		return err
	}
	color.SetRGB(pptx.NewRGBColor(0x2E, 0x74, 0xB5))

	oval, err := slide.Shapes().AddShape(enum.MSO_SHAPE_OVAL,
		util.Inches(6), util.Inches(2), util.Inches(3), util.Inches(1.5))
	if err != nil {
		return err
	}
	oval.SetText("Oval")
	ovalFill := oval.Fill()
	ovalFill.Solid()
	ovalColor, err := ovalFill.ForeColor()
	if err != nil {
		return err
	}
	if err := ovalColor.SetThemeColor(enum.MSO_THEME_COLOR_ACCENT_2); err != nil {
		return err
	}

	conn, err := slide.Shapes().AddConnector(enum.MSO_CONNECTOR_STRAIGHT,
		util.Inches(4), util.Inches(2.75), util.Inches(6), util.Inches(2.75))
	if err != nil {
		return err
	}
	conn.Line().SetWidth(util.Pt(2.25))

	return nil
}

// addTableSlide builds a small table.
func addTableSlide(prs *pptx.Presentation, layouts *pptx.SlideLayouts) error {
	blank, err := layouts.At(6)
	if err != nil {
		return err
	}
	slide, err := prs.Slides().Add(blank)
	if err != nil {
		return err
	}

	frame, err := slide.Shapes().AddTable(4, 3,
		util.Inches(1), util.Inches(1.5), util.Inches(8), util.Inches(3))
	if err != nil {
		return err
	}
	table, err := frame.Table()
	if err != nil {
		return err
	}

	rows := [][]string{
		{"Region", "Q1", "Q2"},
		{"East", "19.2", "22.3"},
		{"West", "21.4", "28.6"},
		{"Midwest", "16.7", "15.2"},
	}
	for r, row := range rows {
		for c, text := range row {
			cell, err := table.Cell(r, c)
			if err != nil {
				return err
			}
			cell.SetText(text)
		}
	}
	return nil
}

// addChartSlide builds a clustered column chart.
func addChartSlide(prs *pptx.Presentation, layouts *pptx.SlideLayouts) error {
	blank, err := layouts.At(6)
	if err != nil {
		return err
	}
	slide, err := prs.Slides().Add(blank)
	if err != nil {
		return err
	}

	data := pptx.NewChartData()
	data.AddCategory("East")
	data.AddCategory("West")
	data.AddCategory("Midwest")
	data.AddSeriesFloats("Q1", []float64{19.2, 21.4, 16.7})
	data.AddSeriesFloats("Q2", []float64{22.3, 28.6, 15.2})

	frame, err := slide.Shapes().AddChart(enum.XL_CHART_TYPE_COLUMN_CLUSTERED,
		util.Inches(1), util.Inches(1), util.Inches(8), util.Inches(5), data)
	if err != nil {
		return err
	}
	chart, err := frame.Chart()
	if err != nil {
		return err
	}
	if err := chart.SetTitle("Quarterly Revenue"); err != nil {
		return err
	}
	return chart.SetLegendPosition(enum.XL_LEGEND_POSITION_BOTTOM)
}
