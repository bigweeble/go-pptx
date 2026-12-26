package pptx

import (
	"fmt"
	"iter"
	"strconv"
	"strings"

	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/opc"
	"github.com/bigweeble/go-pptx/oxml"
	"github.com/bigweeble/go-pptx/util"
)

// Ported from pptx/chart/chart.py and pptx/parts/chart.py.

// graphicDataURIChart marks a graphic frame's content as a chart.
const graphicDataURIChart = "http://schemas.openxmlformats.org/drawingml/2006/chart"

// ChartPart is a /ppt/charts/chartN.xml part together with its embedded
// workbook.
type ChartPart struct {
	part *opc.Part
	pkg  *Package
}

// Part returns the underlying package part.
func (c *ChartPart) Part() *opc.Part { return c.part }

// Chart returns the chart object for this part.
func (c *ChartPart) Chart() *Chart {
	return &Chart{chartSpace: c.part.Element, part: c}
}

// newChartPart creates a chart part and its embedded data workbook.
//
// The workbook is a separate part related from the chart by the package
// relationship type; PowerPoint opens it when the user chooses "Edit Data".
func newChartPart(pkg *Package, chartType enum.XL_CHART_TYPE, data *ChartData) (*ChartPart, error) {
	xml, err := chartXML(chartType, data)
	if err != nil {
		return nil, err
	}
	root, err := parseChartXML(xml)
	if err != nil {
		return nil, err
	}

	partname := pkg.pkg.NextPartname("/ppt/charts/chart%d.xml")
	part := opc.NewXmlPart(partname, opc.CT_DML_CHART, root, pkg.pkg)
	pkg.pkg.AddPart(part)

	blob, err := data.XlsxBlob()
	if err != nil {
		return nil, err
	}
	xlsxPartname := pkg.pkg.NextPartname("/ppt/embeddings/Microsoft_Excel_Sheet%d.xlsx")
	xlsxPart := opc.NewPart(xlsxPartname, opc.CT_SML_SHEET, blob, pkg.pkg)
	pkg.pkg.AddPart(xlsxPart)

	// The relationship alone is not enough: PowerPoint finds the workbook
	// through `c:externalData` in the chart XML, and without it "Edit Data"
	// opens an empty sheet even though the part is present in the package.
	rID := part.RelateTo(xlsxPart, opc.RT_PACKAGE)
	setChartExternalData(root, rID)

	return &ChartPart{part: part, pkg: pkg}, nil
}

// setChartExternalData points the chart at its embedded workbook.
//
// `c:externalData` is the last child of `c:chartSpace` bar the print settings
// and user shapes, so it is inserted before those rather than appended. The
// autoUpdate flag is written explicitly, matching what python-pptx produces.
func setChartExternalData(chartSpace *oxml.Element, rID string) {
	externalData := chartSpace.GetOrAdd("c:externalData",
		"c:printSettings", "c:userShapes", "c:extLst")
	externalData.SetAttr("r:id", rID)
	externalData.GetOrAdd("c:autoUpdate").SetAttr("val", "0")
}

// Chart is a chart within a graphic frame.
type Chart struct {
	chartSpace *oxml.Element
	part       *ChartPart
}

// Element returns the `c:chartSpace` root element.
func (c *Chart) Element() *oxml.Element { return c.chartSpace }

// ChartType reports the chart's type, inferred from its plot element.
//
// Ported from the PlotTypeInspector logic: the plot element plus its grouping
// and marker settings identify the type, because the chart XML records no type
// of its own.
func (c *Chart) ChartType() (enum.XL_CHART_TYPE, error) {
	plot := c.plotElement()
	if plot == nil {
		return 0, &exc.ValueError{Msg: "chart has no plot element"}
	}
	return chartTypeOfPlot(plot)
}

// chartTypeOfPlot identifies a plot element's chart type.
//
// Split out from Chart.ChartType so a Plot can report its own type: a chart
// with a secondary axis holds two plots of different types, and asking the
// chart would answer for the first one only.
func chartTypeOfPlot(plot *oxml.Element) (enum.XL_CHART_TYPE, error) {
	grouping := ""
	if g := plot.Find("c:grouping"); g != nil {
		grouping, _ = g.Get("val")
	}
	barDir := ""
	if d := plot.Find("c:barDir"); d != nil {
		barDir, _ = d.Get("val")
	}
	hasMarker := false
	for _, sym := range plot.XPath(".//c:marker/c:symbol") {
		if v, ok := sym.Get("val"); ok && v != "none" {
			hasMarker = true
			break
		}
	}

	for chartType, spec := range chartSpecs {
		if spec.plotTag != plot.Tag {
			continue
		}
		if spec.grouping != grouping || spec.barDir != barDir {
			continue
		}
		// Marker presence separates e.g. LINE from LINE_MARKERS, which are
		// otherwise identical.
		if spec.marker != "" {
			wantMarker := spec.marker != "none"
			if wantMarker != hasMarker {
				continue
			}
		}
		return chartType, nil
	}
	return 0, &exc.ValueError{Msg: fmt.Sprintf(
		"could not determine chart type from plot element %s", plot.Tag)}
}

// plotElement returns the chart's plot element, or nil.
func (c *Chart) plotElement() *oxml.Element {
	plotArea := c.chartSpace.XPathFirst("./c:chart/c:plotArea")
	if plotArea == nil {
		return nil
	}
	for _, child := range plotArea.Children {
		if child.Kind != oxml.NodeElement {
			continue
		}
		if _, ok := plotTagFamilies[child.Tag]; ok {
			return child
		}
	}
	return nil
}

// plotTagFamilies is the set of plot element tags a chart may contain.
var plotTagFamilies = map[string]bool{
	"c:barChart": true, "c:lineChart": true, "c:pieChart": true,
	"c:doughnutChart": true, "c:areaChart": true, "c:radarChart": true,
	"c:scatterChart": true, "c:bubbleChart": true,
}

// SeriesCount returns the number of series in the chart.
func (c *Chart) SeriesCount() int { return len(c.chartSpace.XPath(".//c:ser")) }

// Series returns the chart's series.
func (c *Chart) Series() *ChartSeriesCollection {
	return &ChartSeriesCollection{chartSpace: c.chartSpace}
}

// Categories returns the chart's category labels, read from the first series'
// cached values. See Plot.Categories for multi-level and blank labels.
func (c *Chart) Categories() []string {
	return categoryLabels(c.chartSpace.XPathFirst("./c:chart/c:plotArea//c:ser[1]/c:cat"))
}

// HasTitle reports whether the chart shows a title.
func (c *Chart) HasTitle() bool {
	return c.chartSpace.XPathFirst("./c:chart/c:title") != nil
}

// SetTitle sets the chart's title text.
func (c *Chart) SetTitle(text string) error {
	chart := c.chartSpace.XPathFirst("./c:chart")
	if chart == nil {
		return &exc.InvalidXmlError{Msg: "chart space has no c:chart element"}
	}
	chart.RemoveAll("c:title")

	// c:title must precede c:autoTitleDeleted, and autoTitleDeleted must be 0
	// or PowerPoint hides the title it was just given.
	title := chart.InsertElementBefore(oxml.NewElement("c:title"),
		"c:autoTitleDeleted", "c:plotArea")

	tx := title.AddChild("c:tx")
	rich := tx.AddChild("c:rich")
	rich.Append(oxml.NewElement("a:bodyPr"))
	rich.Append(oxml.NewElement("a:lstStyle"))
	p := rich.AddChild("a:p")
	r := p.AddChild("a:r")
	t := r.AddChild("a:t")
	t.Text = text
	title.AddChild("c:overlay").SetAttr("val", "0")

	if atd := chart.Find("c:autoTitleDeleted"); atd != nil {
		atd.SetAttr("val", "0")
	}
	return nil
}

// Title returns the chart's title text, "" when it has none.
func (c *Chart) Title() string {
	return strings.Join(c.chartSpace.XPathStrings("./c:chart/c:title//a:t/text()"), "")
}

// HasLegend reports whether the chart shows a legend.
func (c *Chart) HasLegend() bool {
	return c.chartSpace.XPathFirst("./c:chart/c:legend") != nil
}

// SetHasLegend adds or removes the chart's legend.
func (c *Chart) SetHasLegend(v bool) error {
	chart := c.chartSpace.XPathFirst("./c:chart")
	if chart == nil {
		return &exc.InvalidXmlError{Msg: "chart space has no c:chart element"}
	}
	if !v {
		chart.RemoveAll("c:legend")
		return nil
	}
	if chart.Find("c:legend") != nil {
		return nil
	}
	// c:legend follows c:plotArea and precedes c:plotVisOnly.
	legend := chart.InsertElementBefore(oxml.NewElement("c:legend"),
		"c:plotVisOnly", "c:dispBlanksAs")
	// Only c:legendPos is written. python-pptx adds nothing else here, and a
	// c:overlay would make include_in_layout read False where the reference
	// reads True — an absent overlay means the legend may sit inside the plot
	// area, which is the schema's default rather than this port's choice.
	legend.AddChild("c:legendPos").SetAttr("val", "r")
	return nil
}

// LegendPosition returns where the legend sits, or nil when there is none.
func (c *Chart) LegendPosition() *enum.XL_LEGEND_POSITION {
	pos := c.chartSpace.XPathFirst("./c:chart/c:legend/c:legendPos")
	if pos == nil {
		return nil
	}
	v, ok := pos.Get("val")
	if !ok {
		return nil
	}
	p, err := enum.XL_LEGEND_POSITION_FromXML(v)
	if err != nil {
		return nil
	}
	return &p
}

// SetLegendPosition sets where the legend sits, adding one if needed.
func (c *Chart) SetLegendPosition(v enum.XL_LEGEND_POSITION) error {
	if err := c.SetHasLegend(true); err != nil {
		return err
	}
	s, err := v.ToXML()
	if err != nil {
		return err
	}
	legend := c.chartSpace.XPathFirst("./c:chart/c:legend")
	legend.GetOrAdd("c:legendPos", "c:layout", "c:overlay").SetAttr("val", s)
	return nil
}

// ReplaceData rewrites the chart's data, both its cached values and the
// embedded workbook.
func (c *Chart) ReplaceData(data *ChartData) error {
	chartType, err := c.ChartType()
	if err != nil {
		return err
	}
	xml, err := chartXML(chartType, data)
	if err != nil {
		return err
	}
	newRoot, err := parseChartXML(xml)
	if err != nil {
		return err
	}

	// Swap the plot area's contents rather than the whole chart space, so any
	// title, legend or formatting the caller applied survives the replacement.
	oldPlotArea := c.chartSpace.XPathFirst("./c:chart/c:plotArea")
	newPlotArea := newRoot.XPathFirst("./c:chart/c:plotArea")
	if oldPlotArea == nil || newPlotArea == nil {
		return &exc.InvalidXmlError{Msg: "chart has no plot area"}
	}

	parent := oldPlotArea.Parent
	parent.Remove(oldPlotArea)
	parent.InsertElementBefore(newPlotArea, "c:legend", "c:plotVisOnly", "c:dispBlanksAs")

	blob, err := data.XlsxBlob()
	if err != nil {
		return err
	}
	xlsxPart, err := c.part.part.PartRelatedBy(opc.RT_PACKAGE)
	if err != nil {
		return err
	}
	xlsxPart.Blob_ = blob
	return nil
}

// ChartSeriesCollection is a chart's series.
type ChartSeriesCollection struct{ chartSpace *oxml.Element }

// Len returns the number of series.
func (s *ChartSeriesCollection) Len() int { return len(s.chartSpace.XPath(".//c:ser")) }

// At returns the series at index i.
func (s *ChartSeriesCollection) At(i int) *ChartSeries {
	sers := s.chartSpace.XPath(".//c:ser")
	if i < 0 || i >= len(sers) {
		panic(fmt.Sprintf("pptx: series index %d out of range [0, %d)", i, len(sers)))
	}
	return &ChartSeries{ser: sers[i]}
}

// All iterates the series in order.
func (s *ChartSeriesCollection) All() iter.Seq[*ChartSeries] {
	return func(yield func(*ChartSeries) bool) {
		for _, ser := range s.chartSpace.XPath(".//c:ser") {
			if !yield(&ChartSeries{ser: ser}) {
				return
			}
		}
	}
}

// ChartSeries is one series in a chart.
type ChartSeries struct{ ser *oxml.Element }

// Name returns the series name from its cached value.
func (s *ChartSeries) Name() string {
	return strings.Join(s.ser.XPathStrings("./c:tx//c:pt/c:v/text()"), "")
}

// Values returns the series' cached numeric values.
//
// A gap in the data has no c:pt element, so the returned slice is shorter than
// c:ptCount reports; python-pptx behaves the same way.
func (s *ChartSeries) Values() []float64 {
	var out []float64
	for _, v := range s.ser.XPathStrings("./c:val//c:pt/c:v/text()") {
		f, err := strconv.ParseFloat(v, 64)
		if err != nil {
			continue
		}
		out = append(out, f)
	}
	return out
}

// Fill returns the series' fill format, which sets the colour of its bars,
// slices or line.
func (s *ChartSeries) Fill() *FillFormat {
	spPr := s.ser.GetOrAdd("c:spPr", "c:invertIfNegative", "c:dPt", "c:dLbls", "c:cat", "c:val")
	return &FillFormat{host: &oxml.CT_ShapeProperties{Element: spPr}}
}

// Chart returns the chart this graphic frame contains.
func (f *GraphicFrame) Chart() (*Chart, error) {
	rIDs := f.element.XPathStrings(".//c:chart/@r:id")
	if len(rIDs) == 0 {
		return nil, &exc.ValueError{Msg: "graphic frame does not contain a chart"}
	}
	if f.part == nil {
		return nil, &exc.ValueError{Msg: "graphic frame is not on a slide"}
	}
	part, err := f.part.part.RelatedPart(rIDs[0])
	if err != nil {
		return nil, err
	}
	chartPart := &ChartPart{part: part, pkg: f.part.pkg}
	return chartPart.Chart(), nil
}

// AddChart appends a chart.
func (s *baseGroupShapes) AddChart(chartType enum.XL_CHART_TYPE, left, top, width, height util.Length, data *ChartData) (*GraphicFrame, error) {
	if s.part == nil {
		return nil, &exc.ValueError{Msg: "charts can only be added to a slide"}
	}
	if !SupportedChartType(chartType) {
		return nil, &exc.NotImplementedError{Msg: fmt.Sprintf(
			"chart type %v is not supported", chartType)}
	}

	chartPart, err := newChartPart(s.part.pkg, chartType, data)
	if err != nil {
		return nil, err
	}
	rID := s.part.part.RelateTo(chartPart.Part(), opc.RT_CHART)

	id := s.nextShapeID()
	frame := oxml.NewGraphicFrameWithChart(id, nextName("Chart", id), rID,
		left, top, width, height)
	s.spTree.InsertElementBefore(frame.Element, "p:extLst")
	s.spTree.RecalculateExtents()

	return &GraphicFrame{baseShape: baseShape{
		element: &oxml.BaseShapeElement{Element: frame.Element}, part: s.part,
	}}, nil
}
