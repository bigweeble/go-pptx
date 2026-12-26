package pptx

import (
	"fmt"
	"strconv"
	"strings"

	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/oxml"
)

// Ported from pptx/chart/xmlwriter.py.
//
// python-pptx builds a chart part by formatting XML templates rather than by
// assembling elements, and the port does the same. It reads oddly for a library
// with an element model, but the chart XML PowerPoint expects is highly
// stereotyped, and generating it as text keeps the shape of the output visible
// next to the reference's own templates.

// chartFamily groups chart types that share a plot element and writer.
type chartFamily int

const (
	familyUnsupported chartFamily = iota
	familyBar
	familyLine
	familyPie
	familyDoughnut
	familyArea
	familyRadar
	familyXY
	familyBubble
)

// chartSpec describes how one chart type is written.
type chartSpec struct {
	family chartFamily
	// plotTag is the plot element, e.g. "c:barChart".
	plotTag string
	// barDir is "bar" or "col" for bar-family charts.
	barDir string
	// grouping is the c:grouping value, "" when the plot has none.
	grouping string
	// overlap is the c:overlap value for bar charts, "" when not applicable.
	overlap string
	// catAxPos and valAxPos place the axes.
	catAxPos, valAxPos string
	// marker controls c:marker for line and radar charts.
	marker string
	// radarStyle is the c:radarStyle value for radar charts.
	radarStyle string
	// scatterStyle is the c:scatterStyle value for XY charts.
	scatterStyle string
	// smooth is the c:smooth value for line and XY series.
	smooth string
	// holeSize is the doughnut hole percentage.
	holeSize string
}

// chartSpecs maps each supported chart type to how it is written.
//
// python-pptx supports a subset of XL_CHART_TYPE's 73 members — the ones with a
// writer in xmlwriter.py. Anything else raises NotImplementedError there, and
// returns one here.
var chartSpecs = map[enum.XL_CHART_TYPE]chartSpec{
	// Bar and column.
	enum.XL_CHART_TYPE_BAR_CLUSTERED:      {familyBar, "c:barChart", "bar", "clustered", "100", "l", "b", "", "", "", "", ""},
	enum.XL_CHART_TYPE_BAR_STACKED:        {familyBar, "c:barChart", "bar", "stacked", "100", "l", "b", "", "", "", "", ""},
	enum.XL_CHART_TYPE_BAR_STACKED_100:    {familyBar, "c:barChart", "bar", "percentStacked", "100", "l", "b", "", "", "", "", ""},
	enum.XL_CHART_TYPE_COLUMN_CLUSTERED:   {familyBar, "c:barChart", "col", "clustered", "-27", "b", "l", "", "", "", "", ""},
	enum.XL_CHART_TYPE_COLUMN_STACKED:     {familyBar, "c:barChart", "col", "stacked", "100", "b", "l", "", "", "", "", ""},
	enum.XL_CHART_TYPE_COLUMN_STACKED_100: {familyBar, "c:barChart", "col", "percentStacked", "100", "b", "l", "", "", "", "", ""},

	// Line.
	enum.XL_CHART_TYPE_LINE:                     {familyLine, "c:lineChart", "", "standard", "", "b", "l", "none", "", "", "0", ""},
	enum.XL_CHART_TYPE_LINE_MARKERS:             {familyLine, "c:lineChart", "", "standard", "", "b", "l", "circle", "", "", "0", ""},
	enum.XL_CHART_TYPE_LINE_STACKED:             {familyLine, "c:lineChart", "", "stacked", "", "b", "l", "none", "", "", "0", ""},
	enum.XL_CHART_TYPE_LINE_MARKERS_STACKED:     {familyLine, "c:lineChart", "", "stacked", "", "b", "l", "circle", "", "", "0", ""},
	enum.XL_CHART_TYPE_LINE_STACKED_100:         {familyLine, "c:lineChart", "", "percentStacked", "", "b", "l", "none", "", "", "0", ""},
	enum.XL_CHART_TYPE_LINE_MARKERS_STACKED_100: {familyLine, "c:lineChart", "", "percentStacked", "", "b", "l", "circle", "", "", "0", ""},

	// Pie and doughnut.
	enum.XL_CHART_TYPE_PIE:      {familyPie, "c:pieChart", "", "", "", "", "", "", "", "", "", ""},
	enum.XL_CHART_TYPE_DOUGHNUT: {familyDoughnut, "c:doughnutChart", "", "", "", "", "", "", "", "", "", "50"},

	// Area.
	enum.XL_CHART_TYPE_AREA:             {familyArea, "c:areaChart", "", "standard", "", "b", "l", "", "", "", "", ""},
	enum.XL_CHART_TYPE_AREA_STACKED:     {familyArea, "c:areaChart", "", "stacked", "", "b", "l", "", "", "", "", ""},
	enum.XL_CHART_TYPE_AREA_STACKED_100: {familyArea, "c:areaChart", "", "percentStacked", "", "b", "l", "", "", "", "", ""},

	// Radar.
	enum.XL_CHART_TYPE_RADAR:         {familyRadar, "c:radarChart", "", "", "", "b", "l", "none", "marker", "", "", ""},
	enum.XL_CHART_TYPE_RADAR_MARKERS: {familyRadar, "c:radarChart", "", "", "", "b", "l", "circle", "marker", "", "", ""},
	enum.XL_CHART_TYPE_RADAR_FILLED:  {familyRadar, "c:radarChart", "", "", "", "b", "l", "none", "filled", "", "", ""},

	// XY (scatter).
	enum.XL_CHART_TYPE_XY_SCATTER:                   {familyXY, "c:scatterChart", "", "", "", "b", "l", "circle", "", "lineMarker", "0", ""},
	enum.XL_CHART_TYPE_XY_SCATTER_LINES:             {familyXY, "c:scatterChart", "", "", "", "b", "l", "circle", "", "lineMarker", "0", ""},
	enum.XL_CHART_TYPE_XY_SCATTER_LINES_NO_MARKERS:  {familyXY, "c:scatterChart", "", "", "", "b", "l", "none", "", "lineMarker", "0", ""},
	enum.XL_CHART_TYPE_XY_SCATTER_SMOOTH:            {familyXY, "c:scatterChart", "", "", "", "b", "l", "circle", "", "smoothMarker", "1", ""},
	enum.XL_CHART_TYPE_XY_SCATTER_SMOOTH_NO_MARKERS: {familyXY, "c:scatterChart", "", "", "", "b", "l", "none", "", "smoothMarker", "1", ""},

	// Bubble.
	enum.XL_CHART_TYPE_BUBBLE:                {familyBubble, "c:bubbleChart", "", "", "", "b", "l", "", "", "", "", ""},
	enum.XL_CHART_TYPE_BUBBLE_THREE_D_EFFECT: {familyBubble, "c:bubbleChart", "", "", "", "b", "l", "", "", "", "", ""},
}

// SupportedChartType reports whether go-pptx can create this chart type.
func SupportedChartType(t enum.XL_CHART_TYPE) bool {
	_, ok := chartSpecs[t]
	return ok
}

// Axis ids for generated charts.
//
// python-pptx writes -2068027336 and -2113994440, but the schema types them
// xs:unsignedInt. These drop the sign. They must also stay below 2^31: with
// larger ids, LibreOffice drops the category labels when the value axis is
// hidden.
const (
	catAxID = "2068027336"
	valAxID = "2113994440"
)

// chartXML builds the complete `c:chartSpace` XML for a chart.
func chartXML(chartType enum.XL_CHART_TYPE, data *ChartData) (string, error) {
	spec, ok := chartSpecs[chartType]
	if !ok {
		return "", &exc.NotImplementedError{Msg: fmt.Sprintf(
			"chart type %v is not supported", chartType)}
	}
	if err := data.Validate(); err != nil {
		return "", err
	}

	var plot strings.Builder
	fmt.Fprintf(&plot, "      <%s>\n", spec.plotTag)

	if spec.barDir != "" {
		fmt.Fprintf(&plot, "        <c:barDir val=\"%s\"/>\n", spec.barDir)
	}
	if spec.grouping != "" {
		fmt.Fprintf(&plot, "        <c:grouping val=\"%s\"/>\n", spec.grouping)
	}
	if spec.radarStyle != "" {
		fmt.Fprintf(&plot, "        <c:radarStyle val=\"%s\"/>\n", spec.radarStyle)
	}
	if spec.scatterStyle != "" {
		fmt.Fprintf(&plot, "        <c:scatterStyle val=\"%s\"/>\n", spec.scatterStyle)
	}
	// varyColors is what makes a pie chart's slices differ; without it every
	// slice takes the same series colour.
	if spec.family == familyPie || spec.family == familyDoughnut {
		plot.WriteString("        <c:varyColors val=\"1\"/>\n")
	}

	seriesXML, err := seriesXML(spec, data)
	if err != nil {
		return "", err
	}
	plot.WriteString(seriesXML)

	if spec.overlap != "" {
		fmt.Fprintf(&plot, "        <c:overlap val=\"%s\"/>\n", spec.overlap)
	}
	if spec.holeSize != "" {
		fmt.Fprintf(&plot, "        <c:holeSize val=\"%s\"/>\n", spec.holeSize)
	}
	// Pie and doughnut charts have no axes, so they carry no axId references.
	if spec.family != familyPie && spec.family != familyDoughnut {
		fmt.Fprintf(&plot, "        <c:axId val=\"%s\"/>\n", catAxID)
		fmt.Fprintf(&plot, "        <c:axId val=\"%s\"/>\n", valAxID)
	}
	fmt.Fprintf(&plot, "      </%s>\n", spec.plotTag)

	var axes strings.Builder
	if spec.family != familyPie && spec.family != familyDoughnut {
		axes.WriteString(categoryAxisXML(spec, data))
		axes.WriteString(valueAxisXML(spec))
	}

	return fmt.Sprintf(`<?xml version='1.0' encoding='UTF-8' standalone='yes'?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <c:date1904 val="0"/>
  <c:chart>
    <c:autoTitleDeleted val="0"/>
    <c:plotArea>
      <c:layout/>
%s%s    </c:plotArea>
    <c:dispBlanksAs val="gap"/>
  </c:chart>
  <c:txPr>
    <a:bodyPr/>
    <a:lstStyle/>
    <a:p>
      <a:pPr>
        <a:defRPr sz="1800"/>
      </a:pPr>
      <a:endParaRPr lang="en-US"/>
    </a:p>
  </c:txPr>
</c:chartSpace>
`, plot.String(), axes.String()), nil
}

// categoryAxisXML writes the category (or value, for XY) axis.
//
// XY and bubble charts use a value axis on both sides, because their X values
// are numeric rather than categorical. Bar, line and area charts with date
// categories use a date axis, which spaces points by date; python-pptx keeps a
// category axis for radar charts, and so does this.
func categoryAxisXML(spec chartSpec, data *ChartData) string {
	tag := "c:catAx"
	switch spec.family {
	case familyXY, familyBubble:
		tag = "c:valAx"
	case familyBar, familyLine, familyArea:
		if data.Categories().AreDates() {
			tag = "c:dateAx"
		}
	}
	var b strings.Builder
	fmt.Fprintf(&b, "      <%s>\n", tag)
	fmt.Fprintf(&b, "        <c:axId val=\"%s\"/>\n", catAxID)
	b.WriteString("        <c:scaling>\n          <c:orientation val=\"minMax\"/>\n        </c:scaling>\n")
	b.WriteString("        <c:delete val=\"0\"/>\n")
	fmt.Fprintf(&b, "        <c:axPos val=\"%s\"/>\n", spec.catAxPos)
	if tag == "c:dateAx" {
		fmt.Fprintf(&b, "        <c:numFmt formatCode=\"%s\" sourceLinked=\"1\"/>\n",
			escapeChartXMLAttr(data.Categories().NumberFormat()))
	}
	b.WriteString("        <c:majorTickMark val=\"out\"/>\n")
	b.WriteString("        <c:minorTickMark val=\"none\"/>\n")
	b.WriteString("        <c:tickLblPos val=\"nextTo\"/>\n")
	fmt.Fprintf(&b, "        <c:crossAx val=\"%s\"/>\n", valAxID)
	b.WriteString("        <c:crosses val=\"autoZero\"/>\n")
	switch tag {
	case "c:dateAx":
		b.WriteString("        <c:auto val=\"1\"/>\n")
		b.WriteString("        <c:lblOffset val=\"100\"/>\n")
		b.WriteString("        <c:baseTimeUnit val=\"days\"/>\n")
	case "c:catAx":
		b.WriteString("        <c:auto val=\"1\"/>\n")
		b.WriteString("        <c:lblAlgn val=\"ctr\"/>\n")
		b.WriteString("        <c:lblOffset val=\"100\"/>\n")
		b.WriteString("        <c:noMultiLvlLbl val=\"0\"/>\n")
	}
	fmt.Fprintf(&b, "      </%s>\n", tag)
	return b.String()
}

// valueAxisXML writes the value axis.
func valueAxisXML(spec chartSpec) string {
	var b strings.Builder
	b.WriteString("      <c:valAx>\n")
	fmt.Fprintf(&b, "        <c:axId val=\"%s\"/>\n", valAxID)
	b.WriteString("        <c:scaling>\n          <c:orientation val=\"minMax\"/>\n        </c:scaling>\n")
	b.WriteString("        <c:delete val=\"0\"/>\n")
	fmt.Fprintf(&b, "        <c:axPos val=\"%s\"/>\n", spec.valAxPos)
	b.WriteString("        <c:majorGridlines/>\n")
	b.WriteString("        <c:majorTickMark val=\"out\"/>\n")
	b.WriteString("        <c:minorTickMark val=\"none\"/>\n")
	b.WriteString("        <c:tickLblPos val=\"nextTo\"/>\n")
	fmt.Fprintf(&b, "        <c:crossAx val=\"%s\"/>\n", catAxID)
	b.WriteString("        <c:crosses val=\"autoZero\"/>\n")
	b.WriteString("      </c:valAx>\n")
	return b.String()
}

// seriesXML writes the `c:ser` elements for every series.
func seriesXML(spec chartSpec, data *ChartData) (string, error) {
	var b strings.Builder

	// XY and bubble data lays the worksheet out per series rather than around
	// a shared category column, so the references come from a different place.
	xyLayout := data.hasXYLayout()

	catRef := ""
	if !xyLayout {
		var err error
		if catRef, err = data.CategoriesRef(); err != nil {
			return "", err
		}
	}

	for idx, series := range data.Series() {
		var nameRef, valuesRef string
		if xyLayout {
			nameRef = data.XYSeriesNameRef(series)
			valuesRef = data.XYValuesRef(series)
		} else {
			var err error
			if nameRef, err = data.SeriesNameRef(series); err != nil {
				return "", err
			}
			if valuesRef, err = data.ValuesRef(series); err != nil {
				return "", err
			}
		}

		b.WriteString("        <c:ser>\n")
		fmt.Fprintf(&b, "          <c:idx val=\"%d\"/>\n", idx)
		fmt.Fprintf(&b, "          <c:order val=\"%d\"/>\n", idx)

		// c:tx names the series and caches the name so PowerPoint can show it
		// without opening the workbook.
		b.WriteString("          <c:tx>\n            <c:strRef>\n")
		fmt.Fprintf(&b, "              <c:f>%s</c:f>\n", escapeChartXML(nameRef))
		b.WriteString("              <c:strCache>\n")
		b.WriteString("                <c:ptCount val=\"1\"/>\n")
		b.WriteString("                <c:pt idx=\"0\">\n")
		fmt.Fprintf(&b, "                  <c:v>%s</c:v>\n", escapeChartXML(series.Name()))
		b.WriteString("                </c:pt>\n")
		b.WriteString("              </c:strCache>\n")
		b.WriteString("            </c:strRef>\n          </c:tx>\n")

		if spec.marker != "" {
			fmt.Fprintf(&b, "          <c:marker>\n            <c:symbol val=\"%s\"/>\n          </c:marker>\n",
				spec.marker)
		}

		// XY and bubble charts express their X values numerically; category
		// charts use c:cat.
		if spec.family == familyXY || spec.family == familyBubble {
			if series.HasOwnXValues() {
				b.WriteString(ownXValuesXML(data, series))
			} else {
				// A series added with AddSeries has no X values of its own, so
				// the category labels stand in for them.
				b.WriteString(xValuesXML(data, catRef))
			}
			b.WriteString(yValuesXML(series, valuesRef))
			if series.BubbleSizes() != nil {
				b.WriteString(bubbleSizeXML(data, series))
			}
		} else {
			b.WriteString(categoriesXML(data, catRef))
			b.WriteString(valuesXML(series, valuesRef))
		}

		if spec.smooth != "" {
			fmt.Fprintf(&b, "          <c:smooth val=\"%s\"/>\n", spec.smooth)
		}
		b.WriteString("        </c:ser>\n")
	}
	return b.String(), nil
}

// categoriesXML writes the `c:cat` element, choosing the single-level,
// multi-level or numeric form as python-pptx does.
func categoriesXML(data *ChartData, catRef string) string {
	cats := data.Categories()
	levels := cats.Levels()

	var b strings.Builder
	b.WriteString("          <c:cat>\n")

	switch {
	case cats.Depth() > 1:
		// Multi-level categories nest one c:lvl per hierarchy level, innermost
		// first — the same bottom-up order Levels() produces.
		b.WriteString("            <c:multiLvlStrRef>\n")
		fmt.Fprintf(&b, "              <c:f>%s</c:f>\n", escapeChartXML(catRef))
		b.WriteString("              <c:multiLvlStrCache>\n")
		fmt.Fprintf(&b, "                <c:ptCount val=\"%d\"/>\n", cats.LeafCount())
		for _, level := range levels {
			b.WriteString("                <c:lvl>\n")
			for _, entry := range level {
				fmt.Fprintf(&b, "                  <c:pt idx=\"%d\">\n                    <c:v>%s</c:v>\n                  </c:pt>\n",
					entry.Idx, escapeChartXML(entry.Label))
			}
			b.WriteString("                </c:lvl>\n")
		}
		b.WriteString("              </c:multiLvlStrCache>\n")
		b.WriteString("            </c:multiLvlStrRef>\n")

	case cats.AreDates():
		b.WriteString("            <c:numRef>\n")
		fmt.Fprintf(&b, "              <c:f>%s</c:f>\n", escapeChartXML(catRef))
		b.WriteString("              <c:numCache>\n")
		fmt.Fprintf(&b, "                <c:formatCode>%s</c:formatCode>\n",
			escapeChartXML(cats.NumberFormat()))
		fmt.Fprintf(&b, "                <c:ptCount val=\"%d\"/>\n", cats.LeafCount())
		if len(levels) > 0 {
			for _, entry := range levels[0] {
				fmt.Fprintf(&b, "                <c:pt idx=\"%d\">\n                  <c:v>%s</c:v>\n                </c:pt>\n",
					entry.Idx, formatChartNumber(entry.Serial))
			}
		}
		b.WriteString("              </c:numCache>\n")
		b.WriteString("            </c:numRef>\n")

	default:
		b.WriteString("            <c:strRef>\n")
		fmt.Fprintf(&b, "              <c:f>%s</c:f>\n", escapeChartXML(catRef))
		b.WriteString("              <c:strCache>\n")
		fmt.Fprintf(&b, "                <c:ptCount val=\"%d\"/>\n", cats.LeafCount())
		if len(levels) > 0 {
			for _, entry := range levels[0] {
				fmt.Fprintf(&b, "                <c:pt idx=\"%d\">\n                  <c:v>%s</c:v>\n                </c:pt>\n",
					entry.Idx, escapeChartXML(entry.Label))
			}
		}
		b.WriteString("              </c:strCache>\n")
		b.WriteString("            </c:strRef>\n")
	}

	b.WriteString("          </c:cat>\n")
	return b.String()
}

// valuesXML writes the `c:val` element holding a series' numbers.
func valuesXML(series *ChartDataSeries, ref string) string {
	var b strings.Builder
	b.WriteString("          <c:val>\n")
	b.WriteString(numRefXML(ref, series.NumberFormat(), series.Values(), 12))
	b.WriteString("          </c:val>\n")
	return b.String()
}

// xValuesXML writes an XY chart's `c:xVal`, reusing the category column.
func xValuesXML(data *ChartData, ref string) string {
	cats := data.Categories()
	levels := cats.Levels()

	values := make([]*float64, 0, cats.LeafCount())
	if len(levels) > 0 {
		for _, entry := range levels[0] {
			v, err := strconv.ParseFloat(entry.Label, 64)
			if err != nil {
				// A non-numeric X label cannot be plotted on a value axis;
				// python-pptx would have rejected this data earlier. Emit a gap
				// rather than a malformed number.
				values = append(values, nil)
				continue
			}
			f := v
			values = append(values, &f)
		}
	}

	var b strings.Builder
	b.WriteString("          <c:xVal>\n")
	b.WriteString(numRefXML(ref, numberFormatGeneral, values, 12))
	b.WriteString("          </c:xVal>\n")
	return b.String()
}

// ownXValuesXML writes the `c:xVal` of a series carrying its own X values.
func ownXValuesXML(data *ChartData, series *ChartDataSeries) string {
	var b strings.Builder
	b.WriteString("          <c:xVal>\n")
	b.WriteString(numRefXML(data.XValuesRef(series), numberFormatGeneral,
		series.XValues(), 12))
	b.WriteString("          </c:xVal>\n")
	return b.String()
}

// bubbleSizeXML writes a bubble series' `c:bubbleSize`.
//
// Without it every bubble renders at the same size, which looks like a
// scatter chart with fat markers rather than a bubble chart.
func bubbleSizeXML(data *ChartData, series *ChartDataSeries) string {
	var b strings.Builder
	b.WriteString("          <c:bubbleSize>\n")
	b.WriteString(numRefXML(data.BubbleSizesRef(series), numberFormatGeneral,
		series.BubbleSizes(), 12))
	b.WriteString("          </c:bubbleSize>\n")
	return b.String()
}

// yValuesXML writes an XY chart's `c:yVal`.
func yValuesXML(series *ChartDataSeries, ref string) string {
	var b strings.Builder
	b.WriteString("          <c:yVal>\n")
	b.WriteString(numRefXML(ref, series.NumberFormat(), series.Values(), 12))
	b.WriteString("          </c:yVal>\n")
	return b.String()
}

// numRefXML writes a `c:numRef` with its cached point values.
//
// A nil value is skipped entirely rather than written as zero: c:ptCount still
// counts it, so the gap keeps its position, which is what makes
// dispBlanksAs="gap" render correctly.
func numRefXML(ref, numberFormat string, values []*float64, indent int) string {
	pad := strings.Repeat(" ", indent)

	var b strings.Builder
	fmt.Fprintf(&b, "%s<c:numRef>\n", pad)
	fmt.Fprintf(&b, "%s  <c:f>%s</c:f>\n", pad, escapeChartXML(ref))
	fmt.Fprintf(&b, "%s  <c:numCache>\n", pad)
	fmt.Fprintf(&b, "%s    <c:formatCode>%s</c:formatCode>\n", pad, escapeChartXML(numberFormat))
	fmt.Fprintf(&b, "%s    <c:ptCount val=\"%d\"/>\n", pad, len(values))
	for idx, v := range values {
		if v == nil {
			continue
		}
		fmt.Fprintf(&b, "%s    <c:pt idx=\"%d\">\n%s      <c:v>%s</c:v>\n%s    </c:pt>\n",
			pad, idx, pad, formatChartNumber(*v), pad)
	}
	fmt.Fprintf(&b, "%s  </c:numCache>\n", pad)
	fmt.Fprintf(&b, "%s</c:numRef>\n", pad)
	return b.String()
}

// formatChartNumber renders a value the way python-pptx does, via Python's
// str() on the float.
func formatChartNumber(v float64) string {
	if v == float64(int64(v)) && v < 1e15 && v > -1e15 {
		return strconv.FormatInt(int64(v), 10)
	}
	return strconv.FormatFloat(v, 'f', -1, 64)
}

// escapeChartXML escapes text for the chart templates.
//
// The templates are assembled as strings rather than elements, so escaping has
// to happen here; oxml's serializer never sees this content as text nodes.
func escapeChartXML(s string) string {
	r := strings.NewReplacer("&", "&amp;", "<", "&lt;", ">", "&gt;")
	return r.Replace(s)
}

// escapeChartXMLAttr escapes text for a double-quoted attribute value. Number
// formats often hold quotes, as in `0.0" units"`.
func escapeChartXMLAttr(s string) string {
	return strings.ReplaceAll(escapeChartXML(s), `"`, "&quot;")
}

// parseChartXML turns generated chart XML into an element tree.
func parseChartXML(xml string) (*oxml.Element, error) {
	el, err := oxml.ParseXML([]byte(xml))
	if err != nil {
		return nil, fmt.Errorf("pptx: generated chart XML did not parse: %w", err)
	}
	return el, nil
}
