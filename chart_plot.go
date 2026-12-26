package pptx

import (
	"strconv"

	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/oxml"
)

// Ported from pptx/chart/plot.py, pptx/chart/datalabel.py, pptx/chart/marker.py
// and the series portions of pptx/chart/series.py.

// The child order of each plot element, taken from the reference's own tuples
// rather than re-derived from the schema, so insertion lands where python-pptx
// puts it.
var plotTagSeqs = map[string][]string{
	"c:areaChart": {"c:grouping", "c:varyColors", "c:ser", "c:dLbls", "c:dropLines",
		"c:axId", "c:extLst"},
	"c:area3DChart": {"c:grouping", "c:varyColors", "c:ser", "c:dLbls", "c:dropLines",
		"c:axId", "c:extLst"},
	"c:barChart": {"c:barDir", "c:grouping", "c:varyColors", "c:ser", "c:dLbls",
		"c:gapWidth", "c:overlap", "c:serLines", "c:axId", "c:extLst"},
	"c:bubbleChart": {"c:varyColors", "c:ser", "c:dLbls", "c:bubble3D", "c:bubbleScale",
		"c:showNegBubbles", "c:sizeRepresents", "c:axId", "c:extLst"},
	"c:doughnutChart": {"c:varyColors", "c:ser", "c:dLbls", "c:firstSliceAng",
		"c:holeSize", "c:extLst"},
	"c:lineChart": {"c:grouping", "c:varyColors", "c:ser", "c:dLbls", "c:dropLines",
		"c:hiLowLines", "c:upDownBars", "c:marker", "c:smooth", "c:axId", "c:extLst"},
	"c:pieChart": {"c:varyColors", "c:ser", "c:dLbls", "c:firstSliceAng", "c:extLst"},
	"c:radarChart": {"c:radarStyle", "c:varyColors", "c:ser", "c:dLbls", "c:axId",
		"c:extLst"},
	"c:scatterChart": {"c:scatterStyle", "c:varyColors", "c:ser", "c:dLbls", "c:axId",
		"c:extLst"},
}

// Child order of the elements a plot, series or label hangs things off.
var (
	dLblsTagSeq = []string{
		"c:dLbl", "c:numFmt", "c:spPr", "c:txPr", "c:dLblPos", "c:showLegendKey",
		"c:showVal", "c:showCatName", "c:showSerName", "c:showPercent",
		"c:showBubbleSize", "c:separator", "c:showLeaderLines", "c:leaderLines",
		"c:extLst",
	}
	serTagSeq = []string{
		"c:idx", "c:order", "c:tx", "c:spPr", "c:invertIfNegative",
		"c:pictureOptions", "c:marker", "c:explosion", "c:dPt", "c:dLbls",
		"c:trendline", "c:errBars", "c:cat", "c:val", "c:xVal", "c:yVal",
		"c:shape", "c:smooth", "c:bubbleSize", "c:bubble3D", "c:extLst",
	}
	markerTagSeq = []string{"c:symbol", "c:size", "c:spPr", "c:extLst"}
)

// Plot is one plot within a chart — a group of series sharing a chart type.
//
// Most charts have exactly one. A chart with a secondary axis has two, which is
// why this is a collection rather than a property of the chart.
type Plot struct {
	xChart *oxml.Element
	chart  *Chart
}

// BarPlot is a bar or column plot, which has bar spacing settings.
type BarPlot struct{ Plot }

// BubblePlot is a bubble plot, which has a bubble size setting.
type BubblePlot struct{ Plot }

// Element returns the underlying plot element, e.g. `c:barChart`.
func (p *Plot) Element() *oxml.Element { return p.xChart }

// Chart returns the chart containing this plot.
func (p *Plot) Chart() *Chart { return p.chart }

// getOrAdd returns a plot child, adding it in schema order if absent.
func (p *Plot) getOrAdd(tag string) *oxml.Element {
	return p.xChart.GetOrAdd(tag, successorsIn(plotTagSeqs[p.xChart.Tag], tag)...)
}

// ChartType reports the plot's chart type.
func (p *Plot) ChartType() (enum.XL_CHART_TYPE, error) { return chartTypeOfPlot(p.xChart) }

// AsBarPlot returns the plot as a BarPlot, and whether it is one.
func (p *Plot) AsBarPlot() (*BarPlot, bool) {
	if p.xChart.Tag != "c:barChart" {
		return nil, false
	}
	return &BarPlot{Plot{xChart: p.xChart, chart: p.chart}}, true
}

// AsBubblePlot returns the plot as a BubblePlot, and whether it is one.
func (p *Plot) AsBubblePlot() (*BubblePlot, bool) {
	if p.xChart.Tag != "c:bubbleChart" {
		return nil, false
	}
	return &BubblePlot{Plot{xChart: p.xChart, chart: p.chart}}, true
}

// Series returns the plot's series.
func (p *Plot) Series() *ChartSeriesCollection {
	return &ChartSeriesCollection{chartSpace: p.xChart}
}

// Categories returns the plot's category labels.
//
// For multi-level categories these are the leaf labels only. A category with no
// label is "", so positions line up with the series' values.
func (p *Plot) Categories() []string {
	return categoryLabels(p.xChart.XPathFirst("./c:ser[1]/c:cat"))
}

// maxCategoryCount is the most rows a worksheet has, and so the most categories
// a real chart can. A larger declared count is not trusted to size anything.
const maxCategoryCount = 1 << 20

// categoryLabels reads the leaf-level labels cached in a `c:cat` element.
//
// The cache omits the `c:pt` for a blank label, so each point is placed by its
// idx within the declared count. A cache with no usable count yields its points
// in document order.
func categoryLabels(cat *oxml.Element) []string {
	if cat == nil {
		return nil
	}
	count := -1
	points := cat
	foundLevel := false
	cat.Iter(func(e *oxml.Element) bool {
		switch e.Tag {
		case "c:ptCount":
			if n, err := strconv.Atoi(e.GetDefault("val", "")); err == nil {
				count = n
			}
		case "c:lvl":
			// Levels are stored leaf first.
			if !foundLevel {
				points, foundLevel = e, true
			}
		}
		return true
	})

	usable := count >= 0 && count <= maxCategoryCount
	var out []string
	if usable {
		out = make([]string, count)
	}
	for _, pt := range points.XPath(".//c:pt") {
		label := ""
		if v := pt.Find("c:v"); v != nil {
			label = v.Text
		}
		if !usable {
			out = append(out, label)
			continue
		}
		idx, err := strconv.Atoi(pt.GetDefault("idx", ""))
		if err == nil && idx >= 0 && idx < count {
			out[idx] = label
		}
	}
	return out
}

// HasDataLabels reports whether the plot shows data labels.
func (p *Plot) HasDataLabels() bool { return p.xChart.Find("c:dLbls") != nil }

// SetHasDataLabels adds or removes the plot's data labels.
//
// Adding them also turns on the value label, matching the reference: a `c:dLbls`
// with everything switched off renders as nothing, which looks like the setting
// did not take.
func (p *Plot) SetHasDataLabels(v bool) {
	if !v {
		p.xChart.RemoveAll("c:dLbls")
		return
	}
	if p.xChart.Find("c:dLbls") != nil {
		return
	}
	dLbls := p.getOrAdd("c:dLbls")
	newDLblsInto(dLbls)
	(&DataLabels{dLbls: dLbls}).SetShowValue(true)
}

// DataLabels returns the plot's data labels.
//
// An error is returned when the plot has none; turn them on with
// SetHasDataLabels first, as the reference requires.
func (p *Plot) DataLabels() (*DataLabels, error) {
	dLbls := p.xChart.Find("c:dLbls")
	if dLbls == nil {
		return nil, &exc.ValueError{
			Msg: "plot has no data labels, call SetHasDataLabels(true) first"}
	}
	return &DataLabels{dLbls: dLbls}, nil
}

// VaryByCategories reports whether each point gets its own colour.
//
// Only effective with a single series; PowerPoint varies colour by series when
// there is more than one. Absent means true, which is the schema default.
func (p *Plot) VaryByCategories() bool {
	varyColors := p.xChart.Find("c:varyColors")
	if varyColors == nil {
		return true
	}
	return varyColors.GetDefault("val", "1") == "1"
}

// SetVaryByCategories sets whether each point gets its own colour.
func (p *Plot) SetVaryByCategories(v bool) {
	p.getOrAdd("c:varyColors").SetAttr("val", oxml.XsdBoolean.ToXML(v))
}

// GapWidth is the space between the bars of adjacent categories, as a
// percentage of bar width.
//
// 150 is the default for a new bar chart, and what an absent element means.
func (b *BarPlot) GapWidth() int {
	gapWidth := b.xChart.Find("c:gapWidth")
	if gapWidth == nil {
		return 150
	}
	return oxml.ST_GapAmount.FromXML(gapWidth.GetDefault("val", "150"))
}

// SetGapWidth sets the space between the bars of adjacent categories.
func (b *BarPlot) SetGapWidth(v int) error {
	if err := oxml.ST_GapAmount.Validate(v); err != nil {
		return err
	}
	b.getOrAdd("c:gapWidth").SetAttr("val", oxml.ST_GapAmount.ToXML(v))
	return nil
}

// Overlap is how much adjacent bars in a category overlap, as a percentage of
// bar width, from -100 to 100.
//
// -100 leaves a full bar width between them; 100 superimposes them, which is
// what a stacked bar chart uses.
func (b *BarPlot) Overlap() int {
	overlap := b.xChart.Find("c:overlap")
	if overlap == nil {
		return 0
	}
	return oxml.ST_Overlap.FromXML(overlap.GetDefault("val", "0"))
}

// SetOverlap sets how much adjacent bars in a category overlap.
//
// Zero removes the element rather than writing it, as the reference does.
func (b *BarPlot) SetOverlap(v int) error {
	if err := oxml.ST_Overlap.Validate(v); err != nil {
		return err
	}
	if v == 0 {
		b.xChart.RemoveAll("c:overlap")
		return nil
	}
	b.getOrAdd("c:overlap").SetAttr("val", oxml.ST_Overlap.ToXML(v))
	return nil
}

// BubbleScale is the bubble size as a percentage of the default, 0 to 300.
func (b *BubblePlot) BubbleScale() int {
	bubbleScale := b.xChart.Find("c:bubbleScale")
	if bubbleScale == nil {
		return 100
	}
	return oxml.ST_BubbleScale.FromXML(bubbleScale.GetDefault("val", "100"))
}

// SetBubbleScale sets the bubble size as a percentage of the default.
//
// A nil value restores the default, which behaves the same as 100.
func (b *BubblePlot) SetBubbleScale(v *int) error {
	b.xChart.RemoveAll("c:bubbleScale")
	if v == nil {
		return nil
	}
	if err := oxml.ST_BubbleScale.Validate(*v); err != nil {
		return err
	}
	b.getOrAdd("c:bubbleScale").SetAttr("val", oxml.ST_BubbleScale.ToXML(*v))
	return nil
}

// Plots returns the chart's plots.
func (c *Chart) Plots() []*Plot {
	area := c.plotArea()
	if area == nil {
		return nil
	}
	var out []*Plot
	for _, child := range area.Children {
		if child.Kind != oxml.NodeElement {
			continue
		}
		if _, ok := plotTagFamilies[child.Tag]; ok {
			out = append(out, &Plot{xChart: child, chart: c})
		}
	}
	return out
}

// newDLblsInto populates a freshly added `c:dLbls`.
//
// The show flags are written explicitly rather than left to default, because
// PowerPoint's defaults differ by chart type and an empty element produces
// labels that vary depending on where the file is opened.
func newDLblsInto(dLbls *oxml.Element) {
	for _, tag := range []string{
		"c:showLegendKey", "c:showVal", "c:showCatName",
		"c:showSerName", "c:showPercent", "c:showBubbleSize",
	} {
		dLbls.GetOrAdd(tag, successorsIn(dLblsTagSeq, tag)...).SetAttr("val", "0")
	}
}

// DataLabels is the collection of data labels on a plot or series.
type DataLabels struct{ dLbls *oxml.Element }

// Element returns the underlying `c:dLbls` element.
func (d *DataLabels) Element() *oxml.Element { return d.dLbls }

// getOrAdd returns a data-label child, adding it in schema order if absent.
func (d *DataLabels) getOrAdd(tag string) *oxml.Element {
	return d.dLbls.GetOrAdd(tag, successorsIn(dLblsTagSeq, tag)...)
}

// showFlag reads one of the show* children, which default to off when absent.
func (d *DataLabels) showFlag(tag string) bool {
	elm := d.dLbls.Find(tag)
	if elm == nil {
		return false
	}
	return elm.GetDefault("val", "0") == "1"
}

// setShowFlag writes one of the show* children.
func (d *DataLabels) setShowFlag(tag string, v bool) {
	d.getOrAdd(tag).SetAttr("val", oxml.XsdBoolean.ToXML(v))
}

// ShowValue reports whether the label shows the point's value.
func (d *DataLabels) ShowValue() bool { return d.showFlag("c:showVal") }

// SetShowValue sets whether the label shows the point's value.
func (d *DataLabels) SetShowValue(v bool) { d.setShowFlag("c:showVal", v) }

// ShowCategoryName reports whether the label shows the category name.
func (d *DataLabels) ShowCategoryName() bool { return d.showFlag("c:showCatName") }

// SetShowCategoryName sets whether the label shows the category name.
func (d *DataLabels) SetShowCategoryName(v bool) { d.setShowFlag("c:showCatName", v) }

// ShowSeriesName reports whether the label shows the series name.
func (d *DataLabels) ShowSeriesName() bool { return d.showFlag("c:showSerName") }

// SetShowSeriesName sets whether the label shows the series name.
func (d *DataLabels) SetShowSeriesName(v bool) { d.setShowFlag("c:showSerName", v) }

// ShowLegendKey reports whether the label shows the legend colour swatch.
func (d *DataLabels) ShowLegendKey() bool { return d.showFlag("c:showLegendKey") }

// SetShowLegendKey sets whether the label shows the legend colour swatch.
func (d *DataLabels) SetShowLegendKey(v bool) { d.setShowFlag("c:showLegendKey", v) }

// ShowPercentage reports whether the label shows a percentage.
//
// Only meaningful on the polar chart types, pie and doughnut.
func (d *DataLabels) ShowPercentage() bool { return d.showFlag("c:showPercent") }

// SetShowPercentage sets whether the label shows a percentage.
func (d *DataLabels) SetShowPercentage(v bool) { d.setShowFlag("c:showPercent", v) }

// ShowBubbleSize reports whether the label shows the bubble size.
func (d *DataLabels) ShowBubbleSize() bool { return d.showFlag("c:showBubbleSize") }

// SetShowBubbleSize sets whether the label shows the bubble size.
func (d *DataLabels) SetShowBubbleSize(v bool) { d.setShowFlag("c:showBubbleSize", v) }

// Position reports where the labels sit relative to their data point, nil when
// PowerPoint chooses, which it does differently per chart type.
func (d *DataLabels) Position() *enum.XL_DATA_LABEL_POSITION {
	dLblPos := d.dLbls.Find("c:dLblPos")
	if dLblPos == nil {
		return nil
	}
	raw, ok := dLblPos.Get("val")
	if !ok {
		return nil
	}
	v, err := enum.XL_DATA_LABEL_POSITION_FromXML(raw)
	if err != nil {
		return nil
	}
	return &v
}

// SetPosition sets where the labels sit; nil restores PowerPoint's choice.
func (d *DataLabels) SetPosition(v *enum.XL_DATA_LABEL_POSITION) error {
	if v == nil {
		d.dLbls.RemoveAll("c:dLblPos")
		return nil
	}
	xml, err := v.ToXML()
	if err != nil {
		return err
	}
	d.getOrAdd("c:dLblPos").SetAttr("val", xml)
	return nil
}

// NumberFormat is the format applied to the label numbers.
//
// "General" is what an absent element means, and what the reference returns.
func (d *DataLabels) NumberFormat() string {
	numFmt := d.dLbls.Find("c:numFmt")
	if numFmt == nil {
		return "General"
	}
	return numFmt.GetDefault("formatCode", "General")
}

// SetNumberFormat sets the format applied to the label numbers.
//
// This also unlinks the format from the source data, since a linked format
// would otherwise override the one just set.
func (d *DataLabels) SetNumberFormat(v string) {
	numFmt := d.getOrAdd("c:numFmt")
	numFmt.SetAttr("formatCode", v)
	numFmt.SetAttr("sourceLinked", "0")
}

// NumberFormatIsLinked reports whether the label format follows the source
// data's format.
//
// Unlike the equivalent on tick labels, an absent element here means true.
func (d *DataLabels) NumberFormatIsLinked() bool {
	numFmt := d.dLbls.Find("c:numFmt")
	if numFmt == nil {
		return true
	}
	raw, ok := numFmt.Get("sourceLinked")
	if !ok {
		return true
	}
	return raw == "1"
}

// SetNumberFormatIsLinked sets whether the label format follows the source
// data's format.
func (d *DataLabels) SetNumberFormatIsLinked(v bool) {
	d.getOrAdd("c:numFmt").SetAttr("sourceLinked", oxml.XsdBoolean.ToXML(v))
}

// Font returns the character formatting of the labels.
func (d *DataLabels) Font() *Font {
	txPr := d.getOrAdd("c:txPr")
	return &Font{rPr: defRPrIn(txPr)}
}

// Format returns the labels' line and fill formatting.
func (d *DataLabels) Format() *ChartFormat {
	return &ChartFormat{host: d.dLbls, successors: successorsIn(dLblsTagSeq, "c:spPr")}
}

// defRPrIn returns the `a:defRPr` under a `c:txPr`, adding the ancestors it
// needs.
//
// A text-properties element is only valid with a body, a list style and a
// paragraph, so they are created together rather than on demand.
func defRPrIn(txPr *oxml.Element) *oxml.CT_TextCharacterProperties {
	if txPr.Find("a:bodyPr") == nil {
		txPr.AddChild("a:bodyPr", "a:lstStyle", "a:p")
	}
	if txPr.Find("a:lstStyle") == nil {
		txPr.AddChild("a:lstStyle", "a:p")
	}
	p := txPr.GetOrAdd("a:p")
	pPr := p.GetOrAdd("a:pPr", "a:r", "a:endParaRPr")
	return &oxml.CT_TextCharacterProperties{Element: pPr.GetOrAdd("a:defRPr")}
}

// getOrAddSer returns a series child, adding it in schema order if absent.
func (s *ChartSeries) getOrAdd(tag string) *oxml.Element {
	return s.ser.GetOrAdd(tag, successorsIn(serTagSeq, tag)...)
}

// Format returns the series' line and fill formatting.
func (s *ChartSeries) Format() *ChartFormat {
	return &ChartFormat{host: s.ser, successors: successorsIn(serTagSeq, "c:spPr")}
}

// InvertIfNegative reports whether negative bars are drawn in an inverted
// colour.
//
// Absent means true, the schema default.
func (s *ChartSeries) InvertIfNegative() bool {
	elm := s.ser.Find("c:invertIfNegative")
	if elm == nil {
		return true
	}
	return elm.GetDefault("val", "1") == "1"
}

// SetInvertIfNegative sets whether negative bars are drawn inverted.
func (s *ChartSeries) SetInvertIfNegative(v bool) {
	s.getOrAdd("c:invertIfNegative").SetAttr("val", oxml.XsdBoolean.ToXML(v))
}

// Smooth reports whether a line series is drawn as a smooth curve.
func (s *ChartSeries) Smooth() bool {
	elm := s.ser.Find("c:smooth")
	if elm == nil {
		return false
	}
	return elm.GetDefault("val", "0") == "1"
}

// SetSmooth sets whether a line series is drawn as a smooth curve.
func (s *ChartSeries) SetSmooth(v bool) {
	s.getOrAdd("c:smooth").SetAttr("val", oxml.XsdBoolean.ToXML(v))
}

// HasDataLabels reports whether the series has its own data labels.
func (s *ChartSeries) HasDataLabels() bool { return s.ser.Find("c:dLbls") != nil }

// SetHasDataLabels adds or removes the series' own data labels.
func (s *ChartSeries) SetHasDataLabels(v bool) {
	if !v {
		s.ser.RemoveAll("c:dLbls")
		return
	}
	if s.ser.Find("c:dLbls") != nil {
		return
	}
	dLbls := s.getOrAdd("c:dLbls")
	newDLblsInto(dLbls)
	(&DataLabels{dLbls: dLbls}).SetShowValue(true)
}

// DataLabels returns the series' own data labels, which override the plot's.
func (s *ChartSeries) DataLabels() (*DataLabels, error) {
	dLbls := s.ser.Find("c:dLbls")
	if dLbls == nil {
		return nil, &exc.ValueError{
			Msg: "series has no data labels, call SetHasDataLabels(true) first"}
	}
	return &DataLabels{dLbls: dLbls}, nil
}

// Marker returns the series' point marker, used by line, XY and radar charts.
func (s *ChartSeries) Marker() *Marker { return &Marker{marker: s.getOrAdd("c:marker")} }

// Marker is the symbol drawn at each data point.
type Marker struct{ marker *oxml.Element }

// Element returns the underlying `c:marker` element.
func (m *Marker) Element() *oxml.Element { return m.marker }

// Style reports the marker symbol, nil when PowerPoint chooses it.
func (m *Marker) Style() *enum.XL_MARKER_STYLE {
	symbol := m.marker.Find("c:symbol")
	if symbol == nil {
		return nil
	}
	raw, ok := symbol.Get("val")
	if !ok {
		return nil
	}
	v, err := enum.XL_MARKER_STYLE_FromXML(raw)
	if err != nil {
		return nil
	}
	return &v
}

// SetStyle sets the marker symbol; nil restores PowerPoint's choice.
func (m *Marker) SetStyle(v *enum.XL_MARKER_STYLE) error {
	if v == nil {
		m.marker.RemoveAll("c:symbol")
		return nil
	}
	xml, err := v.ToXML()
	if err != nil {
		return err
	}
	m.marker.GetOrAdd("c:symbol", successorsIn(markerTagSeq, "c:symbol")...).
		SetAttr("val", xml)
	return nil
}

// Size reports the marker size in points, nil when PowerPoint chooses it.
func (m *Marker) Size() *int {
	size := m.marker.Find("c:size")
	if size == nil {
		return nil
	}
	raw, ok := size.Get("val")
	if !ok {
		return nil
	}
	v := oxml.ST_MarkerSize.FromXML(raw)
	return &v
}

// SetSize sets the marker size in points, from 2 to 72; nil restores
// PowerPoint's choice.
func (m *Marker) SetSize(v *int) error {
	if v == nil {
		m.marker.RemoveAll("c:size")
		return nil
	}
	if err := oxml.ST_MarkerSize.Validate(*v); err != nil {
		return err
	}
	m.marker.GetOrAdd("c:size", successorsIn(markerTagSeq, "c:size")...).
		SetAttr("val", oxml.ST_MarkerSize.ToXML(*v))
	return nil
}

// Format returns the marker's line and fill formatting.
func (m *Marker) Format() *ChartFormat {
	return &ChartFormat{host: m.marker, successors: successorsIn(markerTagSeq, "c:spPr")}
}
