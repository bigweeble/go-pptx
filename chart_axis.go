package pptx

import (
	"fmt"

	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/oxml"
)

// Ported from pptx/chart/axis.py and pptx/oxml/chart/axis.py.

// The child order of each axis element, from the schema.
//
// A chart axis carries most of its settings as optional child elements, and
// PowerPoint rejects the file outright if they appear out of order. Each new
// child is therefore inserted before the tags that must follow it, which is
// what axisSuccessors computes. The three sequences diverge after `c:crossesAt`,
// so they cannot be collapsed into one.
var (
	catAxTagSeq = []string{
		"c:axId", "c:scaling", "c:delete", "c:axPos", "c:majorGridlines",
		"c:minorGridlines", "c:title", "c:numFmt", "c:majorTickMark",
		"c:minorTickMark", "c:tickLblPos", "c:spPr", "c:txPr", "c:crossAx",
		"c:crosses", "c:crossesAt", "c:auto", "c:lblAlgn", "c:lblOffset",
		"c:tickLblSkip", "c:tickMarkSkip", "c:noMultiLvlLbl", "c:extLst",
	}
	dateAxTagSeq = []string{
		"c:axId", "c:scaling", "c:delete", "c:axPos", "c:majorGridlines",
		"c:minorGridlines", "c:title", "c:numFmt", "c:majorTickMark",
		"c:minorTickMark", "c:tickLblPos", "c:spPr", "c:txPr", "c:crossAx",
		"c:crosses", "c:crossesAt", "c:auto", "c:lblOffset", "c:baseTimeUnit",
		"c:majorUnit", "c:majorTimeUnit", "c:minorUnit", "c:minorTimeUnit",
		"c:extLst",
	}
	valAxTagSeq = []string{
		"c:axId", "c:scaling", "c:delete", "c:axPos", "c:majorGridlines",
		"c:minorGridlines", "c:title", "c:numFmt", "c:majorTickMark",
		"c:minorTickMark", "c:tickLblPos", "c:spPr", "c:txPr", "c:crossAx",
		"c:crosses", "c:crossesAt", "c:crossBetween", "c:majorUnit",
		"c:minorUnit", "c:dispUnits", "c:extLst",
	}
	// scalingTagSeq is the child order of `c:scaling`.
	scalingTagSeq = []string{"c:logBase", "c:orientation", "c:max", "c:min", "c:extLst"}
)

// axisTagSeq returns the child order for an axis element.
func axisTagSeq(axisTag string) []string {
	switch axisTag {
	case "c:dateAx":
		return dateAxTagSeq
	case "c:valAx":
		return valAxTagSeq
	}
	return catAxTagSeq
}

// successorsIn returns the tags that must follow child within seq.
//
// A tag absent from the sequence gets no successors, which appends it last —
// the safe answer for a child this port does not model.
func successorsIn(seq []string, child string) []string {
	for i, tag := range seq {
		if tag == child {
			return seq[i+1:]
		}
	}
	return nil
}

// ChartAxis is the behaviour every chart axis shares.
//
// python-pptx spreads this over _BaseAxis and its three subclasses. Value axes
// carry four extra settings, reachable through AsValueAxis.
type ChartAxis struct {
	xAx *oxml.Element
}

// ValueAxis is an axis with continuous values.
//
// Both axes of an XY or bubble chart are value axes; elsewhere it is the
// vertical one.
type ValueAxis struct{ ChartAxis }

// Element returns the underlying axis element, `c:catAx`, `c:dateAx` or
// `c:valAx`.
func (a *ChartAxis) Element() *oxml.Element { return a.xAx }

// getOrAdd returns an axis child, adding it in schema order if absent.
func (a *ChartAxis) getOrAdd(tag string) *oxml.Element {
	return a.xAx.GetOrAdd(tag, successorsIn(axisTagSeq(a.xAx.Tag), tag)...)
}

// CategoryType reports whether the axis scales by category or by time.
//
// Ported from CategoryAxis.category_type and DateAxis.category_type, which are
// constants on their respective classes. An error is returned for a value axis
// used as the category axis of an XY chart, where python-pptx has no such
// property at all.
func (a *ChartAxis) CategoryType() (enum.XL_CATEGORY_TYPE, error) {
	switch a.xAx.Tag {
	case "c:catAx":
		return enum.XL_CATEGORY_TYPE_CATEGORY_SCALE, nil
	case "c:dateAx":
		return enum.XL_CATEGORY_TYPE_TIME_SCALE, nil
	}
	return 0, &exc.ValueError{Msg: "a value axis has no category type"}
}

// AsValueAxis returns the axis as a ValueAxis, and whether it is one.
//
// Needed because the category axis of an XY or bubble chart is a `c:valAx`, so
// the axis reached through Chart.CategoryAxis may carry the value-axis
// settings.
func (a *ChartAxis) AsValueAxis() (*ValueAxis, bool) {
	if a.xAx.Tag != "c:valAx" {
		return nil, false
	}
	return &ValueAxis{ChartAxis{xAx: a.xAx}}, true
}

// Visible reports whether the axis is displayed.
//
// Ported from _BaseAxis.visible, including its surprising default: an axis with
// no `c:delete` element reads as NOT visible, even though PowerPoint draws one.
// The reference returns False there and this port matches it rather than
// correcting it.
func (a *ChartAxis) Visible() bool {
	del := a.xAx.Find("c:delete")
	if del == nil {
		return false
	}
	return del.GetDefault("val", "1") == "0"
}

// SetVisible shows or hides the axis.
func (a *ChartAxis) SetVisible(v bool) {
	a.getOrAdd("c:delete").SetAttr("val", oxml.XsdBoolean.ToXML(!v))
}

// HasTitle reports whether the axis shows a title.
func (a *ChartAxis) HasTitle() bool { return a.xAx.Find("c:title") != nil }

// SetHasTitle adds or removes the axis title.
func (a *ChartAxis) SetHasTitle(v bool) {
	if !v {
		a.xAx.RemoveAll("c:title")
		return
	}
	if a.xAx.Find("c:title") == nil {
		newAxisTitleInto(a.getOrAdd("c:title"))
	}
}

// AxisTitle returns the axis title, adding one if absent.
//
// Ported from _BaseAxis.axis_title, and destructive in the same way: reading it
// creates the title element. Use HasTitle to test without modifying the chart.
func (a *ChartAxis) AxisTitle() *AxisTitle {
	title := a.xAx.Find("c:title")
	if title == nil {
		title = a.getOrAdd("c:title")
		newAxisTitleInto(title)
	}
	return &AxisTitle{title: title}
}

// HasMajorGridlines reports whether gridlines are drawn at the major ticks.
func (a *ChartAxis) HasMajorGridlines() bool {
	return a.xAx.Find("c:majorGridlines") != nil
}

// SetHasMajorGridlines adds or removes the major gridlines.
func (a *ChartAxis) SetHasMajorGridlines(v bool) {
	if v {
		a.getOrAdd("c:majorGridlines")
		return
	}
	a.xAx.RemoveAll("c:majorGridlines")
}

// HasMinorGridlines reports whether gridlines are drawn at the minor ticks.
func (a *ChartAxis) HasMinorGridlines() bool {
	return a.xAx.Find("c:minorGridlines") != nil
}

// SetHasMinorGridlines adds or removes the minor gridlines.
func (a *ChartAxis) SetHasMinorGridlines(v bool) {
	if v {
		a.getOrAdd("c:minorGridlines")
		return
	}
	a.xAx.RemoveAll("c:minorGridlines")
}

// MajorGridlines returns the major gridlines, adding them if absent.
//
// Destructive in the same way as AxisTitle, and for the same reason: the
// formatting it exposes has nowhere to live until the element exists.
func (a *ChartAxis) MajorGridlines() *MajorGridlines {
	return &MajorGridlines{gridlines: a.getOrAdd("c:majorGridlines")}
}

// tickMark reads a tick-mark child, defaulting to CROSS when absent.
//
// CROSS is the schema default, so python-pptx reports it for a missing element
// and omits the element when it is assigned.
func (a *ChartAxis) tickMark(tag string) enum.XL_TICK_MARK {
	elm := a.xAx.Find(tag)
	if elm == nil {
		return enum.XL_TICK_MARK_CROSS
	}
	raw, ok := elm.Get("val")
	if !ok {
		return enum.XL_TICK_MARK_CROSS
	}
	v, err := enum.XL_TICK_MARK_FromXML(raw)
	if err != nil {
		return enum.XL_TICK_MARK_CROSS
	}
	return v
}

// setTickMark writes a tick-mark child, removing it for the default.
func (a *ChartAxis) setTickMark(tag string, v enum.XL_TICK_MARK) error {
	if err := v.Validate(); err != nil {
		return err
	}
	a.xAx.RemoveAll(tag)
	if v == enum.XL_TICK_MARK_CROSS {
		return nil
	}
	xml, err := v.ToXML()
	if err != nil {
		return err
	}
	a.getOrAdd(tag).SetAttr("val", xml)
	return nil
}

// MajorTickMark reports the style of the major tick marks.
func (a *ChartAxis) MajorTickMark() enum.XL_TICK_MARK { return a.tickMark("c:majorTickMark") }

// SetMajorTickMark sets the style of the major tick marks.
func (a *ChartAxis) SetMajorTickMark(v enum.XL_TICK_MARK) error {
	return a.setTickMark("c:majorTickMark", v)
}

// MinorTickMark reports the style of the minor tick marks.
func (a *ChartAxis) MinorTickMark() enum.XL_TICK_MARK { return a.tickMark("c:minorTickMark") }

// SetMinorTickMark sets the style of the minor tick marks.
func (a *ChartAxis) SetMinorTickMark(v enum.XL_TICK_MARK) error {
	return a.setTickMark("c:minorTickMark", v)
}

// TickLabelPosition reports where the tick labels are drawn.
func (a *ChartAxis) TickLabelPosition() enum.XL_TICK_LABEL_POSITION {
	elm := a.xAx.Find("c:tickLblPos")
	if elm == nil {
		return enum.XL_TICK_LABEL_POSITION_NEXT_TO_AXIS
	}
	raw, ok := elm.Get("val")
	if !ok {
		return enum.XL_TICK_LABEL_POSITION_NEXT_TO_AXIS
	}
	v, err := enum.XL_TICK_LABEL_POSITION_FromXML(raw)
	if err != nil {
		return enum.XL_TICK_LABEL_POSITION_NEXT_TO_AXIS
	}
	return v
}

// SetTickLabelPosition sets where the tick labels are drawn.
func (a *ChartAxis) SetTickLabelPosition(v enum.XL_TICK_LABEL_POSITION) error {
	xml, err := v.ToXML()
	if err != nil {
		return err
	}
	a.getOrAdd("c:tickLblPos").SetAttr("val", xml)
	return nil
}

// TickLabels returns the axis tick labels.
func (a *ChartAxis) TickLabels() *TickLabels { return &TickLabels{axis: a} }

// scaling returns the required `c:scaling` child.
//
// The schema makes it mandatory, so a missing one is corrupt XML rather than a
// state to handle.
func (a *ChartAxis) scaling() *oxml.Element { return a.xAx.MustFind("c:scaling") }

// scalingValue reads a float-valued scaling child, nil when absent.
func (a *ChartAxis) scalingValue(tag string) *float64 {
	elm := a.scaling().Find(tag)
	if elm == nil {
		return nil
	}
	raw, ok := elm.Get("val")
	if !ok {
		return nil
	}
	v := oxml.XsdDouble.FromXML(raw)
	return &v
}

// setScalingValue writes a float-valued scaling child, removing it for nil.
func (a *ChartAxis) setScalingValue(tag string, v *float64) {
	scaling := a.scaling()
	scaling.RemoveAll(tag)
	if v == nil {
		return
	}
	scaling.GetOrAdd(tag, successorsIn(scalingTagSeq, tag)...).
		SetAttr("val", oxml.XsdDouble.ToXML(*v))
}

// MaximumScale is the top of the axis range, nil when PowerPoint computes it.
func (a *ChartAxis) MaximumScale() *float64 { return a.scalingValue("c:max") }

// SetMaximumScale sets the top of the axis range; nil restores automatic.
func (a *ChartAxis) SetMaximumScale(v *float64) { a.setScalingValue("c:max", v) }

// MinimumScale is the bottom of the axis range, nil when PowerPoint computes it.
func (a *ChartAxis) MinimumScale() *float64 { return a.scalingValue("c:min") }

// SetMinimumScale sets the bottom of the axis range; nil restores automatic.
func (a *ChartAxis) SetMinimumScale(v *float64) { a.setScalingValue("c:min", v) }

// ReverseOrder reports whether the axis plots in reverse.
//
// On a category axis this reverses the category order — useful on a horizontal
// bar chart, where the first category otherwise appears at the bottom. On a
// value axis it reverses the direction of increasing value.
func (a *ChartAxis) ReverseOrder() bool {
	orientation := a.scaling().Find("c:orientation")
	if orientation == nil {
		return false
	}
	return orientation.GetDefault("val", "minMax") == "maxMin"
}

// SetReverseOrder sets whether the axis plots in reverse.
func (a *ChartAxis) SetReverseOrder(v bool) {
	scaling := a.scaling()
	scaling.RemoveAll("c:orientation")
	if !v {
		// minMax is the schema default, and python-pptx removes the element
		// rather than writing it out.
		return
	}
	scaling.GetOrAdd("c:orientation", successorsIn(scalingTagSeq, "c:orientation")...).
		SetAttr("val", "maxMin")
}

// Format returns the axis line and fill formatting.
func (a *ChartAxis) Format() *ChartFormat {
	return &ChartFormat{host: a.xAx, successors: successorsIn(axisTagSeq(a.xAx.Tag), "c:spPr")}
}

// Font returns the character formatting of the axis text.
func (a *ChartAxis) Font() *Font { return &Font{rPr: axisDefRPr(a)} }

// axisDefRPr returns the `a:defRPr` under the axis text properties, adding the
// ancestors it needs.
//
// Ported from BaseAxisElement.defRPr.
func axisDefRPr(a *ChartAxis) *oxml.CT_TextCharacterProperties {
	txPr := a.getOrAdd("c:txPr")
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

// Crosses reports where the perpendicular axis crosses this one.
//
// CUSTOM means a specific numeric crossing point is set; read it with CrossesAt.
func (v *ValueAxis) Crosses() (enum.XL_AXIS_CROSSES, error) {
	cross, err := v.crossAxis()
	if err != nil {
		return 0, err
	}
	elm := cross.Find("c:crosses")
	if elm == nil {
		return enum.XL_AXIS_CROSSES_CUSTOM, nil
	}
	raw, ok := elm.Get("val")
	if !ok {
		return enum.XL_AXIS_CROSSES_CUSTOM, nil
	}
	return enum.XL_AXIS_CROSSES_FromXML(raw)
}

// SetCrosses sets where the perpendicular axis crosses this one.
func (v *ValueAxis) SetCrosses(value enum.XL_AXIS_CROSSES) error {
	cross, err := v.crossAxis()
	if err != nil {
		return err
	}
	seq := axisTagSeq(cross.Tag)

	if value == enum.XL_AXIS_CROSSES_CUSTOM {
		// An explicit crossing point already says CUSTOM; replacing it with a
		// zero would silently discard the value the caller set earlier.
		if cross.Find("c:crossesAt") != nil {
			return nil
		}
		cross.RemoveAll("c:crosses", "c:crossesAt")
		cross.GetOrAdd("c:crossesAt", successorsIn(seq, "c:crossesAt")...).
			SetAttr("val", oxml.XsdDouble.ToXML(0.0))
		return nil
	}

	xml, err := value.ToXML()
	if err != nil {
		return err
	}
	cross.RemoveAll("c:crosses", "c:crossesAt")
	cross.GetOrAdd("c:crosses", successorsIn(seq, "c:crosses")...).SetAttr("val", xml)
	return nil
}

// CrossesAt is the value on this axis where the perpendicular axis crosses,
// nil when no explicit point is set.
func (v *ValueAxis) CrossesAt() (*float64, error) {
	cross, err := v.crossAxis()
	if err != nil {
		return nil, err
	}
	elm := cross.Find("c:crossesAt")
	if elm == nil {
		return nil, nil
	}
	raw, ok := elm.Get("val")
	if !ok {
		return nil, nil
	}
	f := oxml.XsdDouble.FromXML(raw)
	return &f, nil
}

// SetCrossesAt sets the value at which the perpendicular axis crosses; nil
// removes the explicit point.
func (v *ValueAxis) SetCrossesAt(value *float64) error {
	cross, err := v.crossAxis()
	if err != nil {
		return err
	}
	cross.RemoveAll("c:crosses", "c:crossesAt")
	if value == nil {
		return nil
	}
	cross.GetOrAdd("c:crossesAt", successorsIn(axisTagSeq(cross.Tag), "c:crossesAt")...).
		SetAttr("val", oxml.XsdDouble.ToXML(*value))
	return nil
}

// crossAxis returns the axis that crosses this one.
//
// The crossing settings live on the *other* axis of the pair, found by matching
// this axis's `c:crossAx` value against the axis ids in the same plot area.
func (v *ValueAxis) crossAxis() (*oxml.Element, error) {
	crossAx := v.xAx.Find("c:crossAx")
	if crossAx == nil {
		return nil, &exc.InvalidXmlError{Msg: "value axis has no c:crossAx element"}
	}
	id, ok := crossAx.Get("val")
	if !ok {
		return nil, &exc.InvalidXmlError{Msg: "c:crossAx has no val attribute"}
	}

	parent := v.xAx.Parent
	if parent == nil {
		return nil, &exc.InvalidXmlError{Msg: "axis element has no parent plot area"}
	}
	for _, child := range parent.Children {
		if child.Kind != oxml.NodeElement || !isAxisTag(child.Tag) {
			continue
		}
		axID := child.Find("c:axId")
		if axID == nil {
			continue
		}
		if val, ok := axID.Get("val"); ok && val == id {
			return child, nil
		}
	}
	return nil, &exc.InvalidXmlError{Msg: "no axis found matching c:crossAx"}
}

// axisUnit reads a positive-double unit child, nil when absent.
func (v *ValueAxis) axisUnit(tag string) *float64 {
	elm := v.xAx.Find(tag)
	if elm == nil {
		return nil
	}
	raw, ok := elm.Get("val")
	if !ok {
		return nil
	}
	f := oxml.ST_AxisUnit.FromXML(raw)
	return &f
}

// setAxisUnit writes a positive-double unit child, removing it for nil.
func (v *ValueAxis) setAxisUnit(tag string, value *float64) error {
	v.xAx.RemoveAll(tag)
	if value == nil {
		return nil
	}
	if err := oxml.ST_AxisUnit.Validate(*value); err != nil {
		return err
	}
	v.getOrAdd(tag).SetAttr("val", oxml.ST_AxisUnit.ToXML(*value))
	return nil
}

// MajorUnit is the spacing between major tick marks, nil for automatic.
func (v *ValueAxis) MajorUnit() *float64 { return v.axisUnit("c:majorUnit") }

// SetMajorUnit sets the spacing between major tick marks; nil restores
// automatic.
func (v *ValueAxis) SetMajorUnit(value *float64) error { return v.setAxisUnit("c:majorUnit", value) }

// MinorUnit is the spacing between minor tick marks, nil for automatic.
func (v *ValueAxis) MinorUnit() *float64 { return v.axisUnit("c:minorUnit") }

// SetMinorUnit sets the spacing between minor tick marks; nil restores
// automatic.
func (v *ValueAxis) SetMinorUnit(value *float64) error { return v.setAxisUnit("c:minorUnit", value) }

// AxisTitle provides access to an axis title's text and formatting.
type AxisTitle struct{ title *oxml.Element }

// Element returns the underlying `c:title` element.
func (t *AxisTitle) Element() *oxml.Element { return t.title }

// titleTagSeq is the child order of `c:title`.
var titleTagSeq = []string{"c:tx", "c:layout", "c:overlay", "c:spPr", "c:txPr", "c:extLst"}

// newAxisTitleInto populates a freshly added `c:title`.
//
// Ported from CT_Title.new_title. An empty title element renders as nothing and
// PowerPoint may drop it, so it is given the same skeleton the reference builds.
func newAxisTitleInto(title *oxml.Element) {
	tx := title.GetOrAdd("c:tx", successorsIn(titleTagSeq, "c:tx")...)
	rich := tx.GetOrAdd("c:rich")
	if rich.Find("a:bodyPr") == nil {
		rich.AddChild("a:bodyPr", "a:lstStyle", "a:p")
	}
	if rich.Find("a:lstStyle") == nil {
		rich.AddChild("a:lstStyle", "a:p")
	}
	if rich.Find("a:p") == nil {
		rich.AddChild("a:p")
	}
	title.GetOrAdd("c:overlay", successorsIn(titleTagSeq, "c:overlay")...).SetAttr("val", "0")
}

// HasTextFrame reports whether the title holds its own text rather than
// inheriting it.
func (t *AxisTitle) HasTextFrame() bool {
	return t.title.Find("c:tx") != nil && t.title.XPathFirst("./c:tx/c:rich") != nil
}

// SetHasTextFrame adds or removes the title's own text.
//
// Removing it makes the title fall back to the axis name PowerPoint derives
// from the data.
func (t *AxisTitle) SetHasTextFrame(v bool) {
	if !v {
		t.title.RemoveAll("c:tx")
		return
	}
	if !t.HasTextFrame() {
		t.title.RemoveAll("c:tx")
		newAxisTitleInto(t.title)
	}
}

// TextFrame returns the title's text, adding the elements to hold it if absent.
func (t *AxisTitle) TextFrame() *TextFrame {
	if !t.HasTextFrame() {
		t.SetHasTextFrame(true)
	}
	rich := t.title.XPathFirst("./c:tx/c:rich")
	return &TextFrame{txBody: &oxml.CT_TextBody{Element: rich}}
}

// Format returns the title's line and fill formatting.
func (t *AxisTitle) Format() *ChartFormat {
	return &ChartFormat{host: t.title, successors: successorsIn(titleTagSeq, "c:spPr")}
}

// MajorGridlines provides access to the formatting of an axis's major
// gridlines.
type MajorGridlines struct{ gridlines *oxml.Element }

// Element returns the underlying `c:majorGridlines` element.
func (g *MajorGridlines) Element() *oxml.Element { return g.gridlines }

// Format returns the gridlines' line and fill formatting.
//
// `c:majorGridlines` holds only `c:spPr` and `c:extLst`, so spPr sorts first.
func (g *MajorGridlines) Format() *ChartFormat {
	return &ChartFormat{host: g.gridlines, successors: []string{"c:extLst"}}
}

// TickLabels provides access to the formatting of an axis's tick labels.
//
// These are the numbers along a value axis, or the category names along a
// category axis.
type TickLabels struct{ axis *ChartAxis }

// Font returns the character formatting of the tick labels.
func (t *TickLabels) Font() *Font { return &Font{rPr: axisDefRPr(t.axis)} }

// NumberFormat is the format string applied to the labels, e.g. "0.00%".
func (t *TickLabels) NumberFormat() string {
	numFmt := t.axis.xAx.Find("c:numFmt")
	if numFmt == nil {
		return ""
	}
	return numFmt.GetDefault("formatCode", "")
}

// SetNumberFormat sets the format string applied to the labels.
//
// Setting a format also unlinks it from the source data, since a format read
// from the workbook would otherwise override the one just assigned.
func (t *TickLabels) SetNumberFormat(v string) {
	numFmt := t.axis.getOrAdd("c:numFmt")
	numFmt.SetAttr("formatCode", v)
	numFmt.SetAttr("sourceLinked", "0")
}

// NumberFormatIsLinked reports whether the label format follows the source
// data's format.
//
// The attribute defaults to absent, which python-pptx reports as False.
func (t *TickLabels) NumberFormatIsLinked() bool {
	numFmt := t.axis.xAx.Find("c:numFmt")
	if numFmt == nil {
		return false
	}
	return numFmt.GetDefault("sourceLinked", "0") == "1"
}

// SetNumberFormatIsLinked sets whether the label format follows the source
// data's format.
func (t *TickLabels) SetNumberFormatIsLinked(v bool) {
	t.axis.getOrAdd("c:numFmt").SetAttr("sourceLinked", oxml.XsdBoolean.ToXML(v))
}

// Offset is the distance between the labels and the axis, as a percentage of
// the label height, from 0 to 1000.
//
// Only a category axis has this setting; it reads as its default of 100 on
// other axis types.
func (t *TickLabels) Offset() int {
	lblOffset := t.axis.xAx.Find("c:lblOffset")
	if lblOffset == nil {
		return 100
	}
	raw, ok := lblOffset.Get("val")
	if !ok {
		return 100
	}
	return oxml.ST_LblOffset.FromXML(raw)
}

// SetOffset sets the distance between the labels and the axis.
//
// An error is returned for a value outside 0..1000, and for an axis type that
// has no such setting, where writing the element would produce a file
// PowerPoint rejects.
func (t *TickLabels) SetOffset(v int) error {
	if t.axis.xAx.Tag != "c:catAx" && t.axis.xAx.Tag != "c:dateAx" {
		return &exc.ValueError{Msg: "only a category or date axis has a label offset"}
	}
	if err := oxml.ST_LblOffset.Validate(v); err != nil {
		return err
	}
	t.axis.getOrAdd("c:lblOffset").SetAttr("val", oxml.ST_LblOffset.ToXML(v))
	return nil
}

// ChartFormat provides the line and fill formatting of a chart element.
//
// Ported from ChartFormat, which wraps any element that can hold a `c:spPr`.
// The successors differ per host element, so they travel with the value.
type ChartFormat struct {
	host       *oxml.Element
	successors []string
}

// spPr returns the host's `c:spPr`, adding it in schema order if absent.
func (f *ChartFormat) spPr() *oxml.CT_ShapeProperties {
	return &oxml.CT_ShapeProperties{Element: f.host.GetOrAdd("c:spPr", f.successors...)}
}

// Fill returns the element's fill.
func (f *ChartFormat) Fill() *FillFormat { return &FillFormat{host: f.spPr()} }

// Line returns the element's outline.
func (f *ChartFormat) Line() *LineFormat { return &LineFormat{spPr: f.spPr()} }

// isAxisTag reports whether tag names a chart axis element.
func isAxisTag(tag string) bool {
	return tag == "c:catAx" || tag == "c:valAx" || tag == "c:dateAx"
}

// plotArea returns the chart's `c:plotArea`, or nil.
func (c *Chart) plotArea() *oxml.Element {
	return c.chartSpace.XPathFirst("./c:chart/c:plotArea")
}

// axesByTag returns the plot area's axis elements with the given tag.
func (c *Chart) axesByTag(tag string) []*oxml.Element {
	area := c.plotArea()
	if area == nil {
		return nil
	}
	var out []*oxml.Element
	for _, child := range area.Children {
		if child.Kind == oxml.NodeElement && child.Tag == tag {
			out = append(out, child)
		}
	}
	return out
}

// CategoryAxis returns the chart's category axis.
//
// Ported from Chart.category_axis, including its fallback order: a category
// axis, else a date axis, else a value axis — the last covering XY and bubble
// charts, whose horizontal axis is a value axis. A pie chart has no axes at
// all and returns an error.
//
// Where the axis turns out to be a value axis, AsValueAxis reaches the
// settings that only value axes have.
func (c *Chart) CategoryAxis() (*ChartAxis, error) {
	for _, tag := range []string{"c:catAx", "c:dateAx", "c:valAx"} {
		if axes := c.axesByTag(tag); len(axes) > 0 {
			return &ChartAxis{xAx: axes[0]}, nil
		}
	}
	return nil, &exc.ValueError{Msg: "chart has no category axis"}
}

// ValueAxis returns the chart's value axis.
//
// On an XY or bubble chart, whose axes are both value axes, this is the
// vertical one — the second in document order, matching the reference.
func (c *Chart) ValueAxis() (*ValueAxis, error) {
	axes := c.axesByTag("c:valAx")
	if len(axes) == 0 {
		return nil, &exc.ValueError{Msg: "chart has no value axis"}
	}
	// With two value axes the first is the horizontal one.
	idx := 0
	if len(axes) > 1 {
		idx = 1
	}
	return &ValueAxis{ChartAxis{xAx: axes[idx]}}, nil
}

// chartSpaceTagSeq is the child order of `c:chartSpace`.
var chartSpaceTagSeq = []string{
	"c:date1904", "c:lang", "c:roundedCorners", "c:style", "c:clrMapOvr",
	"c:pivotSource", "c:protection", "c:chart", "c:spPr", "c:txPr",
	"c:externalData", "c:printSettings", "c:userShapes", "c:extLst",
}

// ChartStyle is the index of the chart's style in PowerPoint's style gallery,
// 1 to 48, or nil when no explicit style is set.
func (c *Chart) ChartStyle() *int {
	style := c.chartSpace.Find("c:style")
	if style == nil {
		return nil
	}
	raw, ok := style.Get("val")
	if !ok {
		return nil
	}
	v := oxml.ST_Style.FromXML(raw)
	return &v
}

// SetChartStyle sets the chart's style index; nil removes it, restoring the
// default style.
func (c *Chart) SetChartStyle(v *int) error {
	c.chartSpace.RemoveAll("c:style")
	if v == nil {
		return nil
	}
	if err := oxml.ST_Style.Validate(*v); err != nil {
		return err
	}
	c.chartSpace.GetOrAdd("c:style", successorsIn(chartSpaceTagSeq, "c:style")...).
		SetAttr("val", oxml.ST_Style.ToXML(*v))
	return nil
}

// Font returns the character formatting applied to the chart as a whole,
// which every element without its own font inherits.
func (c *Chart) Font() *Font {
	txPr := c.chartSpace.GetOrAdd("c:txPr", successorsIn(chartSpaceTagSeq, "c:txPr")...)
	return &Font{rPr: defRPrIn(txPr)}
}

// Legend detail, ported from pptx/chart/legend.py.

// legendTagSeq is the child order of `c:legend`.
var legendTagSeq = []string{
	"c:legendPos", "c:legendEntry", "c:layout", "c:overlay", "c:spPr",
	"c:txPr", "c:extLst",
}

// manualLayoutTagSeq is the child order of `c:manualLayout`.
var manualLayoutTagSeq = []string{
	"c:layoutTarget", "c:xMode", "c:yMode", "c:wMode", "c:hMode",
	"c:x", "c:y", "c:w", "c:h", "c:extLst",
}

// Legend exposes the chart legend's placement and formatting.
type Legend struct{ legend *oxml.Element }

// Legend returns the chart's legend, or nil when it has none.
//
// Unlike the axis accessors this does not create the element: a legend is
// visible, and adding one as a side effect of reading would change the picture.
// Add one with SetHasLegend.
func (c *Chart) Legend() *Legend {
	legend := c.chartSpace.XPathFirst("./c:chart/c:legend")
	if legend == nil {
		return nil
	}
	return &Legend{legend: legend}
}

// Element returns the underlying `c:legend` element.
func (l *Legend) Element() *oxml.Element { return l.legend }

// IncludeInLayout reports whether the legend sits inside the plot area, where
// it may be drawn over the chart itself.
//
// An absent `c:overlay` means true, which is the schema default.
func (l *Legend) IncludeInLayout() bool {
	overlay := l.legend.Find("c:overlay")
	if overlay == nil {
		return true
	}
	return overlay.GetDefault("val", "1") == "1"
}

// SetIncludeInLayout sets whether the legend sits inside the plot area.
func (l *Legend) SetIncludeInLayout(v bool) {
	l.legend.GetOrAdd("c:overlay", successorsIn(legendTagSeq, "c:overlay")...).
		SetAttr("val", oxml.XsdBoolean.ToXML(v))
}

// HorzOffset is how far the legend is shifted from its default position, as a
// fraction of the chart width from -1.0 to 1.0.
//
// Negative values move it left. Zero means no manual placement, and is what an
// absent or non-factor layout reports.
func (l *Legend) HorzOffset() float64 {
	x := l.legend.XPathFirst("./c:layout/c:manualLayout/c:x")
	mode := l.legend.XPathFirst("./c:layout/c:manualLayout/c:xMode")
	if x == nil || mode == nil {
		return 0
	}
	// A mode other than "factor" places the legend by some other measure, so
	// the x value is not an offset and reads as none.
	if mode.GetDefault("val", "factor") != "factor" {
		return 0
	}
	raw, ok := x.Get("val")
	if !ok {
		return 0
	}
	return oxml.XsdDouble.FromXML(raw)
}

// SetHorzOffset shifts the legend from its default position.
//
// Zero removes the manual layout rather than writing an offset of nothing,
// which is what returns the legend to its automatic position.
func (l *Legend) SetHorzOffset(v float64) error {
	if v < -1.0 || v > 1.0 {
		return &exc.ValueError{Msg: fmt.Sprintf(
			"legend offset must be between -1.0 and 1.0, got %v", v)}
	}

	layout := l.legend.GetOrAdd("c:layout", successorsIn(legendTagSeq, "c:layout")...)
	if v == 0 {
		layout.RemoveAll("c:manualLayout")
		return nil
	}

	manual := layout.GetOrAdd("c:manualLayout")
	manual.GetOrAdd("c:xMode", successorsIn(manualLayoutTagSeq, "c:xMode")...).
		SetAttr("val", "factor")
	manual.GetOrAdd("c:x", successorsIn(manualLayoutTagSeq, "c:x")...).
		SetAttr("val", oxml.XsdDouble.ToXML(v))
	return nil
}

// Font returns the character formatting of the legend text.
func (l *Legend) Font() *Font {
	txPr := l.legend.GetOrAdd("c:txPr", successorsIn(legendTagSeq, "c:txPr")...)
	return &Font{rPr: defRPrIn(txPr)}
}

// chartTitleTagSeq is the child order of `c:title`, shared with an axis title.
//
// The reference notes that ChartTitle and AxisTitle are essentially identical
// and could share a base class; they do here, since the element is the same.

// ChartTitle returns the chart's title, adding one if absent.
//
// Destructive in the same way as an axis title: reading it creates the element.
// Use HasTitle to test without modifying the chart.
//
// This is the object form of Title and SetTitle, which read and write the text
// alone. It reaches the title's formatting and its individual runs.
func (c *Chart) ChartTitle() (*AxisTitle, error) {
	chart := c.chartSpace.XPathFirst("./c:chart")
	if chart == nil {
		return nil, &exc.InvalidXmlError{Msg: "chart space has no c:chart element"}
	}

	title := chart.Find("c:title")
	if title == nil {
		title = chart.InsertElementBefore(oxml.NewElement("c:title"),
			"c:autoTitleDeleted", "c:plotArea")
		newAxisTitleInto(title)
		// A title added while autoTitleDeleted says otherwise stays hidden.
		if atd := chart.Find("c:autoTitleDeleted"); atd != nil {
			atd.SetAttr("val", "0")
		}
	}
	return &AxisTitle{title: title}, nil
}
