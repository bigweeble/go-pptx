package pptx

import (
	"fmt"
	"strconv"

	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/oxml"
)

// Ported from pptx/chart/point.py and the per-point half of
// pptx/chart/datalabel.py.

// A point is not an element in its own right. Formatting one means adding a
// `c:dPt` to the series carrying the point's index, and labelling one means
// adding a `c:dLbl` to the series' `c:dLbls`. Both are looked up by their
// `c:idx` child rather than by position, because a series carries entries only
// for the points that have been customized.

// dPtTagSeq is the child order of `c:dPt`.
var dPtTagSeq = []string{
	"c:idx", "c:invertIfNegative", "c:marker", "c:bubble3D", "c:explosion",
	"c:spPr", "c:pictureOptions", "c:extLst",
}

// dLblTagSeq is the child order of `c:dLbl`.
var dLblTagSeq = []string{
	"c:idx", "c:layout", "c:tx", "c:numFmt", "c:spPr", "c:txPr", "c:dLblPos",
	"c:showLegendKey", "c:showVal", "c:showCatName", "c:showSerName",
	"c:showPercent", "c:showBubbleSize", "c:separator", "c:extLst",
}

// ChartPoints is the data points of one series.
type ChartPoints struct{ ser *oxml.Element }

// Points returns the series' data points.
func (s *ChartSeries) Points() *ChartPoints { return &ChartPoints{ser: s.ser} }

// Len returns the number of data points in the series.
//
// The count comes from the cached point counts in the series' value elements,
// as the reference does: an XY point needs both an X and a Y, and a bubble
// point a size as well, so the shortest of them is the number of points that
// can actually be plotted.
func (p *ChartPoints) Len() int {
	if n, ok := ptCount(p.ser, "c:cat"); ok {
		return n
	}

	x, hasX := ptCount(p.ser, "c:xVal")
	y, hasY := ptCount(p.ser, "c:yVal")
	if !hasX || !hasY {
		if n, ok := ptCount(p.ser, "c:val"); ok {
			return n
		}
		return 0
	}
	n := min(x, y)
	if size, ok := ptCount(p.ser, "c:bubbleSize"); ok {
		n = min(n, size)
	}
	return n
}

// ptCount reads the cached `c:ptCount` under one of a series' value elements.
func ptCount(ser *oxml.Element, tag string) (int, bool) {
	vals := ser.XPathStrings("./" + tag + "//c:ptCount/@val")
	if len(vals) == 0 {
		return 0, false
	}
	n, err := strconv.Atoi(vals[0])
	if err != nil {
		return 0, false
	}
	return n, true
}

// At returns the data point at idx.
func (p *ChartPoints) At(idx int) (*ChartPoint, error) {
	if idx < 0 || idx >= p.Len() {
		return nil, &exc.ValueError{Msg: fmt.Sprintf(
			"point index %d out of range; the series has %d points", idx, p.Len())}
	}
	return &ChartPoint{ser: p.ser, idx: idx}, nil
}

// ChartPoint is one data point of a series.
//
// Formatting a point overrides whatever the series sets, which is how a single
// bar or slice is given its own colour.
type ChartPoint struct {
	ser *oxml.Element
	idx int
}

// Index returns the point's position within its series.
func (p *ChartPoint) Index() int { return p.idx }

// findByIdx returns the child with the given tag whose `c:idx` matches idx.
//
// Entries exist only for customized points, so this is a search by index value
// rather than by position among the children.
func findByIdx(parent *oxml.Element, tag string, idx int) *oxml.Element {
	for _, child := range parent.FindAll(tag) {
		i := child.Find("c:idx")
		if i == nil {
			continue
		}
		if v, ok := i.Get("val"); ok && v == strconv.Itoa(idx) {
			return child
		}
	}
	return nil
}

// idxValOf returns a `c:idx` child's value, and whether it has one.
func idxValOf(elm *oxml.Element) (int, bool) {
	i := elm.Find("c:idx")
	if i == nil {
		return 0, false
	}
	v, ok := i.Get("val")
	if !ok {
		return 0, false
	}
	n, err := strconv.Atoi(v)
	return n, err == nil
}

// insertByIdx inserts elm among parent's children of the same tag, keeping them
// in increasing index order.
//
// PowerPoint tolerates unordered entries in some places and not others, and the
// reference orders them, so this does too rather than appending.
func insertByIdx(parent, elm *oxml.Element, tag string, idx int, successors []string) {
	for _, sibling := range parent.FindAll(tag) {
		if v, ok := idxValOf(sibling); ok && v > idx {
			sibling.AddPrevious(elm)
			return
		}
	}
	siblings := parent.FindAll(tag)
	if len(siblings) > 0 {
		siblings[len(siblings)-1].AddNext(elm)
		return
	}
	parent.InsertElementBefore(elm, successors...)
}

// getOrAddDPt returns the point's `c:dPt`, adding it if absent.
func (p *ChartPoint) getOrAddDPt() *oxml.Element {
	if dPt := findByIdx(p.ser, "c:dPt", p.idx); dPt != nil {
		return dPt
	}
	dPt := oxml.NewElement("c:dPt")
	dPt.AddChild("c:idx").SetAttr("val", strconv.Itoa(p.idx))
	insertByIdx(p.ser, dPt, "c:dPt", p.idx, successorsIn(serTagSeq, "c:dPt"))
	return dPt
}

// Format returns the point's line and fill formatting.
func (p *ChartPoint) Format() *ChartFormat {
	return &ChartFormat{
		host: p.getOrAddDPt(), successors: successorsIn(dPtTagSeq, "c:spPr")}
}

// Marker returns the point's marker, overriding the series' own.
func (p *ChartPoint) Marker() *Marker {
	dPt := p.getOrAddDPt()
	return &Marker{marker: dPt.GetOrAdd("c:marker", successorsIn(dPtTagSeq, "c:marker")...)}
}

// DataLabel returns the label on this data point.
func (p *ChartPoint) DataLabel() *ChartDataLabel {
	return &ChartDataLabel{ser: p.ser, idx: p.idx}
}

// ChartDataLabel is the label on one data point.
//
// Distinct from DataLabels, which governs a whole plot or series: this one
// overrides those for a single point, and is how one bar is annotated
// differently from the rest.
type ChartDataLabel struct {
	ser *oxml.Element
	idx int
}

// dLbl returns the point's `c:dLbl`, or nil when it has none.
func (d *ChartDataLabel) dLbl() *oxml.Element {
	dLbls := d.ser.Find("c:dLbls")
	if dLbls == nil {
		return nil
	}
	return findByIdx(dLbls, "c:dLbl", d.idx)
}

// getOrAddDLbl returns the point's `c:dLbl`, adding it if absent.
//
// The new element gets the same sizeable default subtree PowerPoint writes when
// a label is customized through the UI. A bare `c:dLbl` is not enough: the
// reference notes that without the idx and the show flags, changes may not be
// visible and the file may fail to open.
func (d *ChartDataLabel) getOrAddDLbl() *oxml.Element {
	dLbls := d.ser.GetOrAdd("c:dLbls", successorsIn(serTagSeq, "c:dLbls")...)
	if dLbls.Find("c:showLegendKey") == nil && dLbls.Find("c:dLbl") == nil {
		newDLblsInto(dLbls)
	}
	if dLbl := findByIdx(dLbls, "c:dLbl", d.idx); dLbl != nil {
		return dLbl
	}

	dLbl := oxml.NewElement("c:dLbl")
	dLbl.AddChild("c:idx").SetAttr("val", strconv.Itoa(d.idx))
	dLbl.AddChild("c:spPr")
	txPr := dLbl.AddChild("c:txPr")
	txPr.AddChild("a:bodyPr")
	txPr.AddChild("a:lstStyle")
	txPr.AddChild("a:p").AddChild("a:pPr").AddChild("a:defRPr")
	for _, tag := range []string{
		"c:showLegendKey", "c:showVal", "c:showCatName",
		"c:showSerName", "c:showPercent", "c:showBubbleSize",
	} {
		val := "0"
		if tag == "c:showVal" {
			// A customized label with nothing switched on renders as nothing,
			// which looks like the customization failed.
			val = "1"
		}
		dLbl.AddChild(tag).SetAttr("val", val)
	}

	insertByIdx(dLbls, dLbl, "c:dLbl", d.idx, successorsIn(dLblsTagSeq, "c:dLbl"))
	return dLbl
}

// Position reports where this label sits relative to its point, nil when
// PowerPoint chooses.
func (d *ChartDataLabel) Position() *enum.XL_DATA_LABEL_POSITION {
	dLbl := d.dLbl()
	if dLbl == nil {
		return nil
	}
	dLblPos := dLbl.Find("c:dLblPos")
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

// SetPosition sets where this label sits; nil restores PowerPoint's choice.
//
// Clearing a position on a point that has no label does nothing rather than
// creating one, since adding an element in order to remove part of it would
// leave the file changed by a no-op.
func (d *ChartDataLabel) SetPosition(v *enum.XL_DATA_LABEL_POSITION) error {
	if v == nil {
		if dLbl := d.dLbl(); dLbl != nil {
			dLbl.RemoveAll("c:dLblPos")
		}
		return nil
	}
	xml, err := v.ToXML()
	if err != nil {
		return err
	}
	dLbl := d.getOrAddDLbl()
	dLbl.GetOrAdd("c:dLblPos", successorsIn(dLblTagSeq, "c:dLblPos")...).
		SetAttr("val", xml)
	return nil
}

// HasTextFrame reports whether the label carries its own text rather than the
// value PowerPoint would insert.
func (d *ChartDataLabel) HasTextFrame() bool {
	dLbl := d.dLbl()
	if dLbl == nil {
		return false
	}
	return dLbl.XPathFirst("./c:tx/c:rich") != nil
}

// SetHasTextFrame adds or removes the label's own text.
func (d *ChartDataLabel) SetHasTextFrame(v bool) {
	if !v {
		if dLbl := d.dLbl(); dLbl != nil {
			for _, tx := range dLbl.FindAll("c:tx") {
				if tx.Find("c:rich") != nil {
					dLbl.Remove(tx)
				}
			}
		}
		return
	}
	d.getOrAddRich()
}

// getOrAddRich returns the `c:rich` holding the label's text, adding it and its
// ancestors if absent.
func (d *ChartDataLabel) getOrAddRich() *oxml.Element {
	dLbl := d.getOrAddDLbl()

	// A `c:dLbl` carrying both a `c:tx` and a `c:spPr` or `c:txPr` triggers a
	// PowerPoint bug that refuses to save the file, on bubble charts in
	// particular. The reference removes them here and so does this.
	dLbl.RemoveAll("c:spPr", "c:txPr")

	tx := dLbl.GetOrAdd("c:tx", successorsIn(dLblTagSeq, "c:tx")...)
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
	return rich
}

// TextFrame returns the label's text, adding the elements to hold it if absent.
func (d *ChartDataLabel) TextFrame() *TextFrame {
	return &TextFrame{txBody: &oxml.CT_TextBody{Element: d.getOrAddRich()}}
}

// Font returns the character formatting of the label's automatically inserted
// text, such as the point's value.
//
// Text the caller sets through TextFrame is formatted by the fonts on its runs
// instead, since a run carries its own properties.
func (d *ChartDataLabel) Font() *Font {
	dLbl := d.getOrAddDLbl()
	txPr := dLbl.GetOrAdd("c:txPr", successorsIn(dLblTagSeq, "c:txPr")...)
	return &Font{rPr: defRPrIn(txPr)}
}
