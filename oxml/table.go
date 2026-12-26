package oxml

import (
	"fmt"

	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/util"
)

// Ported from pptx/oxml/table.py.

// tableSeq is CT_Table's child sequence.
var tableSeq = []string{"a:tblPr", "a:tblGrid", "a:tr"}

// defaultTableStyleID is the GUID of PowerPoint's default table style.
//
// python-pptx notes this as a "working hypothesis"; it is what PowerPoint
// itself writes for a default-styled table, and a table with no style id
// renders unstyled.
const defaultTableStyleID = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"

// CT_Table is an `a:tbl` element.
type CT_Table struct{ *Element }

// AsTable wraps an `a:tbl` element.
func AsTable(e *Element) *CT_Table { return &CT_Table{e} }

// TblPr returns the `a:tblPr` child, or nil.
func (e *CT_Table) TblPr() *CT_TableProperties {
	if n := e.Find("a:tblPr"); n != nil {
		return &CT_TableProperties{n}
	}
	return nil
}

// GetOrAddTblPr returns the `a:tblPr` child, adding it if absent.
func (e *CT_Table) GetOrAddTblPr() *CT_TableProperties {
	return &CT_TableProperties{e.GetOrAdd("a:tblPr", tableSeq[1:]...)}
}

// TblGrid returns the required `a:tblGrid` child.
func (e *CT_Table) TblGrid() *CT_TableGrid {
	return &CT_TableGrid{e.MustFind("a:tblGrid")}
}

// TrLst returns the `a:tr` children in document order.
func (e *CT_Table) TrLst() []*CT_TableRow {
	nodes := e.FindAll("a:tr")
	out := make([]*CT_TableRow, 0, len(nodes))
	for _, n := range nodes {
		out = append(out, &CT_TableRow{n})
	}
	return out
}

// AddTr appends a row of the given height.
func (e *CT_Table) AddTr(height util.Length) *CT_TableRow {
	tr := e.AddChild("a:tr")
	tr.SetAttr("h", ST_Coordinate.ToXML(height))
	return &CT_TableRow{tr}
}

// Tc returns the cell at the given row and column.
func (e *CT_Table) Tc(rowIdx, colIdx int) *CT_TableCell {
	return e.TrLst()[rowIdx].TcLst()[colIdx]
}

// boolProp reads one of the boolean flags on `a:tblPr`, defaulting to false
// when either the attribute or the element is absent.
func (e *CT_Table) boolProp(name string) bool {
	tblPr := e.TblPr()
	if tblPr == nil {
		return false
	}
	if v, ok := tblPr.Get(name); ok {
		return XsdBoolean.FromXML(v)
	}
	return false
}

// setBoolProp writes one of the boolean flags, removing the attribute when
// false so the schema default applies.
func (e *CT_Table) setBoolProp(name string, v bool) {
	tblPr := e.GetOrAddTblPr()
	if !v {
		tblPr.DelAttr(name)
		return
	}
	tblPr.SetAttr(name, XsdBoolean.ToXML(v))
}

// FirstRow reports whether the first row is styled as a header.
func (e *CT_Table) FirstRow() bool { return e.boolProp("firstRow") }

// SetFirstRow sets header styling for the first row.
func (e *CT_Table) SetFirstRow(v bool) { e.setBoolProp("firstRow", v) }

// FirstCol reports whether the first column is styled as a header.
func (e *CT_Table) FirstCol() bool { return e.boolProp("firstCol") }

// SetFirstCol sets header styling for the first column.
func (e *CT_Table) SetFirstCol(v bool) { e.setBoolProp("firstCol", v) }

// LastRow reports whether the last row is styled as a total row.
func (e *CT_Table) LastRow() bool { return e.boolProp("lastRow") }

// SetLastRow sets total-row styling.
func (e *CT_Table) SetLastRow(v bool) { e.setBoolProp("lastRow", v) }

// LastCol reports whether the last column is styled as a total column.
func (e *CT_Table) LastCol() bool { return e.boolProp("lastCol") }

// SetLastCol sets total-column styling.
func (e *CT_Table) SetLastCol(v bool) { e.setBoolProp("lastCol", v) }

// BandRow reports whether rows are banded.
func (e *CT_Table) BandRow() bool { return e.boolProp("bandRow") }

// SetBandRow sets row banding.
func (e *CT_Table) SetBandRow(v bool) { e.setBoolProp("bandRow", v) }

// BandCol reports whether columns are banded.
func (e *CT_Table) BandCol() bool { return e.boolProp("bandCol") }

// SetBandCol sets column banding.
func (e *CT_Table) SetBandCol(v bool) { e.setBoolProp("bandCol", v) }

// NewTbl returns a new `a:tbl` with the given shape, sized to fit width by
// height.
//
// Column widths and row heights divide evenly, with the last of each absorbing
// the rounding remainder so the table's total size is exact — python-pptx does
// the same, and without it a 3-column table of 10000 EMU would come out
// 9999 EMU wide.
func NewTbl(rows, cols int, width, height util.Length, tableStyleID string) *CT_Table {
	if tableStyleID == "" {
		tableStyleID = defaultTableStyleID
	}

	xml := fmt.Sprintf(`<a:tbl %s>
  <a:tblPr firstRow="1" bandRow="1">
    <a:tableStyleId>%s</a:tableStyleId>
  </a:tblPr>
  <a:tblGrid/>
</a:tbl>`, NSDecls("a"), escapeText(tableStyleID))

	tbl := AsTable(mustParseFragment(xml))

	colWidth := int64(width) / int64(cols)
	for col := 0; col < cols; col++ {
		w := colWidth
		if col == cols-1 {
			w = int64(width) - int64(cols-1)*colWidth
		}
		tbl.TblGrid().AddGridCol(util.Length(w))
	}

	rowHeight := int64(height) / int64(rows)
	for row := 0; row < rows; row++ {
		h := rowHeight
		if row == rows-1 {
			h = int64(height) - int64(rows-1)*rowHeight
		}
		tr := tbl.AddTr(util.Length(h))
		for col := 0; col < cols; col++ {
			tr.AddTc()
		}
	}
	return tbl
}

// CT_TableProperties is an `a:tblPr` element.
type CT_TableProperties struct{ *Element }

// CT_TableGrid is an `a:tblGrid` element.
type CT_TableGrid struct{ *Element }

// GridColLst returns the `a:gridCol` children in document order.
func (e *CT_TableGrid) GridColLst() []*CT_TableCol {
	nodes := e.FindAll("a:gridCol")
	out := make([]*CT_TableCol, 0, len(nodes))
	for _, n := range nodes {
		out = append(out, &CT_TableCol{n})
	}
	return out
}

// AddGridCol appends a column of the given width.
func (e *CT_TableGrid) AddGridCol(w util.Length) *CT_TableCol {
	col := e.AddChild("a:gridCol")
	col.SetAttr("w", ST_Coordinate.ToXML(w))
	return &CT_TableCol{col}
}

// CT_TableCol is an `a:gridCol` element.
type CT_TableCol struct{ *Element }

// W is the required column width.
func (e *CT_TableCol) W() util.Length { return ST_Coordinate.FromXML(e.MustGet("w")) }

// SetW sets the column width.
func (e *CT_TableCol) SetW(v util.Length) { e.SetAttr("w", ST_Coordinate.ToXML(v)) }

// CT_TableRow is an `a:tr` element.
type CT_TableRow struct{ *Element }

// H is the required row height.
func (e *CT_TableRow) H() util.Length { return ST_Coordinate.FromXML(e.MustGet("h")) }

// SetH sets the row height.
func (e *CT_TableRow) SetH(v util.Length) { e.SetAttr("h", ST_Coordinate.ToXML(v)) }

// TcLst returns the `a:tc` children in document order.
func (e *CT_TableRow) TcLst() []*CT_TableCell {
	nodes := e.FindAll("a:tc")
	out := make([]*CT_TableCell, 0, len(nodes))
	for _, n := range nodes {
		out = append(out, &CT_TableCell{n})
	}
	return out
}

// AddTc appends an empty cell.
//
// A cell must carry a text body even when empty, so the new `a:tc` is seeded
// with one.
func (e *CT_TableRow) AddTc() *CT_TableCell {
	tc := e.AddChild("a:tc", "a:extLst")
	tc.Append(NewATxBody().Element)
	tc.Append(NewElement("a:tcPr"))
	return &CT_TableCell{tc}
}

// tableCellSeq is CT_TableCell's child sequence.
var tableCellSeq = []string{"a:txBody", "a:tcPr", "a:extLst"}

// CT_TableCell is an `a:tc` element.
type CT_TableCell struct{ *Element }

// TxBody returns the cell's text body, or nil.
func (e *CT_TableCell) TxBody() *CT_TextBody {
	if n := e.Find("a:txBody"); n != nil {
		return &CT_TextBody{n}
	}
	return nil
}

// GetOrAddTxBody returns the cell's text body, adding one if absent.
func (e *CT_TableCell) GetOrAddTxBody() *CT_TextBody {
	if tx := e.TxBody(); tx != nil {
		return tx
	}
	body := NewATxBody()
	e.InsertElementBefore(body.Element, tableCellSeq[1:]...)
	return body
}

// TcPr returns the `a:tcPr` child, or nil.
func (e *CT_TableCell) TcPr() *CT_TableCellProperties {
	if n := e.Find("a:tcPr"); n != nil {
		return &CT_TableCellProperties{n}
	}
	return nil
}

// GetOrAddTcPr returns the `a:tcPr` child, adding it if absent.
func (e *CT_TableCell) GetOrAddTcPr() *CT_TableCellProperties {
	return &CT_TableCellProperties{e.GetOrAdd("a:tcPr", tableCellSeq[2:]...)}
}

// GridSpan is how many columns this cell spans, 1 when unmerged.
func (e *CT_TableCell) GridSpan() int {
	if v, ok := e.Get("gridSpan"); ok {
		return XsdInt.FromXML(v)
	}
	return 1
}

// SetGridSpan sets the column span, removing the attribute at the default of 1.
func (e *CT_TableCell) SetGridSpan(v int) {
	if v == 1 {
		e.DelAttr("gridSpan")
		return
	}
	e.SetAttr("gridSpan", XsdInt.ToXML(v))
}

// RowSpan is how many rows this cell spans, 1 when unmerged.
func (e *CT_TableCell) RowSpan() int {
	if v, ok := e.Get("rowSpan"); ok {
		return XsdInt.FromXML(v)
	}
	return 1
}

// SetRowSpan sets the row span, removing the attribute at the default of 1.
func (e *CT_TableCell) SetRowSpan(v int) {
	if v == 1 {
		e.DelAttr("rowSpan")
		return
	}
	e.SetAttr("rowSpan", XsdInt.ToXML(v))
}

// HMerge reports whether this cell is spanned by one to its left.
func (e *CT_TableCell) HMerge() bool {
	if v, ok := e.Get("hMerge"); ok {
		return XsdBoolean.FromXML(v)
	}
	return false
}

// SetHMerge marks the cell as spanned horizontally.
func (e *CT_TableCell) SetHMerge(v bool) {
	if !v {
		e.DelAttr("hMerge")
		return
	}
	e.SetAttr("hMerge", XsdBoolean.ToXML(v))
}

// VMerge reports whether this cell is spanned by one above it.
func (e *CT_TableCell) VMerge() bool {
	if v, ok := e.Get("vMerge"); ok {
		return XsdBoolean.FromXML(v)
	}
	return false
}

// SetVMerge marks the cell as spanned vertically.
func (e *CT_TableCell) SetVMerge(v bool) {
	if !v {
		e.DelAttr("vMerge")
		return
	}
	e.SetAttr("vMerge", XsdBoolean.ToXML(v))
}

// IsMergeOrigin reports whether this cell is the top-left of a merged range.
func (e *CT_TableCell) IsMergeOrigin() bool {
	// Other cells along the top and left edges carry a span too.
	return (e.GridSpan() > 1 && !e.VMerge()) || (e.RowSpan() > 1 && !e.HMerge())
}

// IsSpanned reports whether this cell is covered by a merge originating
// elsewhere.
func (e *CT_TableCell) IsSpanned() bool { return e.HMerge() || e.VMerge() }

// tcPrFillSuccessors follow the fill group inside `a:tcPr`.
var tcPrFillSuccessors = []string{
	"a:headers", "a:extLst",
}

// CT_TableCellProperties is an `a:tcPr` element.
type CT_TableCellProperties struct{ *Element }

// Anchor is the vertical text anchor, or nil when inherited.
func (e *CT_TableCellProperties) Anchor() *enum.MSO_VERTICAL_ANCHOR {
	v, ok := e.Get("anchor")
	if !ok {
		return nil
	}
	a, err := enum.MSO_VERTICAL_ANCHOR_FromXML(v)
	if err != nil {
		return nil
	}
	return &a
}

// SetAnchor sets the vertical text anchor.
func (e *CT_TableCellProperties) SetAnchor(v enum.MSO_VERTICAL_ANCHOR) error {
	s, err := v.ToXML()
	if err != nil {
		return err
	}
	e.SetAttr("anchor", s)
	return nil
}

func (e *CT_TableCellProperties) margin(name string, def util.Length) util.Length {
	if v, ok := e.Get(name); ok {
		return ST_Coordinate.FromXML(v)
	}
	return def
}

func (e *CT_TableCellProperties) setMargin(name string, v util.Length) {
	e.SetAttr(name, ST_Coordinate.ToXML(v))
}

// Default cell margins, in EMU — the schema defaults for `a:tcPr`.
const (
	defaultMarL = util.Length(91440)
	defaultMarR = util.Length(91440)
	defaultMarT = util.Length(45720)
	defaultMarB = util.Length(45720)
)

// MarL is the left margin.
func (e *CT_TableCellProperties) MarL() util.Length { return e.margin("marL", defaultMarL) }

// SetMarL sets the left margin.
func (e *CT_TableCellProperties) SetMarL(v util.Length) { e.setMargin("marL", v) }

// MarR is the right margin.
func (e *CT_TableCellProperties) MarR() util.Length { return e.margin("marR", defaultMarR) }

// SetMarR sets the right margin.
func (e *CT_TableCellProperties) SetMarR(v util.Length) { e.setMargin("marR", v) }

// MarT is the top margin.
func (e *CT_TableCellProperties) MarT() util.Length { return e.margin("marT", defaultMarT) }

// SetMarT sets the top margin.
func (e *CT_TableCellProperties) SetMarT(v util.Length) { e.setMargin("marT", v) }

// MarB is the bottom margin.
func (e *CT_TableCellProperties) MarB() util.Length { return e.margin("marB", defaultMarB) }

// SetMarB sets the bottom margin.
func (e *CT_TableCellProperties) SetMarB(v util.Length) { e.setMargin("marB", v) }

// EgFillProperties returns whichever fill-group member is present, or nil.
func (e *CT_TableCellProperties) EgFillProperties() *Element {
	return e.FirstChildFoundIn(fillPropertyTags...)
}

// RemoveEgFillProperties removes whichever fill-group member is present.
func (e *CT_TableCellProperties) RemoveEgFillProperties() { e.RemoveAll(fillPropertyTags...) }

// GetOrChangeToFill replaces any current fill-group member with one having tag.
func (e *CT_TableCellProperties) GetOrChangeToFill(tag string) *Element {
	if existing := existingFill(e.Element, tag, fillPropertyTags); existing != nil {
		return existing
	}
	e.RemoveEgFillProperties()
	return e.InsertElementBefore(NewElement(tag), tcPrFillSuccessors...)
}

// CT_GraphicalObjectFrame is a `p:graphicFrame` element, which wraps a table,
// chart or embedded object.
type CT_GraphicalObjectFrame struct{ BaseShapeElement }

// AsGraphicFrame wraps a `p:graphicFrame` element.
func AsGraphicFrame(e *Element) *CT_GraphicalObjectFrame {
	return &CT_GraphicalObjectFrame{BaseShapeElement{e}}
}

// A graphic frame's transform is a direct `p:xfrm` child, not an `a:xfrm` under
// `p:spPr` — the frame has no `p:spPr` at all. BaseShapeElement.Xfrm handles
// that, so the position and size accessors are inherited rather than restated.

// Tbl returns the `a:tbl` this frame contains, or nil.
func (e *CT_GraphicalObjectFrame) Tbl() *CT_Table {
	nodes := e.XPath(".//a:tbl")
	if len(nodes) == 0 {
		return nil
	}
	return AsTable(nodes[0])
}

// HasTable reports whether the frame contains a table.
func (e *CT_GraphicalObjectFrame) HasTable() bool { return e.Tbl() != nil }

// graphicDataURITable is the graphic-data URI marking a frame's content as a
// table.
const graphicDataURITable = "http://schemas.openxmlformats.org/drawingml/2006/table"

// NewGraphicFrameWithTable returns a `p:graphicFrame` containing a new table.
func NewGraphicFrameWithTable(shapeID int, name string, rows, cols int, x, y, cx, cy util.Length) *CT_GraphicalObjectFrame {
	xml := fmt.Sprintf(`<p:graphicFrame %s>
  <p:nvGraphicFramePr>
    <p:cNvPr id="%d" name="%s"/>
    <p:cNvGraphicFramePr>
      <a:graphicFrameLocks noGrp="1"/>
    </p:cNvGraphicFramePr>
    <p:nvPr/>
  </p:nvGraphicFramePr>
  <p:xfrm>
    <a:off x="%d" y="%d"/>
    <a:ext cx="%d" cy="%d"/>
  </p:xfrm>
  <a:graphic>
    <a:graphicData uri="%s"/>
  </a:graphic>
</p:graphicFrame>`, NSDecls("a", "p"), shapeID, escapeAttr(name),
		int64(x), int64(y), int64(cx), int64(cy), graphicDataURITable)

	frame := AsGraphicFrame(mustParseFragment(xml))
	graphicData := frame.MustFind("a:graphic").MustFind("a:graphicData")
	graphicData.Append(NewTbl(rows, cols, cx, cy, "").Element)
	return frame
}

// AddGraphicFrame appends a graphic frame containing a table.
func (e *CT_GroupShape) AddGraphicFrame(shapeID int, name string, rows, cols int, x, y, cx, cy util.Length) *CT_GraphicalObjectFrame {
	frame := NewGraphicFrameWithTable(shapeID, name, rows, cols, x, y, cx, cy)
	e.InsertElementBefore(frame.Element, "p:extLst")
	return frame
}

// graphicDataURIChart marks a graphic frame's content as a chart.
const graphicDataURIChart = "http://schemas.openxmlformats.org/drawingml/2006/chart"

// NewGraphicFrameWithChart returns a `p:graphicFrame` referencing a chart part.
//
// Unlike a table, whose XML lives inside the frame, a chart is a separate part;
// the frame carries only an r:id pointing at it.
func NewGraphicFrameWithChart(shapeID int, name, rID string, x, y, cx, cy util.Length) *CT_GraphicalObjectFrame {
	xml := fmt.Sprintf(`<p:graphicFrame %s>
  <p:nvGraphicFramePr>
    <p:cNvPr id="%d" name="%s"/>
    <p:cNvGraphicFramePr/>
    <p:nvPr/>
  </p:nvGraphicFramePr>
  <p:xfrm>
    <a:off x="%d" y="%d"/>
    <a:ext cx="%d" cy="%d"/>
  </p:xfrm>
  <a:graphic>
    <a:graphicData uri="%s">
      <c:chart %s r:id="%s"/>
    </a:graphicData>
  </a:graphic>
</p:graphicFrame>`, NSDecls("a", "p", "r"), shapeID, escapeAttr(name),
		int64(x), int64(y), int64(cx), int64(cy), graphicDataURIChart,
		NSDecls("c", "r"), escapeAttr(rID))

	return AsGraphicFrame(mustParseFragment(xml))
}

// graphicDataURIOleObject marks a graphic frame's content as an OLE object.
const graphicDataURIOleObject = "http://schemas.openxmlformats.org/presentationml/2006/ole"

// NewOleObjectGraphicFrame returns a `p:graphicFrame` embedding an OLE object.
//
// The frame nests a `p:pic` showing an icon: PowerPoint displays the icon and
// opens the embedded object on double-click. imgW and imgH are the icon image's
// own size, which must be stated separately from the frame size or PowerPoint
// stretches the icon and may resize the shape when the object is opened.
func NewOleObjectGraphicFrame(shapeID int, name, oleObjectRID, progID, iconRID string,
	x, y, cx, cy, imgW, imgH util.Length) *CT_GraphicalObjectFrame {

	xml := fmt.Sprintf(`<p:graphicFrame %s>
  <p:nvGraphicFramePr>
    <p:cNvPr id="%d" name="%s"/>
    <p:cNvGraphicFramePr>
      <a:graphicFrameLocks noGrp="1"/>
    </p:cNvGraphicFramePr>
    <p:nvPr/>
  </p:nvGraphicFramePr>
  <p:xfrm>
    <a:off x="%d" y="%d"/>
    <a:ext cx="%d" cy="%d"/>
  </p:xfrm>
  <a:graphic>
    <a:graphicData uri="%s">
      <p:oleObj %s showAsIcon="1" r:id="%s" imgW="%d" imgH="%d" progId="%s">
        <p:embed/>
        <p:pic>
          <p:nvPicPr>
            <p:cNvPr id="0" name=""/>
            <p:cNvPicPr/>
            <p:nvPr/>
          </p:nvPicPr>
          <p:blipFill>
            <a:blip r:embed="%s"/>
            <a:stretch>
              <a:fillRect/>
            </a:stretch>
          </p:blipFill>
          <p:spPr>
            <a:xfrm>
              <a:off x="%d" y="%d"/>
              <a:ext cx="%d" cy="%d"/>
            </a:xfrm>
            <a:prstGeom prst="rect">
              <a:avLst/>
            </a:prstGeom>
          </p:spPr>
        </p:pic>
      </p:oleObj>
    </a:graphicData>
  </a:graphic>
</p:graphicFrame>`, NSDecls("a", "p", "r"), shapeID, escapeAttr(name),
		int64(x), int64(y), int64(cx), int64(cy),
		graphicDataURIOleObject, NSDecls("p", "r"),
		escapeAttr(oleObjectRID), int64(imgW), int64(imgH), escapeAttr(progID),
		escapeAttr(iconRID),
		int64(x), int64(y), int64(cx), int64(cy))

	return AsGraphicFrame(mustParseFragment(xml))
}

// OleObj returns the `p:oleObj` element this frame contains, or nil.
func (e *CT_GraphicalObjectFrame) OleObj() *Element {
	nodes := e.XPath(".//p:oleObj")
	if len(nodes) == 0 {
		return nil
	}
	return nodes[0]
}

// HasOleObject reports whether the frame embeds an OLE object.
func (e *CT_GraphicalObjectFrame) HasOleObject() bool { return e.OleObj() != nil }
