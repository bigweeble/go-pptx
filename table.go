package pptx

import (
	"fmt"
	"iter"

	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/oxml"
	"github.com/bigweeble/go-pptx/util"
)

// Ported from pptx/table.py.

// Table is a table inside a graphic frame.
type Table struct {
	tbl  *oxml.CT_Table
	part *SlidePart
}

// Cell returns the cell at the given row and column.
func (t *Table) Cell(rowIdx, colIdx int) (*Cell, error) {
	rows := t.tbl.TrLst()
	if rowIdx < 0 || rowIdx >= len(rows) {
		return nil, &exc.ValueError{Msg: fmt.Sprintf(
			"row index %d out of range [0, %d)", rowIdx, len(rows))}
	}
	cells := rows[rowIdx].TcLst()
	if colIdx < 0 || colIdx >= len(cells) {
		return nil, &exc.ValueError{Msg: fmt.Sprintf(
			"column index %d out of range [0, %d)", colIdx, len(cells))}
	}
	return &Cell{tc: cells[colIdx], part: t.part}, nil
}

// Rows returns the table's rows.
func (t *Table) Rows() *TableRows { return &TableRows{tbl: t.tbl, part: t.part} }

// Columns returns the table's columns.
func (t *Table) Columns() *TableColumns { return &TableColumns{tbl: t.tbl} }

// FirstRow reports whether the first row is styled as a header.
func (t *Table) FirstRow() bool { return t.tbl.FirstRow() }

// SetFirstRow sets header styling for the first row.
func (t *Table) SetFirstRow(v bool) { t.tbl.SetFirstRow(v) }

// FirstCol reports whether the first column is styled as a header.
func (t *Table) FirstCol() bool { return t.tbl.FirstCol() }

// SetFirstCol sets header styling for the first column.
func (t *Table) SetFirstCol(v bool) { t.tbl.SetFirstCol(v) }

// LastRow reports whether the last row is styled as a total row.
func (t *Table) LastRow() bool { return t.tbl.LastRow() }

// SetLastRow sets total-row styling.
func (t *Table) SetLastRow(v bool) { t.tbl.SetLastRow(v) }

// LastCol reports whether the last column is styled as a total column.
func (t *Table) LastCol() bool { return t.tbl.LastCol() }

// SetLastCol sets total-column styling.
func (t *Table) SetLastCol(v bool) { t.tbl.SetLastCol(v) }

// HorzBanding reports whether rows are banded.
func (t *Table) HorzBanding() bool { return t.tbl.BandRow() }

// SetHorzBanding sets row banding.
func (t *Table) SetHorzBanding(v bool) { t.tbl.SetBandRow(v) }

// VertBanding reports whether columns are banded.
func (t *Table) VertBanding() bool { return t.tbl.BandCol() }

// SetVertBanding sets column banding.
func (t *Table) SetVertBanding(v bool) { t.tbl.SetBandCol(v) }

// TableRows is a table's row collection.
type TableRows struct {
	tbl  *oxml.CT_Table
	part *SlidePart
}

// Len returns the number of rows.
func (r *TableRows) Len() int { return len(r.tbl.TrLst()) }

// At returns the row at index i.
func (r *TableRows) At(i int) *TableRow {
	rows := r.tbl.TrLst()
	if i < 0 || i >= len(rows) {
		panic(fmt.Sprintf("pptx: table row index %d out of range [0, %d)", i, len(rows)))
	}
	return &TableRow{tr: rows[i], part: r.part}
}

// All iterates the rows in order.
func (r *TableRows) All() iter.Seq[*TableRow] {
	return func(yield func(*TableRow) bool) {
		for _, tr := range r.tbl.TrLst() {
			if !yield(&TableRow{tr: tr, part: r.part}) {
				return
			}
		}
	}
}

// TableRow is one row of a table.
type TableRow struct {
	tr   *oxml.CT_TableRow
	part *SlidePart
}

// Height is the row's height.
func (r *TableRow) Height() util.Length { return r.tr.H() }

// SetHeight sets the row's height.
func (r *TableRow) SetHeight(v util.Length) { r.tr.SetH(v) }

// Cells returns the row's cells.
func (r *TableRow) Cells() []*Cell {
	tcs := r.tr.TcLst()
	out := make([]*Cell, 0, len(tcs))
	for _, tc := range tcs {
		out = append(out, &Cell{tc: tc, part: r.part})
	}
	return out
}

// TableColumns is a table's column collection.
type TableColumns struct{ tbl *oxml.CT_Table }

// Len returns the number of columns.
func (c *TableColumns) Len() int { return len(c.tbl.TblGrid().GridColLst()) }

// At returns the column at index i.
func (c *TableColumns) At(i int) *TableColumn {
	cols := c.tbl.TblGrid().GridColLst()
	if i < 0 || i >= len(cols) {
		panic(fmt.Sprintf("pptx: table column index %d out of range [0, %d)", i, len(cols)))
	}
	return &TableColumn{col: cols[i]}
}

// All iterates the columns in order.
func (c *TableColumns) All() iter.Seq[*TableColumn] {
	return func(yield func(*TableColumn) bool) {
		for _, col := range c.tbl.TblGrid().GridColLst() {
			if !yield(&TableColumn{col: col}) {
				return
			}
		}
	}
}

// TableColumn is one column of a table.
type TableColumn struct{ col *oxml.CT_TableCol }

// Width is the column's width.
func (c *TableColumn) Width() util.Length { return c.col.W() }

// SetWidth sets the column's width.
func (c *TableColumn) SetWidth(v util.Length) { c.col.SetW(v) }

// Cell is one cell of a table.
type Cell struct {
	tc   *oxml.CT_TableCell
	part *SlidePart
}

// TextFrame returns the cell's text frame.
func (c *Cell) TextFrame() *TextFrame {
	return &TextFrame{txBody: c.tc.GetOrAddTxBody(), part: c.part}
}

// Text is the cell's text.
func (c *Cell) Text() string { return c.TextFrame().Text() }

// SetText replaces the cell's text.
func (c *Cell) SetText(v string) { c.TextFrame().SetText(v) }

// Fill returns the cell's fill format.
func (c *Cell) Fill() *FillFormat {
	return &FillFormat{host: c.tc.GetOrAddTcPr()}
}

// VerticalAnchor reports the cell's vertical text anchor, or nil when inherited.
func (c *Cell) VerticalAnchor() *enum.MSO_VERTICAL_ANCHOR {
	tcPr := c.tc.TcPr()
	if tcPr == nil {
		return nil
	}
	return tcPr.Anchor()
}

// SetVerticalAnchor sets the cell's vertical text anchor.
func (c *Cell) SetVerticalAnchor(v enum.MSO_VERTICAL_ANCHOR) error {
	return c.tc.GetOrAddTcPr().SetAnchor(v)
}

// MarginLeft is the cell's left margin.
func (c *Cell) MarginLeft() util.Length { return c.tc.GetOrAddTcPr().MarL() }

// SetMarginLeft sets the cell's left margin.
func (c *Cell) SetMarginLeft(v util.Length) { c.tc.GetOrAddTcPr().SetMarL(v) }

// MarginRight is the cell's right margin.
func (c *Cell) MarginRight() util.Length { return c.tc.GetOrAddTcPr().MarR() }

// SetMarginRight sets the cell's right margin.
func (c *Cell) SetMarginRight(v util.Length) { c.tc.GetOrAddTcPr().SetMarR(v) }

// MarginTop is the cell's top margin.
func (c *Cell) MarginTop() util.Length { return c.tc.GetOrAddTcPr().MarT() }

// SetMarginTop sets the cell's top margin.
func (c *Cell) SetMarginTop(v util.Length) { c.tc.GetOrAddTcPr().SetMarT(v) }

// MarginBottom is the cell's bottom margin.
func (c *Cell) MarginBottom() util.Length { return c.tc.GetOrAddTcPr().MarB() }

// SetMarginBottom sets the cell's bottom margin.
func (c *Cell) SetMarginBottom(v util.Length) { c.tc.GetOrAddTcPr().SetMarB(v) }

// SpanWidth is how many columns this cell spans.
func (c *Cell) SpanWidth() int { return c.tc.GridSpan() }

// SpanHeight is how many rows this cell spans.
func (c *Cell) SpanHeight() int { return c.tc.RowSpan() }

// IsMergeOrigin reports whether this cell is the top-left of a merged range.
func (c *Cell) IsMergeOrigin() bool { return c.tc.IsMergeOrigin() }

// IsSpanned reports whether this cell is covered by a merge that starts
// elsewhere. A spanned cell still exists in the XML but is not displayed.
func (c *Cell) IsSpanned() bool { return c.tc.IsSpanned() }

// Merge joins this cell and other, and every cell between them, into one. The
// two may be any opposite corners of the range.
//
// Text from all the cells moves to the top-left one, which becomes the merge
// origin. It is an error if other is in another table, or if any cell in the
// range is already merged; the table is then unchanged.
func (c *Cell) Merge(other *Cell) error { return c.tc.MergeTo(other.tc) }

// Split undoes the merge that starts at this cell. The text stays in this cell.
//
// It is an error if this is not a merge origin; see IsMergeOrigin.
func (c *Cell) Split() error { return c.tc.Split() }

// Table returns the table this graphic frame contains.
func (f *GraphicFrame) Table() (*Table, error) {
	tbl := oxml.AsGraphicFrame(f.element.Element).Tbl()
	if tbl == nil {
		return nil, &exc.ValueError{Msg: "graphic frame does not contain a table"}
	}
	return &Table{tbl: tbl, part: f.part}, nil
}

// AddTable appends a table with the given shape and size.
func (s *SlideShapes) AddTable(rows, cols int, left, top, width, height util.Length) (*GraphicFrame, error) {
	if rows < 1 || cols < 1 {
		return nil, &exc.ValueError{Msg: fmt.Sprintf(
			"table must have at least one row and column, got %dx%d", rows, cols)}
	}
	id := s.nextShapeID()
	frame := s.spTree.AddGraphicFrame(id, nextName("Table", id), rows, cols,
		left, top, width, height)

	return &GraphicFrame{baseShape: baseShape{
		element: &oxml.BaseShapeElement{Element: frame.Element}, part: s.part,
	}}, nil
}
