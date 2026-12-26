package oxml

import "github.com/bigweeble/go-pptx/exc"

// Ported from TcRange in pptx/oxml/table.py.

// location returns the table holding this cell, and the cell's row and column.
func (e *CT_TableCell) location() (tbl *Element, row, col int) {
	tr := e.Parent
	tbl = tr.Parent
	for i, r := range tbl.FindAll("a:tr") {
		if r == tr {
			row = i
		}
	}
	for i, tc := range tr.FindAll("a:tc") {
		if tc == e.Element {
			col = i
		}
	}
	return tbl, row, col
}

// cellRange returns the cells from (top, left) to (bottom, right), inclusive,
// row by row.
func cellRange(tbl *Element, top, left, bottom, right int) ([][]*CT_TableCell, error) {
	rows := AsTable(tbl).TrLst()
	if bottom >= len(rows) {
		return nil, &exc.ValueError{Msg: "merged range extends past the last row"}
	}
	var out [][]*CT_TableCell
	for _, tr := range rows[top : bottom+1] {
		tcs := tr.TcLst()
		if right >= len(tcs) {
			return nil, &exc.ValueError{Msg: "merged range extends past the last column"}
		}
		out = append(out, tcs[left:right+1])
	}
	return out, nil
}

// MergeTo merges the range of cells with this cell and other at opposite
// corners, moving all content to its top-left cell.
func (e *CT_TableCell) MergeTo(other *CT_TableCell) error {
	tbl, row, col := e.location()
	otherTbl, otherRow, otherCol := other.location()
	if tbl != otherTbl {
		return &exc.ValueError{Msg: "other cell is from a different table"}
	}
	cells, err := cellRange(tbl, min(row, otherRow), min(col, otherCol),
		max(row, otherRow), max(col, otherCol))
	if err != nil {
		return err
	}
	for _, tcs := range cells {
		for _, tc := range tcs {
			if tc.IsMergeOrigin() || tc.IsSpanned() {
				return &exc.ValueError{Msg: "range contains one or more merged cells"}
			}
		}
	}

	origin := cells[0][0]
	for r, tcs := range cells {
		for c, tc := range tcs {
			if r > 0 || c > 0 {
				origin.takeParagraphs(tc)
			}
			// The whole top row carries the row span, and the whole left
			// column the column span, as PowerPoint writes them.
			if r == 0 {
				tc.SetRowSpan(len(cells))
			}
			if c == 0 {
				tc.SetGridSpan(len(tcs))
			}
			tc.SetHMerge(c > 0)
			tc.SetVMerge(r > 0)
		}
	}
	return nil
}

// Split unmerges the range this merge-origin cell spans.
func (e *CT_TableCell) Split() error {
	if !e.IsMergeOrigin() {
		return &exc.ValueError{Msg: "not a merge-origin cell; only a merge-origin cell can be split"}
	}
	tbl, row, col := e.location()
	cells, err := cellRange(tbl, row, col, row+e.RowSpan()-1, col+e.GridSpan()-1)
	if err != nil {
		return err
	}
	for _, tcs := range cells {
		for _, tc := range tcs {
			tc.SetRowSpan(1)
			tc.SetGridSpan(1)
			tc.SetHMerge(false)
			tc.SetVMerge(false)
		}
	}
	return nil
}

// takeParagraphs moves other's paragraphs to the end of this cell, leaving each
// with at least the one paragraph the schema requires.
func (e *CT_TableCell) takeParagraphs(other *CT_TableCell) {
	source, target := other.GetOrAddTxBody(), e.GetOrAddTxBody()
	if !source.hasContent() {
		source.UnclearContent()
		return
	}
	if !target.hasContent() {
		target.ClearContent()
	}
	for _, p := range source.PLst() {
		target.Append(p.Element)
	}
	source.UnclearContent()
}

// hasContent reports whether the body is more than one empty paragraph.
//
// Unlike IsEmpty it counts an equation, which has no text of its own, so a
// merge does not delete one.
func (e *CT_TextBody) hasContent() bool {
	ps := e.PLst()
	if len(ps) != 1 {
		return len(ps) > 1
	}
	if ps[0].Text() != "" {
		return true
	}
	for _, c := range ps[0].Children {
		switch c.Tag {
		case "a:pPr", "a:r", "a:br", "a:fld", "a:endParaRPr":
		default:
			return true
		}
	}
	return false
}
