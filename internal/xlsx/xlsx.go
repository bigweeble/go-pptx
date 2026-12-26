// Package xlsx writes the minimal Excel workbook a PowerPoint chart embeds.
//
// This replaces python-pptx's use of XlsxWriter, which it calls for one narrow
// job: build a single-sheet workbook holding the chart's data, so that "Edit
// Data" in PowerPoint opens something sensible. Nothing reads this workbook
// back — PowerPoint renders from the chart XML — so the writer only needs to
// produce a valid file, not a byte-match of XlsxWriter's output.
//
// That is the one deliberate exception to byte-level fidelity in the port; see
// the design spec's "Replacing the Python dependencies" section.
package xlsx

import (
	"archive/zip"
	"bytes"
	"fmt"
	"strconv"
	"strings"
	"time"
)

// CellKind distinguishes the value types a cell can hold.
type CellKind uint8

const (
	// CellEmpty is a cell with no value.
	CellEmpty CellKind = iota
	// CellString holds text.
	CellString
	// CellNumber holds a number.
	CellNumber
)

// Cell is one worksheet cell.
type Cell struct {
	Kind   CellKind
	Text   string
	Number float64
	// FormatID indexes into the workbook's number formats, 0 meaning General.
	FormatID int
}

// Worksheet is a grid of cells addressed by zero-based row and column.
type Worksheet struct {
	rows map[int]map[int]Cell
	// maxRow and maxCol track the used range so dimensions can be written.
	maxRow, maxCol int
	// colWidths maps a column index to its width in characters.
	colWidths map[int]float64
}

// Workbook is a single-sheet workbook.
type Workbook struct {
	sheet *Worksheet
	// numFormats holds the format codes referenced by cells, in the order they
	// were added. Index 0 is always "General".
	numFormats []string
}

// New returns an empty workbook with one worksheet.
func New() *Workbook {
	return &Workbook{
		sheet: &Worksheet{
			rows:      map[int]map[int]Cell{},
			colWidths: map[int]float64{},
			maxRow:    -1,
			maxCol:    -1,
		},
		numFormats: []string{"General"},
	}
}

// Sheet returns the workbook's worksheet.
func (w *Workbook) Sheet() *Worksheet { return w.sheet }

// AddFormat registers a number-format code and returns its id.
//
// An empty code, or "General", maps to id 0 so cells with no explicit format
// need no style entry.
func (w *Workbook) AddFormat(numFormat string) int {
	if numFormat == "" || numFormat == "General" {
		return 0
	}
	for i, f := range w.numFormats {
		if f == numFormat {
			return i
		}
	}
	w.numFormats = append(w.numFormats, numFormat)
	return len(w.numFormats) - 1
}

// WriteString writes a text value.
func (s *Worksheet) WriteString(row, col int, v string, formatID int) {
	s.set(row, col, Cell{Kind: CellString, Text: v, FormatID: formatID})
}

// WriteNumber writes a numeric value.
func (s *Worksheet) WriteNumber(row, col int, v float64, formatID int) {
	s.set(row, col, Cell{Kind: CellNumber, Number: v, FormatID: formatID})
}

// WriteBlank writes an empty cell, which is how a gap in a series is recorded.
func (s *Worksheet) WriteBlank(row, col int, formatID int) {
	s.set(row, col, Cell{Kind: CellEmpty, FormatID: formatID})
}

// SetColumnWidth sets a column's width in characters.
func (s *Worksheet) SetColumnWidth(col int, width float64) { s.colWidths[col] = width }

func (s *Worksheet) set(row, col int, c Cell) {
	if s.rows[row] == nil {
		s.rows[row] = map[int]Cell{}
	}
	s.rows[row][col] = c
	if row > s.maxRow {
		s.maxRow = row
	}
	if col > s.maxCol {
		s.maxCol = col
	}
}

// ColumnRef returns the Excel column letters for a one-based column number,
// e.g. 1 -> "A", 27 -> "AA".
//
// Ported from CategoryWorkbookWriter._column_reference. Excel's scheme has no
// zero digit, so this is not a plain base-26 conversion: a remainder of 0 means
// 'Z' and borrows from the next order of magnitude.
func ColumnRef(columnNumber int) (string, error) {
	if columnNumber < 1 || columnNumber > 16384 {
		return "", fmt.Errorf("xlsx: column number must be in range 1-16384, got %d", columnNumber)
	}
	ref := ""
	for columnNumber > 0 {
		remainder := columnNumber % 26
		if remainder == 0 {
			remainder = 26
		}
		ref = string(rune('A'+remainder-1)) + ref
		columnNumber = (columnNumber - 1) / 26
	}
	return ref, nil
}

// cellRef returns an A1-style reference for zero-based row and column.
func cellRef(row, col int) string {
	letters, err := ColumnRef(col + 1)
	if err != nil {
		letters = "A"
	}
	return letters + strconv.Itoa(row+1)
}

// Bytes serializes the workbook as a .xlsx file.
func (w *Workbook) Bytes() ([]byte, error) {
	var buf bytes.Buffer
	zw := zip.NewWriter(&buf)

	// A fixed timestamp keeps the output reproducible; nothing reads it.
	modified := time.Date(1980, 1, 1, 0, 0, 0, 0, time.UTC)

	write := func(name string, content []byte) error {
		hdr := &zip.FileHeader{Name: name, Method: zip.Deflate, Modified: modified}
		f, err := zw.CreateHeader(hdr)
		if err != nil {
			return fmt.Errorf("xlsx: creating %q: %w", name, err)
		}
		if _, err := f.Write(content); err != nil {
			return fmt.Errorf("xlsx: writing %q: %w", name, err)
		}
		return nil
	}

	shared, sharedIndex := w.buildSharedStrings()

	parts := []struct {
		name    string
		content []byte
	}{
		{"[Content_Types].xml", []byte(contentTypesXML)},
		{"_rels/.rels", []byte(rootRelsXML)},
		{"xl/workbook.xml", []byte(workbookXML)},
		{"xl/_rels/workbook.xml.rels", []byte(workbookRelsXML)},
		{"xl/styles.xml", w.stylesXML()},
		{"xl/sharedStrings.xml", shared},
		{"xl/worksheets/sheet1.xml", w.sheetXML(sharedIndex)},
	}
	for _, p := range parts {
		if err := write(p.name, p.content); err != nil {
			return nil, err
		}
	}
	if err := zw.Close(); err != nil {
		return nil, fmt.Errorf("xlsx: closing workbook: %w", err)
	}
	return buf.Bytes(), nil
}

// buildSharedStrings collects the distinct strings in the sheet and returns the
// sharedStrings part along with a lookup from string to index.
func (w *Workbook) buildSharedStrings() ([]byte, map[string]int) {
	index := map[string]int{}
	var ordered []string

	for row := 0; row <= w.sheet.maxRow; row++ {
		cells := w.sheet.rows[row]
		if cells == nil {
			continue
		}
		for col := 0; col <= w.sheet.maxCol; col++ {
			c, ok := cells[col]
			if !ok || c.Kind != CellString {
				continue
			}
			if _, seen := index[c.Text]; !seen {
				index[c.Text] = len(ordered)
				ordered = append(ordered, c.Text)
			}
		}
	}

	var b strings.Builder
	b.WriteString(xmlDecl)
	fmt.Fprintf(&b,
		`<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="%d" uniqueCount="%d">`,
		len(ordered), len(ordered))
	for _, s := range ordered {
		b.WriteString("<si><t")
		// Leading or trailing whitespace is significant and must be preserved,
		// or Excel silently trims a label like " 2024".
		if s != strings.TrimSpace(s) {
			b.WriteString(` xml:space="preserve"`)
		}
		b.WriteString(">")
		b.WriteString(escapeXML(s))
		b.WriteString("</t></si>")
	}
	b.WriteString("</sst>")
	return []byte(b.String()), index
}

// stylesXML writes the number formats and the cell-format records that
// reference them.
func (w *Workbook) stylesXML() []byte {
	var b strings.Builder
	b.WriteString(xmlDecl)
	b.WriteString(`<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">`)

	// Custom number formats start at 164; ids below that are built in.
	custom := w.numFormats[1:]
	if len(custom) > 0 {
		fmt.Fprintf(&b, `<numFmts count="%d">`, len(custom))
		for i, code := range custom {
			fmt.Fprintf(&b, `<numFmt numFmtId="%d" formatCode="%s"/>`, 164+i, escapeXMLAttr(code))
		}
		b.WriteString("</numFmts>")
	}

	// Minimal font, fill, border and cellStyleXfs records: Excel rejects a
	// styles part that omits them.
	b.WriteString(`<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>`)
	b.WriteString(`<fills count="2"><fill><patternFill patternType="none"/></fill>` +
		`<fill><patternFill patternType="gray125"/></fill></fills>`)
	b.WriteString(`<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>`)
	b.WriteString(`<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>`)

	fmt.Fprintf(&b, `<cellXfs count="%d">`, len(w.numFormats))
	// Index 0 is General; each later entry maps to one custom format.
	b.WriteString(`<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>`)
	for i := range custom {
		fmt.Fprintf(&b,
			`<xf numFmtId="%d" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`,
			164+i)
	}
	b.WriteString("</cellXfs>")
	b.WriteString(`<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>`)
	b.WriteString("</styleSheet>")
	return []byte(b.String())
}

// sheetXML writes the worksheet itself.
func (w *Workbook) sheetXML(sharedIndex map[string]int) []byte {
	s := w.sheet

	var b strings.Builder
	b.WriteString(xmlDecl)
	b.WriteString(`<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">`)

	if s.maxRow >= 0 && s.maxCol >= 0 {
		fmt.Fprintf(&b, `<dimension ref="A1:%s"/>`, cellRef(s.maxRow, s.maxCol))
	} else {
		b.WriteString(`<dimension ref="A1"/>`)
	}
	b.WriteString(`<sheetViews><sheetView workbookViewId="0"/></sheetViews>`)
	b.WriteString(`<sheetFormatPr defaultRowHeight="15"/>`)

	if len(s.colWidths) > 0 {
		b.WriteString("<cols>")
		for col := 0; col <= s.maxCol; col++ {
			width, ok := s.colWidths[col]
			if !ok {
				continue
			}
			fmt.Fprintf(&b, `<col min="%d" max="%d" width="%s" customWidth="1"/>`,
				col+1, col+1, formatFloat(width))
		}
		b.WriteString("</cols>")
	}

	b.WriteString("<sheetData>")
	for row := 0; row <= s.maxRow; row++ {
		cells := s.rows[row]
		if len(cells) == 0 {
			continue
		}
		fmt.Fprintf(&b, `<row r="%d">`, row+1)
		for col := 0; col <= s.maxCol; col++ {
			c, ok := cells[col]
			if !ok {
				continue
			}
			ref := cellRef(row, col)
			style := ""
			if c.FormatID != 0 {
				style = fmt.Sprintf(` s="%d"`, c.FormatID)
			}
			switch c.Kind {
			case CellString:
				fmt.Fprintf(&b, `<c r="%s"%s t="s"><v>%d</v></c>`, ref, style, sharedIndex[c.Text])
			case CellNumber:
				fmt.Fprintf(&b, `<c r="%s"%s><v>%s</v></c>`, ref, style, formatFloat(c.Number))
			default:
				fmt.Fprintf(&b, `<c r="%s"%s/>`, ref, style)
			}
		}
		b.WriteString("</row>")
	}
	b.WriteString("</sheetData>")
	b.WriteString("</worksheet>")
	return []byte(b.String())
}

// formatFloat renders a number the way Excel expects: no exponent for ordinary
// magnitudes, and no trailing ".0" on integral values.
func formatFloat(v float64) string {
	if v == float64(int64(v)) && v < 1e15 && v > -1e15 {
		return strconv.FormatInt(int64(v), 10)
	}
	return strconv.FormatFloat(v, 'f', -1, 64)
}

func escapeXML(s string) string {
	r := strings.NewReplacer("&", "&amp;", "<", "&lt;", ">", "&gt;")
	return r.Replace(s)
}

func escapeXMLAttr(s string) string {
	r := strings.NewReplacer("&", "&amp;", "<", "&lt;", ">", "&gt;", `"`, "&quot;")
	return r.Replace(s)
}

const xmlDecl = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n"

const contentTypesXML = xmlDecl + `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
	`<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
	`<Default Extension="xml" ContentType="application/xml"/>` +
	`<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` +
	`<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>` +
	`<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` +
	`<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>` +
	`</Types>`

const rootRelsXML = xmlDecl + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
	`<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>` +
	`</Relationships>`

const workbookXML = xmlDecl + `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ` +
	`xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
	`<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>` +
	`</workbook>`

const workbookRelsXML = xmlDecl + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
	`<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>` +
	`<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
	`<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>` +
	`</Relationships>`
