package pptx

import (
	"fmt"
	"time"

	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/internal/xlsx"
)

// Ported from pptx/chart/data.py.
//
// Naming note: python-pptx has two Category/Categories pairs, one for reading a
// chart's categories and one for authoring chart data. Go flattens both into
// one package, so the authoring types carry a ChartData prefix (spec §3).

// numberFormatGeneral is Excel's default number format.
const numberFormatGeneral = "General"

// ChartDataCategory is one category label in chart data, possibly with
// sub-categories forming a hierarchy.
type ChartDataCategory struct {
	label         string
	dateLabel     *time.Time
	subCategories []*ChartDataCategory
	parent        *ChartDataCategories
}

// Label returns the category's label as written to the worksheet.
func (c *ChartDataCategory) Label() string {
	if c.dateLabel != nil {
		return c.dateLabel.Format("2006-01-02")
	}
	return c.label
}

// IsDate reports whether the category is a date rather than a string label.
func (c *ChartDataCategory) IsDate() bool { return c.dateLabel != nil }

// ExcelSerial returns the category's date as an Excel serial number.
//
// Excel counts days from 1899-12-30 — not 1900-01-01 — because it reproduces a
// 1900 leap-year bug from Lotus 1-2-3.
//
// The date and time are taken as they read in the value's own location. Excel
// serials carry no time zone, so converting to UTC first would shift a local
// midnight by the zone's offset.
func (c *ChartDataCategory) ExcelSerial() float64 {
	if c.dateLabel == nil {
		return 0
	}
	epoch := time.Date(1899, 12, 30, 0, 0, 0, 0, time.UTC)
	t := *c.dateLabel
	wall := time.Date(t.Year(), t.Month(), t.Day(),
		t.Hour(), t.Minute(), t.Second(), t.Nanosecond(), time.UTC)
	return wall.Sub(epoch).Hours() / 24
}

// AddSubCategory adds a child category, making this a hierarchy level.
func (c *ChartDataCategory) AddSubCategory(label string) *ChartDataCategory {
	sub := &ChartDataCategory{label: label}
	c.subCategories = append(c.subCategories, sub)
	return sub
}

// SubCategories returns this category's children.
func (c *ChartDataCategory) SubCategories() []*ChartDataCategory { return c.subCategories }

// Depth returns the number of hierarchy levels at and below this category.
func (c *ChartDataCategory) Depth() int {
	if len(c.subCategories) == 0 {
		return 1
	}
	first := c.subCategories[0].Depth()
	for _, sc := range c.subCategories[1:] {
		if sc.Depth() != first {
			return 0 // ragged hierarchy; reported as an error higher up
		}
	}
	return first + 1
}

// LeafCount returns the number of leaf categories under this one.
func (c *ChartDataCategory) LeafCount() int {
	if len(c.subCategories) == 0 {
		return 1
	}
	total := 0
	for _, sc := range c.subCategories {
		total += sc.LeafCount()
	}
	return total
}

// ChartDataCategories is the ordered category set of a category chart.
type ChartDataCategories struct {
	categories   []*ChartDataCategory
	numberFormat string
}

// Add appends a category with a string label.
func (c *ChartDataCategories) Add(label string) *ChartDataCategory {
	cat := &ChartDataCategory{label: label, parent: c}
	c.categories = append(c.categories, cat)
	return cat
}

// AddDate appends a category whose label is a date.
func (c *ChartDataCategories) AddDate(t time.Time) *ChartDataCategory {
	cat := &ChartDataCategory{dateLabel: &t, parent: c}
	c.categories = append(c.categories, cat)
	return cat
}

// Len returns the number of top-level categories.
func (c *ChartDataCategories) Len() int { return len(c.categories) }

// At returns the top-level category at index i.
func (c *ChartDataCategories) At(i int) *ChartDataCategory { return c.categories[i] }

// SetNumberFormat sets the Excel number format for the category values.
func (c *ChartDataCategories) SetNumberFormat(v string) { c.numberFormat = v }

// NumberFormat returns the Excel number format for the category values.
//
// Ported from Categories.number_format: an explicit value wins; a multi-level
// or empty hierarchy is always General; otherwise dates get a date format and
// everything else General.
func (c *ChartDataCategories) NumberFormat() string {
	if c.numberFormat != "" {
		return c.numberFormat
	}
	if c.AreDates() {
		return "yyyy\\-mm\\-dd"
	}
	return numberFormatGeneral
}

// AreDates reports whether the categories are dates, judged by the first one.
//
// Ported from Categories.are_dates: false for an empty or multi-level
// hierarchy, since hierarchical categories can only be written as strings.
func (c *ChartDataCategories) AreDates() bool {
	return c.Depth() == 1 && c.categories[0].IsDate()
}

// Depth returns the number of hierarchy levels, or 0 when there are no
// categories.
//
// Errors are not returned here because python-pptx raises only on a ragged
// hierarchy, which Depth reports as 0 from the category level; Validate
// surfaces it.
func (c *ChartDataCategories) Depth() int {
	if len(c.categories) == 0 {
		return 0
	}
	first := c.categories[0].Depth()
	for _, cat := range c.categories[1:] {
		if cat.Depth() != first {
			return 0
		}
	}
	return first
}

// Validate reports a ragged category hierarchy, which cannot be written to a
// worksheet.
func (c *ChartDataCategories) Validate() error {
	if len(c.categories) == 0 {
		return nil
	}
	first := c.categories[0].Depth()
	if first == 0 {
		return &exc.ValueError{Msg: "category depth not uniform"}
	}
	for _, cat := range c.categories[1:] {
		if cat.Depth() != first {
			return &exc.ValueError{Msg: "category depth not uniform"}
		}
	}
	return nil
}

// LeafCount returns the number of leaf-level categories.
func (c *ChartDataCategories) LeafCount() int {
	total := 0
	for _, cat := range c.categories {
		total += cat.LeafCount()
	}
	return total
}

// levelEntry is one (index, label) pair in a category level.
type levelEntry struct {
	Idx   int
	Label string
	// Serial carries the Excel date serial when the label is a date.
	Serial float64
	IsDate bool
}

// Levels returns the category hierarchy from the bottom up: the first level is
// every leaf category, each subsequent level the one above.
//
// Ported from Categories.levels, which yields bottom-up so that the worksheet
// writer can place leaves in the rightmost category column.
func (c *ChartDataCategories) Levels() [][]levelEntry {
	var out [][]levelEntry
	var walk func(cats []*ChartDataCategory, baseIdx int) []levelEntry

	walk = func(cats []*ChartDataCategory, baseIdx int) []levelEntry {
		var subs []*ChartDataCategory
		for _, cat := range cats {
			subs = append(subs, cat.subCategories...)
		}
		if len(subs) > 0 {
			walk(subs, baseIdx)
		}

		level := make([]levelEntry, 0, len(cats))
		idx := baseIdx
		for _, cat := range cats {
			level = append(level, levelEntry{
				Idx:    idx,
				Label:  cat.Label(),
				Serial: cat.ExcelSerial(),
				IsDate: cat.IsDate(),
			})
			idx += cat.LeafCount()
		}
		out = append(out, level)
		return level
	}

	if len(c.categories) > 0 {
		walk(c.categories, 0)
	}
	return out
}

// ChartDataSeries is one data series in category chart data.
type ChartDataSeries struct {
	name         string
	values       []*float64
	numberFormat string
	index        int
	parent       *ChartData
	// xValues and bubbleSizes are set only for XY and bubble series, where
	// each point carries its own X rather than taking one from a category.
	xValues     []*float64
	bubbleSizes []*float64
}

// Name returns the series name.
func (s *ChartDataSeries) Name() string { return s.name }

// Values returns the series values; a nil element is a gap.
func (s *ChartDataSeries) Values() []*float64 { return s.values }

// Len returns the number of values.
func (s *ChartDataSeries) Len() int { return len(s.values) }

// Index returns the series' position in the chart data.
func (s *ChartDataSeries) Index() int { return s.index }

// NumberFormat returns the series' Excel number format, falling back to the
// chart's.
func (s *ChartDataSeries) NumberFormat() string {
	if s.numberFormat != "" {
		return s.numberFormat
	}
	return s.parent.NumberFormat()
}

// SetNumberFormat sets the series' Excel number format.
func (s *ChartDataSeries) SetNumberFormat(v string) { s.numberFormat = v }

// ChartData holds the categories and series for a category chart.
type ChartData struct {
	categories   *ChartDataCategories
	series       []*ChartDataSeries
	numberFormat string
}

// NewChartData returns empty category chart data.
func NewChartData() *ChartData {
	return &ChartData{categories: &ChartDataCategories{}, numberFormat: numberFormatGeneral}
}

// Categories returns the chart's category set.
func (d *ChartData) Categories() *ChartDataCategories { return d.categories }

// AddCategory appends a category label.
func (d *ChartData) AddCategory(label string) *ChartDataCategory {
	return d.categories.Add(label)
}

// AddDateCategory appends a date category.
func (d *ChartData) AddDateCategory(t time.Time) *ChartDataCategory {
	return d.categories.AddDate(t)
}

// AddSeries appends a series with the given values. A nil value is a gap.
func (d *ChartData) AddSeries(name string, values []*float64) *ChartDataSeries {
	s := &ChartDataSeries{
		name:   name,
		values: values,
		index:  len(d.series),
		parent: d,
	}
	d.series = append(d.series, s)
	return s
}

// AddSeriesFloats is AddSeries for data with no gaps.
func (d *ChartData) AddSeriesFloats(name string, values []float64) *ChartDataSeries {
	ptrs := make([]*float64, len(values))
	for i := range values {
		v := values[i]
		ptrs[i] = &v
	}
	return d.AddSeries(name, ptrs)
}

// Series returns the chart's series.
func (d *ChartData) Series() []*ChartDataSeries { return d.series }

// NumberFormat returns the chart-level Excel number format.
func (d *ChartData) NumberFormat() string {
	if d.numberFormat == "" {
		return numberFormatGeneral
	}
	return d.numberFormat
}

// SetNumberFormat sets the chart-level Excel number format.
func (d *ChartData) SetNumberFormat(v string) { d.numberFormat = v }

// Validate reports data that cannot be written as a chart.
func (d *ChartData) Validate() error {
	if len(d.series) == 0 {
		return &exc.ValueError{Msg: "chart data contains no series"}
	}

	// XY and bubble data has no categories at all: every point carries its own
	// X value, so requiring categories would reject valid scatter data.
	if d.hasXYLayout() {
		for _, s := range d.series {
			if s.xValues == nil {
				return &exc.ValueError{Msg: fmt.Sprintf(
					"series %q has no X values, but other series in this chart do; "+
						"XY and category series cannot be mixed", s.Name())}
			}
			if len(s.xValues) != len(s.values) {
				return &exc.ValueError{Msg: fmt.Sprintf(
					"series %q has %d X values and %d Y values",
					s.Name(), len(s.xValues), len(s.values))}
			}
		}
		return nil
	}

	if err := d.categories.Validate(); err != nil {
		return err
	}
	if d.categories.Len() == 0 {
		return &exc.ValueError{Msg: "chart data contains no categories"}
	}
	return nil
}

// CategoriesRef returns the worksheet reference to the category labels,
// excluding the column heading.
func (d *ChartData) CategoriesRef() (string, error) {
	depth := d.categories.Depth()
	if depth == 0 {
		return "", &exc.ValueError{Msg: "chart data contains no categories"}
	}
	rightCol, err := xlsx.ColumnRef(depth)
	if err != nil {
		return "", err
	}
	return fmt.Sprintf("Sheet1!$A$2:$%s$%d", rightCol, d.categories.LeafCount()+1), nil
}

// seriesColLetter returns the worksheet column holding a series' values.
func (d *ChartData) seriesColLetter(s *ChartDataSeries) (string, error) {
	return xlsx.ColumnRef(1 + d.categories.Depth() + s.Index())
}

// SeriesNameRef returns the worksheet reference to a series' name cell, which
// doubles as the column heading for its values.
func (d *ChartData) SeriesNameRef(s *ChartDataSeries) (string, error) {
	col, err := d.seriesColLetter(s)
	if err != nil {
		return "", err
	}
	return fmt.Sprintf("Sheet1!$%s$1", col), nil
}

// ValuesRef returns the worksheet reference to a series' values, excluding the
// column heading.
func (d *ChartData) ValuesRef(s *ChartDataSeries) (string, error) {
	col, err := d.seriesColLetter(s)
	if err != nil {
		return "", err
	}
	return fmt.Sprintf("Sheet1!$%s$2:$%s$%d", col, col, s.Len()+1), nil
}

// XlsxBlob builds the embedded workbook holding this chart's data.
//
// Layout, ported from CategoryWorkbookWriter: categories occupy the leftmost
// columns starting at row 2, one column per hierarchy level with leaves
// rightmost; each series follows as a further column with its name in row 1.
func (d *ChartData) XlsxBlob() ([]byte, error) {
	if err := d.Validate(); err != nil {
		return nil, err
	}
	if d.hasXYLayout() {
		return d.xlsxBlobXY()
	}

	wb := xlsx.New()
	sheet := wb.Sheet()

	catFormat := wb.AddFormat(d.categories.NumberFormat())
	depth := d.categories.Depth()

	for idx, level := range d.categories.Levels() {
		col := depth - idx - 1
		sheet.SetColumnWidth(col, 10) // wide enough for a date
		for _, entry := range level {
			row := entry.Idx + 1
			if entry.IsDate {
				sheet.WriteNumber(row, col, entry.Serial, catFormat)
				continue
			}
			sheet.WriteString(row, col, entry.Label, catFormat)
		}
	}

	for idx, series := range d.series {
		seriesFormat := wb.AddFormat(series.NumberFormat())
		col := idx + depth
		sheet.WriteString(0, col, series.Name(), 0)
		for row, v := range series.Values() {
			if v == nil {
				sheet.WriteBlank(row+1, col, seriesFormat)
				continue
			}
			sheet.WriteNumber(row+1, col, *v, seriesFormat)
		}
	}

	return wb.Bytes()
}

// XY and bubble chart data, ported from XyChartData, BubbleChartData and their
// series and data-point classes in pptx/chart/data.py.
//
// An XY chart has no categories: every data point carries its own X value, so
// two points may share an X and the points are plotted in the order given
// rather than sorted. A bubble chart is an XY chart whose markers are scaled by
// a third value.
//
// python-pptx models these as a separate class hierarchy. Here they are the
// same ChartData carrying per-point X values and sizes, because the writer that
// turns data into XML is shared and a parallel hierarchy would mean a second
// copy of it. The distinction that matters — whether a series has its own X
// values — is a property of the series, and is what the writer branches on.

// XYPoint is one point of an XY series.
type XYPoint struct{ X, Y float64 }

// BubblePoint is one point of a bubble series, with the size that scales its
// marker.
type BubblePoint struct{ X, Y, Size float64 }

// AddXYSeries appends a series of explicit (x, y) points.
//
// Use this for scatter charts rather than AddSeries, which derives X values
// from the category labels and so cannot express two points at the same X.
func (d *ChartData) AddXYSeries(name string, points []XYPoint) *ChartDataSeries {
	xs := make([]*float64, len(points))
	ys := make([]*float64, len(points))
	for i, p := range points {
		x, y := p.X, p.Y
		xs[i], ys[i] = &x, &y
	}
	s := &ChartDataSeries{
		name: name, values: ys, xValues: xs,
		index: len(d.series), parent: d,
	}
	d.series = append(d.series, s)
	return s
}

// AddBubbleSeries appends a series of explicit (x, y, size) points.
func (d *ChartData) AddBubbleSeries(name string, points []BubblePoint) *ChartDataSeries {
	xs := make([]*float64, len(points))
	ys := make([]*float64, len(points))
	sizes := make([]*float64, len(points))
	for i, p := range points {
		x, y, size := p.X, p.Y, p.Size
		xs[i], ys[i], sizes[i] = &x, &y, &size
	}
	s := &ChartDataSeries{
		name: name, values: ys, xValues: xs, bubbleSizes: sizes,
		index: len(d.series), parent: d,
	}
	d.series = append(d.series, s)
	return s
}

// XValues returns the series' own X values, nil when it has none.
//
// A series added with AddSeries has none, and its X values come from the
// category labels instead.
func (s *ChartDataSeries) XValues() []*float64 { return s.xValues }

// BubbleSizes returns the series' bubble sizes, nil when it has none.
func (s *ChartDataSeries) BubbleSizes() []*float64 { return s.bubbleSizes }

// HasOwnXValues reports whether the series carries explicit X values.
func (s *ChartDataSeries) HasOwnXValues() bool { return s.xValues != nil }

// hasXYLayout reports whether the data should use the XY worksheet layout,
// where each series gets its own table rather than sharing a category column.
func (d *ChartData) hasXYLayout() bool {
	for _, s := range d.series {
		if s.xValues != nil {
			return true
		}
	}
	return false
}

// seriesTableRowOffset returns the number of worksheet rows preceding a
// series' table in the XY layout.
//
// Each series gets a heading row and a blank spacer row, then one row per data
// point, so the tables stack down the sheet rather than sitting side by side.
func (d *ChartData) seriesTableRowOffset(s *ChartDataSeries) int {
	offset := s.Index() * 2
	for _, prior := range d.series {
		if prior == s {
			break
		}
		offset += prior.Len()
	}
	return offset
}

// XValuesRef returns the worksheet reference to a series' X values.
func (d *ChartData) XValuesRef(s *ChartDataSeries) string {
	top := d.seriesTableRowOffset(s) + 2
	return fmt.Sprintf("Sheet1!$A$%d:$A$%d", top, top+s.Len()-1)
}

// XYValuesRef returns the worksheet reference to a series' Y values in the XY
// layout, which is a different column from the category layout's.
func (d *ChartData) XYValuesRef(s *ChartDataSeries) string {
	top := d.seriesTableRowOffset(s) + 2
	return fmt.Sprintf("Sheet1!$B$%d:$B$%d", top, top+s.Len()-1)
}

// XYSeriesNameRef returns the worksheet reference to a series' name cell in the
// XY layout.
func (d *ChartData) XYSeriesNameRef(s *ChartDataSeries) string {
	return fmt.Sprintf("Sheet1!$B$%d", d.seriesTableRowOffset(s)+1)
}

// BubbleSizesRef returns the worksheet reference to a series' bubble sizes.
func (d *ChartData) BubbleSizesRef(s *ChartDataSeries) string {
	top := d.seriesTableRowOffset(s) + 2
	return fmt.Sprintf("Sheet1!$C$%d:$C$%d", top, top+s.Len()-1)
}

// xlsxBlobXY builds the embedded workbook in the XY and bubble layout.
//
// Ported from XyWorkbookWriter and BubbleWorkbookWriter: each series gets its
// own two- or three-column table — X in column A, Y in column B with the series
// name as its heading, and bubble sizes in column C — stacked down the sheet.
func (d *ChartData) xlsxBlobXY() ([]byte, error) {
	wb := xlsx.New()
	sheet := wb.Sheet()
	chartFormat := wb.AddFormat(d.NumberFormat())

	for _, series := range d.series {
		seriesFormat := wb.AddFormat(series.NumberFormat())
		offset := d.seriesTableRowOffset(series)

		writeColumn(sheet, offset+1, 0, series.XValues(), chartFormat)
		sheet.WriteString(offset, 1, series.Name(), 0)
		writeColumn(sheet, offset+1, 1, series.Values(), seriesFormat)

		if sizes := series.BubbleSizes(); sizes != nil {
			sheet.WriteString(offset, 2, "Size", 0)
			writeColumn(sheet, offset+1, 2, sizes, chartFormat)
		}
	}

	return wb.Bytes()
}

// writeColumn writes a column of optional numbers, leaving a gap blank.
func writeColumn(sheet *xlsx.Worksheet, row, col int, values []*float64, format int) {
	for i, v := range values {
		if v == nil {
			sheet.WriteBlank(row+i, col, format)
			continue
		}
		sheet.WriteNumber(row+i, col, *v, format)
	}
}
