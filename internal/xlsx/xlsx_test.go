package xlsx_test

import (
	"os"
	"path/filepath"
	"testing"

	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/internal/xlsx"
)

// TestColumnRefMatchesPython pins the Excel column-letter scheme, which is not
// a plain base-26 conversion because Excel has no zero digit.
func TestColumnRefMatchesPython(t *testing.T) {
	cases := []int{1, 2, 25, 26, 27, 28, 51, 52, 53, 702, 703, 16384}

	for _, n := range cases {
		got, err := xlsx.ColumnRef(n)
		if err != nil {
			t.Errorf("ColumnRef(%d): %v", n, err)
			continue
		}
		want := pyexec.Run(t, `
def column_reference(column_number):
    col_ref = ""
    while column_number:
        remainder = column_number % 26
        if remainder == 0:
            remainder = 26
        col_ref = chr(ord("A") + remainder - 1) + col_ref
        column_number = (column_number - 1) // 26
    return col_ref
print(column_reference(`+itoa(n)+`))
`)
		if got != want {
			t.Errorf("ColumnRef(%d) = %q, python = %q", n, got, want)
		}
	}
}

func itoa(i int) string {
	if i == 0 {
		return "0"
	}
	var b [20]byte
	p := len(b)
	for i > 0 {
		p--
		b[p] = byte('0' + i%10)
		i /= 10
	}
	return string(b[p:])
}

// TestColumnRefRejectsOutOfRange checks the bounds python-pptx enforces.
func TestColumnRefRejectsOutOfRange(t *testing.T) {
	for _, n := range []int{0, -1, 16385} {
		if _, err := xlsx.ColumnRef(n); err == nil {
			t.Errorf("ColumnRef(%d) succeeded, want an error", n)
		}
	}
}

// TestWorkbookIsReadableByExcelTooling writes a workbook and has openpyxl read
// it back — the real test that the file is valid, since nothing in go-pptx
// parses it.
func TestWorkbookIsReadableByExcelTooling(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	wb := xlsx.New()
	sheet := wb.Sheet()
	dateFmt := wb.AddFormat("yyyy-mm-dd")

	sheet.WriteString(0, 0, "", 0)
	sheet.WriteString(0, 1, "Series 1", 0)
	sheet.WriteString(1, 0, "East", 0)
	sheet.WriteNumber(1, 1, 32.7, 0)
	sheet.WriteString(2, 0, "West", 0)
	sheet.WriteNumber(2, 1, 41, 0)
	sheet.WriteString(3, 0, "North & \"South\"", 0)
	sheet.WriteBlank(3, 1, 0)
	sheet.WriteNumber(4, 0, 45000, dateFmt)
	sheet.SetColumnWidth(0, 10)

	blob, err := wb.Bytes()
	if err != nil {
		t.Fatalf("Bytes: %v", err)
	}

	path := filepath.Join(t.TempDir(), "chart-data.xlsx")
	if err := os.WriteFile(path, blob, 0o600); err != nil {
		t.Fatalf("writing workbook: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
try:
    import openpyxl
except ImportError:
    print("SKIP")
    sys.exit(0)
wb = openpyxl.load_workbook(sys.argv[1])
ws = wb["Sheet1"]
rows = []
for row in ws.iter_rows(min_row=1, max_row=5, max_col=2, values_only=True):
    rows.append(",".join("" if v is None else str(v) for v in row))
print(";".join(rows))
`, path)

	if got == "SKIP" {
		t.Skip("openpyxl not installed; install it to validate the workbook")
	}

	// 45000 carries a date number-format, so openpyxl surfaces it as a date --
	// which is the format being applied correctly, not a discrepancy.
	want := ",Series 1;East,32.7;West,41;North & \"South\",;2023-03-15 00:00:00,"
	if got != want {
		t.Errorf("openpyxl read back:\n  got:  %s\n  want: %s", got, want)
	}
}
