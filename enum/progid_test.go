package enum_test

import (
	"strings"
	"testing"

	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/util"
)

func TestProgIDValidate(t *testing.T) {
	for _, id := range []enum.PROG_ID{enum.PROG_ID_DOCX, enum.PROG_ID_PPTX, enum.PROG_ID_XLSX} {
		if err := id.Validate(); err != nil {
			t.Errorf("%v.Validate() returned %v", id, err)
		}
	}
	err := enum.PROG_ID(99).Validate()
	if err == nil {
		t.Fatal("PROG_ID(99).Validate() succeeded, want error")
	}
	if !strings.Contains(err.Error(), "PROG_ID") || !strings.Contains(err.Error(), "99") {
		t.Errorf("error %q should name both the type and the value", err)
	}
}

func TestProgIDFields(t *testing.T) {
	for _, tc := range []struct {
		id           enum.PROG_ID
		progID       string
		iconFilename string
	}{
		{enum.PROG_ID_DOCX, "Word.Document.12", "docx-icon.emf"},
		{enum.PROG_ID_PPTX, "PowerPoint.Show.12", "pptx-icon.emf"},
		{enum.PROG_ID_XLSX, "Excel.Sheet.12", "xlsx-icon.emf"},
	} {
		if got := tc.id.ProgID(); got != tc.progID {
			t.Errorf("%v.ProgID() = %q, want %q", tc.id, got, tc.progID)
		}
		if got := tc.id.IconFilename(); got != tc.iconFilename {
			t.Errorf("%v.IconFilename() = %q, want %q", tc.id, got, tc.iconFilename)
		}
		if tc.id.Width() <= util.Length(0) {
			t.Errorf("%v.Width() = %d, want positive", tc.id, tc.id.Width())
		}
		if tc.id.Height() <= util.Length(0) {
			t.Errorf("%v.Height() = %d, want positive", tc.id, tc.id.Height())
		}
	}
}
