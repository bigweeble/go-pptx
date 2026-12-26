package enum

// Ported from pptx/enum/shapes.py.
//
// PROG_ID is a plain Enum in python-pptx rather than a BaseEnum, and each member
// carries five fields, so it is hand-written rather than generated.

import (
	"fmt"

	"github.com/bigweeble/go-pptx/util"
)

// PROG_ID indicates the type of an OLE object in terms of the program used to
// open it.
//
// A member can be passed to SlideShapes.AddOleObject to specify a Microsoft
// Office file type, which then does not require several of the arguments needed
// to embed other object types.
type PROG_ID int32

const (
	// PROG_ID_DOCX identifies a Word document.
	PROG_ID_DOCX PROG_ID = iota
	// PROG_ID_PPTX identifies a PowerPoint presentation.
	PROG_ID_PPTX
	// PROG_ID_XLSX identifies an Excel workbook.
	PROG_ID_XLSX
)

type progIDFacts struct {
	value        string
	progID       string
	iconFilename string
	width        util.Length
	height       util.Length
}

// Values transcribed from pptx.enum.shapes.PROG_ID — see Task 5 Step 1.
var progIDTable = map[PROG_ID]progIDFacts{
	PROG_ID_DOCX: {"DOCX", "Word.Document.12", "docx-icon.emf", util.Emu(965200), util.Emu(609600)},
	PROG_ID_PPTX: {"PPTX", "PowerPoint.Show.12", "pptx-icon.emf", util.Emu(965200), util.Emu(609600)},
	PROG_ID_XLSX: {"XLSX", "Excel.Sheet.12", "xlsx-icon.emf", util.Emu(965200), util.Emu(609600)},
}

// String returns the member name, e.g. "DOCX".
func (e PROG_ID) String() string {
	if f, ok := progIDTable[e]; ok {
		return f.value
	}
	return "<unknown PROG_ID>"
}

// Validate returns an error if e is not a member of the enumeration.
//
// PROG_ID is a plain Enum in python-pptx and so has no validate() classmethod
// of its own, but every generated enumeration here offers one; this keeps the
// package's surface uniform. The message matches table.validate's wording.
func (e PROG_ID) Validate() error {
	if _, ok := progIDTable[e]; !ok {
		return fmt.Errorf("%d not a member of PROG_ID enumeration", int32(e))
	}
	return nil
}

// ProgID returns the OLE program identifier, e.g. "Excel.Sheet.12".
func (e PROG_ID) ProgID() string { return progIDTable[e].progID }

// IconFilename returns the name of the bundled icon image for this object type.
func (e PROG_ID) IconFilename() string { return progIDTable[e].iconFilename }

// Width returns the default display width for the embedded object's icon.
func (e PROG_ID) Width() util.Length { return progIDTable[e].width }

// Height returns the default display height for the embedded object's icon.
func (e PROG_ID) Height() util.Length { return progIDTable[e].height }
