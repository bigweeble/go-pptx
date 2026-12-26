// Package templates embeds the asset files go-pptx ships.
//
// The assets are copied verbatim from python-pptx; see README.md in this
// directory for provenance and licensing.
package templates

import (
	_ "embed"
)

// DefaultPPTX is the empty presentation used when Presentation() is called with
// no file, ported from pptx/templates/default.pptx.
//
//go:embed default.pptx
var DefaultPPTX []byte

// NotesXML seeds a new notes slide.
//
//go:embed notes.xml
var NotesXML []byte

// NotesMasterXML seeds a new notes master.
//
//go:embed notesMaster.xml
var NotesMasterXML []byte

// ThemeXML seeds a theme part for a newly created notes master.
//
//go:embed theme.xml
var ThemeXML []byte

// DocxIconEMF is the default icon for an embedded Word document.
//
//go:embed docx-icon.emf
var DocxIconEMF []byte

// PptxIconEMF is the default icon for an embedded PowerPoint presentation.
//
//go:embed pptx-icon.emf
var PptxIconEMF []byte

// XlsxIconEMF is the default icon for an embedded Excel workbook.
//
//go:embed xlsx-icon.emf
var XlsxIconEMF []byte

// GenericIconEMF is the default icon for an embedded object of any other type.
//
//go:embed generic-icon.emf
var GenericIconEMF []byte

// SpeakerPNG is the default poster frame for a movie shape, shown when the
// caller supplies no image of their own.
//
// Extracted from pptx.media.SPEAKER_IMAGE_BYTES, which python-pptx carries
// base64-encoded in source.
//
//go:embed speaker.png
var SpeakerPNG []byte
