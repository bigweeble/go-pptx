package pptx

import (
	"fmt"
	"os"

	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/opc"
	"github.com/bigweeble/go-pptx/oxml"
	"github.com/bigweeble/go-pptx/templates"
	"github.com/bigweeble/go-pptx/util"
)

// Ported from pptx/parts/embeddedpackage.py and the OLE portions of
// pptx/shapes/shapetree.py.

// Default icon size for an embedded object whose prog id is not a PROG_ID
// member, and the default size of the icon image itself.
const (
	defaultOleIconWidth  = util.Length(965200)
	defaultOleIconHeight = util.Length(609600)
)

// OleObjectOptions carries the optional arguments to AddOleObject.
//
// python-pptx takes these as keyword arguments with defaults; Go has neither,
// so an options struct keeps the common call short while leaving every knob
// reachable.
type OleObjectOptions struct {
	// Width and Height size the icon on the slide. Both default to the
	// PROG_ID's own size when one is used, avoiding a stretched icon.
	Width, Height *util.Length
	// IconFile replaces the default icon image. Any supported image format
	// works; PowerPoint itself uses EMF.
	IconFile string
	// IconBlob is IconFile's in-memory equivalent.
	IconBlob []byte
	// IconWidth and IconHeight state the icon image's own size, which must be
	// given with a custom icon to avoid stretching and unwanted resizing when
	// the object is opened.
	IconWidth, IconHeight *util.Length
}

// AddOleObject embeds a file as an OLE object, displayed as an icon.
//
// progID identifies the application that opens the object. Pass a PROG_ID
// member via ProgIDOf for Word, PowerPoint or Excel files — that supplies the
// right content type, icon and default size — or any string such as
// "Adobe.Exchange.7" determined by inspecting XML PowerPoint produced.
func (s *baseGroupShapes) AddOleObject(objectPath, progID string, left, top util.Length, opts *OleObjectOptions) (*GraphicFrame, error) {
	blob, err := os.ReadFile(objectPath)
	if err != nil {
		return nil, fmt.Errorf("pptx: reading OLE object %q: %w", objectPath, err)
	}
	return s.AddOleObjectFromBytes(blob, progID, left, top, opts)
}

// AddOleObjectFromBytes embeds an in-memory file as an OLE object.
func (s *baseGroupShapes) AddOleObjectFromBytes(blob []byte, progID string, left, top util.Length, opts *OleObjectOptions) (*GraphicFrame, error) {
	if s.part == nil {
		return nil, &exc.ValueError{Msg: "OLE objects can only be added to a slide"}
	}
	if err := oxml.CheckXMLText(progID); err != nil {
		return nil, &exc.ValueError{Msg: fmt.Sprintf("OLE progID %q: %v", progID, err)}
	}
	if opts == nil {
		opts = &OleObjectOptions{}
	}

	pkg := s.part.pkg

	objectPart, err := pkg.addEmbeddedPackagePart(progID, blob)
	if err != nil {
		return nil, err
	}
	objectRID := s.part.part.RelateTo(objectPart, opc.RT_OLE_OBJECT)

	iconImage, err := oleIconImage(progID, opts)
	if err != nil {
		return nil, err
	}
	iconPart, err := pkg.getOrAddImagePart(iconImage)
	if err != nil {
		return nil, err
	}
	iconRID := s.part.part.RelateTo(iconPart.Part(), opc.RT_IMAGE)

	cx, cy := oleFrameSize(progID, opts)
	imgW, imgH := oleIconSize(opts)

	id := s.nextShapeID()
	frame := oxml.NewOleObjectGraphicFrame(id, nextName("Object", id),
		objectRID, progID, iconRID, left, top, cx, cy, imgW, imgH)
	s.spTree.InsertElementBefore(frame.Element, "p:extLst")
	s.spTree.RecalculateExtents()

	return &GraphicFrame{baseShape: baseShape{
		element: &oxml.BaseShapeElement{Element: frame.Element}, part: s.part,
	}}, nil
}

// ProgIDOf returns the prog-id string for a PROG_ID member, for passing to
// AddOleObject.
func ProgIDOf(p enum.PROG_ID) string { return p.ProgID() }

// progIDMember returns the PROG_ID member matching a prog-id string, and
// whether there is one.
func progIDMember(progID string) (enum.PROG_ID, bool) {
	for _, p := range []enum.PROG_ID{
		enum.PROG_ID_DOCX, enum.PROG_ID_PPTX, enum.PROG_ID_XLSX,
	} {
		if p.ProgID() == progID {
			return p, true
		}
	}
	return 0, false
}

// oleFrameSize returns the icon's size on the slide.
//
// A PROG_ID member supplies its own default, which is the size PowerPoint uses
// for that file type and therefore the one that does not look stretched.
func oleFrameSize(progID string, opts *OleObjectOptions) (util.Length, util.Length) {
	cx, cy := defaultOleIconWidth, defaultOleIconHeight
	if member, ok := progIDMember(progID); ok {
		cx, cy = member.Width(), member.Height()
	}
	if opts.Width != nil {
		cx = *opts.Width
	}
	if opts.Height != nil {
		cy = *opts.Height
	}
	return cx, cy
}

// oleIconSize returns the icon image's own dimensions.
func oleIconSize(opts *OleObjectOptions) (util.Length, util.Length) {
	w, h := defaultOleIconWidth, defaultOleIconHeight
	if opts.IconWidth != nil {
		w = *opts.IconWidth
	}
	if opts.IconHeight != nil {
		h = *opts.IconHeight
	}
	return w, h
}

// oleIconImage returns the image shown in place of the embedded object.
func oleIconImage(progID string, opts *OleObjectOptions) (*Image, error) {
	switch {
	case len(opts.IconBlob) > 0:
		return ImageFromBlob(opts.IconBlob, "icon.emf")
	case opts.IconFile != "":
		return ImageFromFile(opts.IconFile)
	}

	// A PROG_ID member names its own icon; anything else gets the generic one.
	blob, filename := templates.GenericIconEMF, "generic-icon.emf"
	if member, ok := progIDMember(progID); ok {
		filename = member.IconFilename()
		switch member {
		case enum.PROG_ID_DOCX:
			blob = templates.DocxIconEMF
		case enum.PROG_ID_PPTX:
			blob = templates.PptxIconEMF
		case enum.PROG_ID_XLSX:
			blob = templates.XlsxIconEMF
		}
	}
	return ImageFromBlob(blob, filename)
}

// addEmbeddedPackagePart stores the embedded file as a package part.
//
// Ported from EmbeddedPackagePart.factory: an Office file type gets a
// distinguished partname and content type, so PowerPoint recognizes it as that
// application's document; anything else is a generic OLE binary.
func (p *Package) addEmbeddedPackagePart(progID string, blob []byte) (*opc.Part, error) {
	tmpl := "/ppt/embeddings/oleObject%d.bin"
	contentType := opc.CT_OFC_OLE_OBJECT

	if member, ok := progIDMember(progID); ok {
		switch member {
		case enum.PROG_ID_DOCX:
			tmpl = "/ppt/embeddings/Microsoft_Word_Document%d.docx"
			contentType = opc.CT_WML_DOCUMENT
		case enum.PROG_ID_PPTX:
			tmpl = "/ppt/embeddings/Microsoft_PowerPoint_Presentation%d.pptx"
			contentType = opc.CT_PML_PRESENTATION
		case enum.PROG_ID_XLSX:
			tmpl = "/ppt/embeddings/Microsoft_Excel_Sheet%d.xlsx"
			contentType = opc.CT_SML_SHEET
		}
	}

	part := opc.NewPart(p.pkg.NextPartname(tmpl), contentType, blob, p.pkg)
	p.pkg.AddPart(part)
	return part, nil
}

// HasOleObject reports whether the graphic frame embeds an OLE object.
func (f *GraphicFrame) HasOleObject() bool {
	return oxml.AsGraphicFrame(f.element.Element).HasOleObject()
}

// OleFormat exposes an embedded OLE object's properties.
type OleFormat struct{ oleObj *oxml.Element }

// OleFormat returns the frame's OLE object properties, or nil when it holds
// something else.
func (f *GraphicFrame) OleFormat() *OleFormat {
	oleObj := oxml.AsGraphicFrame(f.element.Element).OleObj()
	if oleObj == nil {
		return nil
	}
	return &OleFormat{oleObj: oleObj}
}

// ProgID returns the prog id identifying the embedded object's application.
func (o *OleFormat) ProgID() string { return o.oleObj.GetDefault("progId", "") }

// ShowAsIcon reports whether the object is displayed as an icon rather than a
// preview.
func (o *OleFormat) ShowAsIcon() bool {
	return o.oleObj.GetDefault("showAsIcon", "0") == "1"
}
