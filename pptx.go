package pptx

import (
	"fmt"

	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/opc"
	"github.com/bigweeble/go-pptx/templates"
)

// Ported from pptx/api.py.

// validPresentationContentTypes are the content types a main document part may
// have for the package to be a PowerPoint file.
var validPresentationContentTypes = map[string]bool{
	opc.CT_PML_PRESENTATION_MAIN: true,
	opc.CT_PML_PRES_MACRO_MAIN:   true,
	opc.CT_PML_TEMPLATE_MAIN:     true,
	opc.CT_PML_SLIDESHOW_MAIN:    true,
}

// New returns a Presentation built on the default template — the equivalent of
// calling python-pptx's Presentation() with no argument.
//
// The template names python-pptx's author as the last person to modify it. That
// is replaced here rather than in the template, which is kept identical to
// python-pptx's.
func New() (*Presentation, error) {
	prs, err := OpenBytes(templates.DefaultPPTX)
	if err != nil {
		return nil, err
	}
	prs.CoreProperties().SetLastModifiedBy(defaultLastModifiedBy)
	return prs, nil
}

// Open loads a presentation from a .pptx file.
//
// Ported from pptx.api.Presentation. Go has no default arguments, so the
// no-argument form is New and the file form is Open.
func Open(path string) (*Presentation, error) {
	pkg, err := opc.OpenPackage(path)
	if err != nil {
		return nil, err
	}
	return presentationFrom(pkg, path)
}

// OpenBytes loads a presentation from a .pptx file held in memory.
func OpenBytes(data []byte) (*Presentation, error) {
	pkg, err := opc.OpenPackageBytes(data)
	if err != nil {
		return nil, err
	}
	return presentationFrom(pkg, "<bytes>")
}

// presentationFrom validates that the package is a PowerPoint file and returns
// its Presentation.
func presentationFrom(opcPkg *opc.OpcPackage, source string) (*Presentation, error) {
	main, err := opcPkg.MainDocumentPart()
	if err != nil {
		return nil, &exc.ValueError{Msg: fmt.Sprintf(
			"file '%s' is not a PowerPoint file: no main document part", source)}
	}
	if !validPresentationContentTypes[main.ContentType] {
		return nil, &exc.ValueError{Msg: fmt.Sprintf(
			"file '%s' is not a PowerPoint file, content type is '%s'",
			source, main.ContentType)}
	}
	if main.Element == nil {
		return nil, &exc.ValueError{Msg: fmt.Sprintf(
			"file '%s' has an unparsed main document part", source)}
	}

	pkg := &Package{pkg: opcPkg}
	return pkg.PresentationPart().Presentation(), nil
}
