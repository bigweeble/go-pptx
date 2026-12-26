package opc

// Part-class selection, ported from pptx.opc.package.PartFactory together with
// the content_type_to_part_class_map in pptx/__init__.py.
//
// This distinction is load-bearing for round-trip fidelity, not an
// optimization. python-pptx parses a part into an element tree ONLY when a part
// class is registered for its content type; everything else stays a generic
// Part whose blob is the original bytes, returned unchanged on save. So
// theme1.xml, presProps.xml, viewProps.xml, tableStyles.xml and docProps/app.xml
// are copied through byte-for-byte — including their original
// `<?xml version="1.0" …?>` declaration with double quotes, which differs from
// the single quotes lxml emits when it serializes a tree it parsed.
//
// Parsing every XML part would therefore rewrite five parts of the default
// template that python-pptx leaves untouched.

// xmlPartContentTypes is the set of content types whose registered part class
// derives from XmlPart, meaning the part is parsed rather than kept as bytes.
//
// Image and media content types are registered in python-pptx too, but to
// ImagePart and MediaPart, which are binary — so they are deliberately absent
// here.
var xmlPartContentTypes = map[string]bool{
	CT_PML_PRESENTATION_MAIN: true,
	CT_PML_PRES_MACRO_MAIN:   true,
	CT_PML_TEMPLATE_MAIN:     true,
	CT_PML_SLIDESHOW_MAIN:    true,
	CT_OPC_CORE_PROPERTIES:   true,
	CT_PML_NOTES_MASTER:      true,
	CT_PML_NOTES_SLIDE:       true,
	CT_PML_SLIDE:             true,
	CT_PML_SLIDE_LAYOUT:      true,
	CT_PML_SLIDE_MASTER:      true,
	CT_DML_CHART:             true,
}

// RegisterXmlPartContentType marks a content type as one whose parts should be
// parsed into an element tree on load.
//
// Higher layers use this the way pptx/__init__.py extends PartFactory's map.
func RegisterXmlPartContentType(contentType string) {
	xmlPartContentTypes[contentType] = true
}

// IsXmlPartContentType reports whether parts of this content type are parsed.
func IsXmlPartContentType(contentType string) bool {
	return xmlPartContentTypes[contentType]
}
