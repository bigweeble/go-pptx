// Package oxml provides the XML object model underlying go-pptx: a mutable DOM,
// an lxml-compatible parser and serializer, an XPath subset evaluator, and the
// simple types that convert between XML attribute strings and Go values.
//
// Ported from pptx/oxml/. It replaces both lxml and python-pptx's `xmlchemy`
// metaclass ORM — see docs/design.md §4 for the design.
package oxml

import (
	"fmt"
	"sort"
	"strings"
)

// nsmap maps namespace prefix to namespace URI for all known PowerPoint XML
// namespaces.
//
// Ported verbatim from pptx.oxml.ns._nsmap. This map is the authority for
// prefix canonicalization: a document that spells the DrawingML namespace with
// some other prefix is normalized to "a" on parse, so tag names like "a:blip"
// are stable regardless of how the source file was written.
var nsmap = map[string]string{
	"a":        "http://schemas.openxmlformats.org/drawingml/2006/main",
	"c":        "http://schemas.openxmlformats.org/drawingml/2006/chart",
	"cp":       "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
	"ct":       "http://schemas.openxmlformats.org/package/2006/content-types",
	"dc":       "http://purl.org/dc/elements/1.1/",
	"dcmitype": "http://purl.org/dc/dcmitype/",
	"dcterms":  "http://purl.org/dc/terms/",
	"ep":       "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
	"i":        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
	"m":        "http://schemas.openxmlformats.org/officeDocument/2006/math",
	"mo":       "http://schemas.microsoft.com/office/mac/office/2008/main",
	"mv":       "urn:schemas-microsoft-com:mac:vml",
	"o":        "urn:schemas-microsoft-com:office:office",
	"p":        "http://schemas.openxmlformats.org/presentationml/2006/main",
	"pd":       "http://schemas.openxmlformats.org/drawingml/2006/presentationDrawing",
	"pic":      "http://schemas.openxmlformats.org/drawingml/2006/picture",
	"pr":       "http://schemas.openxmlformats.org/package/2006/relationships",
	"r":        "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
	"sl":       "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout",
	"v":        "urn:schemas-microsoft-com:vml",
	"ve":       "http://schemas.openxmlformats.org/markup-compatibility/2006",
	"w":        "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
	"w10":      "urn:schemas-microsoft-com:office:word",
	"wne":      "http://schemas.microsoft.com/office/word/2006/wordml",
	"wp":       "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
	"xsi":      "http://www.w3.org/2001/XMLSchema-instance",
}

// pfxmap is the reverse of nsmap, URI to prefix.
//
// Ported from pptx.oxml.ns.pfxmap. Note that nsmap is not injective in
// principle, but is in practice for this table; the build below panics if that
// ever stops being true, rather than silently dropping a prefix.
var pfxmap = func() map[string]string {
	m := make(map[string]string, len(nsmap))
	for pfx, uri := range nsmap {
		if existing, dup := m[uri]; dup {
			panic(fmt.Sprintf(
				"oxml: namespace URI %q maps to both %q and %q; pfxmap would be ambiguous",
				uri, existing, pfx))
		}
		m[uri] = pfx
	}
	return m
}()

// The XML namespace itself is implicitly bound and never declared. It is not in
// nsmap (python-pptx does not list it either) but appears in real documents as
// xml:space and xml:lang.
const xmlNamespaceURI = "http://www.w3.org/XML/1998/namespace"

// NamespacePrefixedTag is a tag name of the form "p:body" that knows its parts.
//
// Ported from pptx.oxml.ns.NamespacePrefixedTag.
type NamespacePrefixedTag struct {
	prefix    string
	localPart string
	nsURI     string
}

// NewNamespacePrefixedTag parses a prefixed tag such as "a:blip".
//
// It panics if the tag has no prefix or the prefix is not a known namespace,
// mirroring python-pptx, where both cases raise (ValueError from split, KeyError
// from the nsmap lookup). Every call site passes a compile-time constant, so a
// failure here is a programming error rather than bad input.
func NewNamespacePrefixedTag(nstag string) NamespacePrefixedTag {
	pfx, local, found := strings.Cut(nstag, ":")
	if !found {
		panic(fmt.Sprintf("oxml: %q is not a namespace-prefixed tag name", nstag))
	}
	uri, ok := nsmap[pfx]
	if !ok {
		panic(fmt.Sprintf("oxml: unknown namespace prefix %q in tag %q", pfx, nstag))
	}
	return NamespacePrefixedTag{prefix: pfx, localPart: local, nsURI: uri}
}

// NamespacePrefixedTagFromClarkName parses a Clark-notation name such as
// "{http://…/main}blip" into its prefixed form.
//
// Ported from NamespacePrefixedTag.from_clark_name.
func NamespacePrefixedTagFromClarkName(clarkName string) NamespacePrefixedTag {
	if !strings.HasPrefix(clarkName, "{") {
		panic(fmt.Sprintf("oxml: %q is not a Clark-notation name", clarkName))
	}
	uri, local, found := strings.Cut(clarkName[1:], "}")
	if !found {
		panic(fmt.Sprintf("oxml: %q is not a Clark-notation name", clarkName))
	}
	pfx, ok := pfxmap[uri]
	if !ok {
		panic(fmt.Sprintf("oxml: unknown namespace URI %q", uri))
	}
	return NamespacePrefixedTag{prefix: pfx, localPart: local, nsURI: uri}
}

// ClarkName returns the tag in Clark notation, e.g. "{http://…/main}blip".
func (t NamespacePrefixedTag) ClarkName() string {
	return "{" + t.nsURI + "}" + t.localPart
}

// LocalPart returns the part after the colon, e.g. "blip" for "a:blip".
func (t NamespacePrefixedTag) LocalPart() string { return t.localPart }

// NSPfx returns the namespace prefix, e.g. "a" for "a:blip".
func (t NamespacePrefixedTag) NSPfx() string { return t.prefix }

// NSURI returns the namespace URI the prefix maps to.
func (t NamespacePrefixedTag) NSURI() string { return t.nsURI }

// String returns the prefixed tag, e.g. "a:blip".
func (t NamespacePrefixedTag) String() string { return t.prefix + ":" + t.localPart }

// NSMap returns the prefix-to-URI mapping for the given prefixes.
//
// Ported from pptx.oxml.ns.namespaces (aliased there as nsmap). Panics on an
// unknown prefix, matching Python's KeyError.
func NSMap(prefixes ...string) map[string]string {
	m := make(map[string]string, len(prefixes))
	for _, pfx := range prefixes {
		uri, ok := nsmap[pfx]
		if !ok {
			panic(fmt.Sprintf("oxml: unknown namespace prefix %q", pfx))
		}
		m[pfx] = uri
	}
	return m
}

// NSDecls returns xmlns declarations for the given prefixes, space separated and
// in the order given.
//
// Ported from pptx.oxml.ns.nsdecls. Order is significant: it becomes attribute
// order in the serialized output, which the differential harness compares.
func NSDecls(prefixes ...string) string {
	parts := make([]string, 0, len(prefixes))
	for _, pfx := range prefixes {
		uri, ok := nsmap[pfx]
		if !ok {
			panic(fmt.Sprintf("oxml: unknown namespace prefix %q", pfx))
		}
		parts = append(parts, `xmlns:`+pfx+`="`+uri+`"`)
	}
	return strings.Join(parts, " ")
}

// NSURI returns the namespace URI for a prefix.
//
// Ported from pptx.oxml.ns.nsuri.
func NSURI(nspfx string) string {
	uri, ok := nsmap[nspfx]
	if !ok {
		panic(fmt.Sprintf("oxml: unknown namespace prefix %q", nspfx))
	}
	return uri
}

// QN converts a prefixed tag name to Clark notation.
//
// Ported from pptx.oxml.ns.qn. python-pptx uses Clark names as lxml's internal
// tag representation; go-pptx stores prefixed names directly in Element.Tag, so
// QN exists mainly for interoperating with code and tests that think in Clark
// names.
func QN(namespacePrefixedTag string) string {
	return NewNamespacePrefixedTag(namespacePrefixedTag).ClarkName()
}

// KnownPrefixes returns the sorted list of namespace prefixes in the map. Test
// and diagnostic helper; not part of the python-pptx surface.
func KnownPrefixes() []string {
	out := make([]string, 0, len(nsmap))
	for pfx := range nsmap {
		out = append(out, pfx)
	}
	sort.Strings(out)
	return out
}
