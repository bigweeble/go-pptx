package opc

import (
	"sort"

	"github.com/bigweeble/go-pptx/oxml"
)

// Ported from pptx/opc/oxml.py — the OPC-local element classes.
//
// These parts are written with a DEFAULT namespace (`<Relationships xmlns=…>`),
// so they are built with oxml.NewDefaultNSElement to serialize unprefixed while
// still carrying a canonical Tag for matching.

// CT_Relationship is a `<Relationship>` element.
type CT_Relationship struct{ *oxml.Element }

// RID is the `Id` attribute.
func (e *CT_Relationship) RID() string { return e.MustGet("Id") }

// Reltype is the `Type` attribute.
func (e *CT_Relationship) Reltype() string { return e.MustGet("Type") }

// TargetRef is the `Target` attribute — a partname or an external URI.
func (e *CT_Relationship) TargetRef() string { return e.MustGet("Target") }

// TargetMode is the `TargetMode` attribute, defaulting to Internal when absent.
func (e *CT_Relationship) TargetMode() string {
	return e.GetDefault("TargetMode", RTM_INTERNAL)
}

// IsExternal reports whether the relationship targets something outside the
// package.
func (e *CT_Relationship) IsExternal() bool { return e.TargetMode() == RTM_EXTERNAL }

// newCTRelationship builds a `<Relationship>` element.
//
// Note the attribute order — Id, Type, Target, then TargetMode only when
// external. python-pptx sets them in that order and lxml preserves insertion
// order, so this ordering is part of matching its output.
func newCTRelationship(rID, reltype, targetRef, targetMode string) *CT_Relationship {
	el := oxml.NewDefaultNSElement("pr:Relationship", false)
	el.SetAttr("Id", rID)
	el.SetAttr("Type", reltype)
	el.SetAttr("Target", targetRef)
	// python-pptx assigns TargetMode through an OptionalAttribute whose default
	// is Internal, and assigning the default removes the attribute — so an
	// internal relationship carries no TargetMode at all.
	if targetMode != RTM_INTERNAL {
		el.SetAttr("TargetMode", targetMode)
	}
	return &CT_Relationship{el}
}

// CT_Relationships is the `<Relationships>` root element of a .rels part.
type CT_Relationships struct{ *oxml.Element }

// NewCTRelationships returns an empty `<Relationships>` element.
func NewCTRelationships() *CT_Relationships {
	return &CT_Relationships{oxml.NewDefaultNSElement("pr:Relationships", true)}
}

// RelationshipLst returns the child `<Relationship>` elements in document order.
func (e *CT_Relationships) RelationshipLst() []*CT_Relationship {
	nodes := e.FindAll("pr:Relationship")
	out := make([]*CT_Relationship, 0, len(nodes))
	for _, n := range nodes {
		out = append(out, &CT_Relationship{n})
	}
	return out
}

// AddRel appends a `<Relationship>` child with the given attributes.
func (e *CT_Relationships) AddRel(rID, reltype, target string, isExternal bool) *CT_Relationship {
	targetMode := RTM_INTERNAL
	if isExternal {
		targetMode = RTM_EXTERNAL
	}
	rel := newCTRelationship(rID, reltype, target, targetMode)
	e.Append(rel.Element)
	return rel
}

// XMLFileBytes returns the .rels part bytes, with XML declaration.
func (e *CT_Relationships) XMLFileBytes() []byte {
	return oxml.SerializePartXML(e.Element)
}

// CT_Default is a `<Default>` element in [Content_Types].xml.
type CT_Default struct{ *oxml.Element }

// Extension is the `Extension` attribute.
func (e *CT_Default) Extension() string { return e.MustGet("Extension") }

// ContentType is the `ContentType` attribute.
func (e *CT_Default) ContentType() string { return e.MustGet("ContentType") }

// CT_Override is an `<Override>` element in [Content_Types].xml.
type CT_Override struct{ *oxml.Element }

// PartName is the `PartName` attribute.
func (e *CT_Override) PartName() string { return e.MustGet("PartName") }

// ContentType is the `ContentType` attribute.
func (e *CT_Override) ContentType() string { return e.MustGet("ContentType") }

// CT_Types is the `<Types>` root element of [Content_Types].xml.
type CT_Types struct{ *oxml.Element }

// NewCTTypes returns an empty `<Types>` element.
func NewCTTypes() *CT_Types {
	return &CT_Types{oxml.NewDefaultNSElement("ct:Types", true)}
}

// DefaultLst returns the child `<Default>` elements.
func (e *CT_Types) DefaultLst() []*CT_Default {
	nodes := e.FindAll("ct:Default")
	out := make([]*CT_Default, 0, len(nodes))
	for _, n := range nodes {
		out = append(out, &CT_Default{n})
	}
	return out
}

// OverrideLst returns the child `<Override>` elements.
func (e *CT_Types) OverrideLst() []*CT_Override {
	nodes := e.FindAll("ct:Override")
	out := make([]*CT_Override, 0, len(nodes))
	for _, n := range nodes {
		out = append(out, &CT_Override{n})
	}
	return out
}

// AddDefault appends a `<Default>` child.
func (e *CT_Types) AddDefault(ext, contentType string) *CT_Default {
	el := oxml.NewDefaultNSElement("ct:Default", false)
	el.SetAttr("Extension", ext)
	el.SetAttr("ContentType", contentType)
	e.Append(el)
	return &CT_Default{el}
}

// AddOverride appends an `<Override>` child.
func (e *CT_Types) AddOverride(partname PackURI, contentType string) *CT_Override {
	el := oxml.NewDefaultNSElement("ct:Override", false)
	el.SetAttr("PartName", string(partname))
	el.SetAttr("ContentType", contentType)
	e.Append(el)
	return &CT_Override{el}
}

// contentTypesXMLFor composes the [Content_Types].xml element for parts.
//
// Ported from _ContentTypesItem. Defaults are sorted by extension and overrides
// by partname — python-pptx does this "as an aid to testing and readability",
// and since the differential harness compares bytes, the sort is required for
// parity rather than merely tidy.
func contentTypesXMLFor(parts []*Part) *CT_Types {
	defaults, overrides := defaultsAndOverrides(parts)

	types := NewCTTypes()

	exts := make([]string, 0, len(defaults))
	for ext := range defaults {
		exts = append(exts, ext)
	}
	sort.Strings(exts)
	for _, ext := range exts {
		types.AddDefault(ext, defaults[ext])
	}

	partnames := make([]string, 0, len(overrides))
	for pn := range overrides {
		partnames = append(partnames, pn)
	}
	sort.Strings(partnames)
	for _, pn := range partnames {
		types.AddOverride(PackURI(pn), overrides[pn])
	}

	return types
}

// defaultsAndOverrides classifies each part as covered by a Default element or
// needing an Override.
//
// The "rels" and "xml" defaults are seeded unconditionally, matching
// python-pptx's CaseInsensitiveDict(rels=…, xml=…).
func defaultsAndOverrides(parts []*Part) (map[string]string, map[string]string) {
	defaults := map[string]string{
		"rels": CT_OPC_RELATIONSHIPS,
		"xml":  CT_XML,
	}
	overrides := map[string]string{}

	for _, part := range parts {
		ext := part.Partname.Ext()
		if isDefaultContentType(ext, part.ContentType) {
			defaults[ext] = part.ContentType
		} else {
			overrides[string(part.Partname)] = part.ContentType
		}
	}
	return defaults, overrides
}

// isDefaultContentType reports whether (ext, contentType) appears in the
// default-content-types table. The extension is matched case-insensitively,
// mirroring python-pptx's `(ext.lower(), content_type) in default_content_types`.
func isDefaultContentType(ext, contentType string) bool {
	lower := lowerASCII(ext)
	for _, pair := range defaultContentTypes {
		if pair.Ext == lower && pair.ContentType == contentType {
			return true
		}
	}
	return false
}

func lowerASCII(s string) string {
	b := []byte(s)
	for i := range b {
		if b[i] >= 'A' && b[i] <= 'Z' {
			b[i] += 'a' - 'A'
		}
	}
	return string(b)
}
