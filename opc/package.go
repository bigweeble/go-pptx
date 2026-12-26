package opc

import (
	"fmt"
	"sort"
	"strconv"
	"strings"

	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/oxml"
)

// Ported from pptx/opc/package.py.

// Part is a package part: a partname, a content type, and either a binary blob
// or a parsed XML element.
//
// python-pptx has a Part/XmlPart class pair, with XmlPart holding a parsed
// element and computing its blob on demand. Go has no inheritance, so one type
// carries both representations and Blob() picks the right one — Element wins
// when present, exactly as XmlPart.blob overrides Part.blob.
type Part struct {
	Partname    PackURI
	ContentType string

	// Blob_ holds the bytes for a binary part (an image, a media file, an
	// embedded package). Ignored when Element is non-nil.
	Blob_ []byte

	// Element holds the parsed root element for an XML part.
	Element *oxml.Element

	// Rels are this part's relationships.
	Rels *Relationships

	// Package is the package this part belongs to.
	Package *OpcPackage
}

// NewPart returns a binary part.
func NewPart(partname PackURI, contentType string, blob []byte, pkg *OpcPackage) *Part {
	p := &Part{Partname: partname, ContentType: contentType, Blob_: blob, Package: pkg}
	p.Rels = NewRelationships(partname.BaseURI(), pkg)
	return p
}

// NewXmlPart returns an XML part wrapping a parsed element.
func NewXmlPart(partname PackURI, contentType string, element *oxml.Element, pkg *OpcPackage) *Part {
	p := &Part{Partname: partname, ContentType: contentType, Element: element, Package: pkg}
	p.Rels = NewRelationships(partname.BaseURI(), pkg)
	return p
}

// Blob returns the serialized bytes of this part.
func (p *Part) Blob() ([]byte, error) {
	if p.Element != nil {
		return serializeChecked(p.Partname, p.Element)
	}
	return p.Blob_, nil
}

// IsXML reports whether this part holds a parsed XML element.
func (p *Part) IsXML() bool { return p.Element != nil }

// PartRelatedBy returns the part this one is related to by reltype, erroring
// when there is not exactly one such relationship.
func (p *Part) PartRelatedBy(reltype string) (*Part, error) {
	return p.Rels.PartWithReltype(reltype)
}

// RelateTo forms a relationship from this part to target and returns its rId.
// Existing relationships of the same reltype and target are reused.
func (p *Part) RelateTo(target *Part, reltype string) string {
	return p.Rels.GetOrAddRel(reltype, target)
}

// RelateToExternal forms an external relationship and returns its rId.
func (p *Part) RelateToExternal(url, reltype string) string {
	return p.Rels.GetOrAddExtRel(reltype, url)
}

// RelatedPart returns the part this one is related to by rId.
func (p *Part) RelatedPart(rID string) (*Part, error) {
	rel, ok := p.Rels.Get(rID)
	if !ok {
		return nil, &exc.KeyError{Msg: fmt.Sprintf("no relationship with rId %q on %s", rID, p.Partname)}
	}
	if rel.IsExternal {
		return nil, &exc.ValueError{Msg: fmt.Sprintf("relationship %q is external", rID)}
	}
	return rel.Target, nil
}

// TargetRef returns the target reference string for rId — a URL for an external
// relationship, a partname otherwise.
func (p *Part) TargetRef(rID string) (string, error) {
	rel, ok := p.Rels.Get(rID)
	if !ok {
		return "", &exc.KeyError{Msg: fmt.Sprintf("no relationship with rId %q on %s", rID, p.Partname)}
	}
	if rel.IsExternal {
		return rel.TargetRef, nil
	}
	return string(rel.Target.Partname), nil
}

// ---------------------------------------------------------------------------
// Relationships
// ---------------------------------------------------------------------------

// Relationship is a single relationship from a source part to a target.
type Relationship struct {
	RID        string
	Reltype    string
	IsExternal bool

	// Target is the related part for an internal relationship.
	Target *Part
	// TargetRef is the raw target string: a URL when external, otherwise the
	// reference as written in the .rels part.
	TargetRef string

	// baseURI is the source part's base URI, used to render TargetRef relative
	// to the source when serializing.
	baseURI string
}

// TargetPartname returns the absolute partname of an internal relationship's
// target.
func (r *Relationship) TargetPartname() (PackURI, error) {
	if r.IsExternal {
		return "", &exc.ValueError{Msg: fmt.Sprintf(
			"target_partname is undefined for external relationship %q", r.RID)}
	}
	if r.Target != nil {
		return r.Target.Partname, nil
	}
	return PackURIFromRelRef(r.baseURI, r.TargetRef)
}

// Relationships is the collection of relationships belonging to one source
// part, or to the package itself.
type Relationships struct {
	baseURI string
	pkg     *OpcPackage

	rels  map[string]*Relationship
	order []string // rIds in insertion order
}

// NewRelationships returns an empty relationship collection for a source whose
// base URI is baseURI.
func NewRelationships(baseURI string, pkg *OpcPackage) *Relationships {
	return &Relationships{baseURI: baseURI, pkg: pkg, rels: map[string]*Relationship{}}
}

// Len returns the number of relationships.
func (rs *Relationships) Len() int { return len(rs.order) }

// Get returns the relationship with the given rId.
func (rs *Relationships) Get(rID string) (*Relationship, bool) {
	r, ok := rs.rels[rID]
	return r, ok
}

// All returns the relationships in insertion order.
func (rs *Relationships) All() []*Relationship {
	out := make([]*Relationship, 0, len(rs.order))
	for _, rID := range rs.order {
		out = append(out, rs.rels[rID])
	}
	return out
}

// add stores a relationship, preserving insertion order.
func (rs *Relationships) add(r *Relationship) *Relationship {
	if _, exists := rs.rels[r.RID]; !exists {
		rs.order = append(rs.order, r.RID)
	}
	r.baseURI = rs.baseURI
	rs.rels[r.RID] = r
	return r
}

// GetOrAddRel returns the rId of a relationship to target with the given
// reltype, creating it when absent.
func (rs *Relationships) GetOrAddRel(reltype string, target *Part) string {
	for _, rID := range rs.order {
		r := rs.rels[rID]
		if !r.IsExternal && r.Reltype == reltype && r.Target == target {
			return r.RID
		}
	}
	rID := rs.NextRID()
	rs.add(&Relationship{RID: rID, Reltype: reltype, Target: target})
	return rID
}

// GetOrAddExtRel returns the rId of an external relationship to url with the
// given reltype, creating it when absent.
func (rs *Relationships) GetOrAddExtRel(reltype, url string) string {
	for _, rID := range rs.order {
		r := rs.rels[rID]
		if r.IsExternal && r.Reltype == reltype && r.TargetRef == url {
			return r.RID
		}
	}
	rID := rs.NextRID()
	rs.add(&Relationship{RID: rID, Reltype: reltype, TargetRef: url, IsExternal: true})
	return rID
}

// Pop removes the relationship with the given rId.
func (rs *Relationships) Pop(rID string) {
	if _, ok := rs.rels[rID]; !ok {
		return
	}
	delete(rs.rels, rID)
	for i, id := range rs.order {
		if id == rID {
			rs.order = append(rs.order[:i], rs.order[i+1:]...)
			break
		}
	}
}

// PartWithReltype returns the single part related by reltype.
//
// Ported from _Relationships.part_with_reltype, which raises when there is not
// exactly one match — an ambiguous or missing relationship is a malformed
// package rather than a caller error, but python-pptx surfaces it as an
// exception the caller can see, so it is returned.
func (rs *Relationships) PartWithReltype(reltype string) (*Part, error) {
	var found []*Relationship
	for _, rID := range rs.order {
		if r := rs.rels[rID]; r.Reltype == reltype {
			found = append(found, r)
		}
	}
	switch len(found) {
	case 0:
		return nil, &exc.KeyError{Msg: fmt.Sprintf("no relationship of type %q", reltype)}
	case 1:
		return found[0].Target, nil
	default:
		return nil, &exc.ValueError{Msg: fmt.Sprintf(
			"multiple relationships of type %q", reltype)}
	}
}

// NextRID returns the lowest unused rId of the form "rIdN".
//
// Ported from _Relationships._next_rId, which looks for the first positive
// integer not already used, so a package that has had relationships removed
// reuses the gap rather than always appending.
func (rs *Relationships) NextRID() string {
	used := make(map[int]bool, len(rs.order))
	for _, rID := range rs.order {
		if n, ok := parseRID(rID); ok {
			used[n] = true
		}
	}
	for n := 1; n <= len(used)+1; n++ {
		if !used[n] {
			return "rId" + strconv.Itoa(n)
		}
	}
	return "rId" + strconv.Itoa(len(used)+1)
}

func parseRID(rID string) (int, bool) {
	if !strings.HasPrefix(rID, "rId") {
		return 0, false
	}
	n, err := strconv.Atoi(rID[3:])
	if err != nil {
		return 0, false
	}
	return n, true
}

// XML returns the .rels part bytes for this collection.
//
// Relationships are emitted in numerical rId order, not insertion order.
// python-pptx sorts them "to simplify testing and manual inspection", and since
// the harness compares bytes, matching that sort is required rather than
// cosmetic. Non-numeric rIds sort as 0, as in the reference.
func (rs *Relationships) XML() []byte { return rs.element().XMLFileBytes() }

func (rs *Relationships) element() *CT_Relationships {
	elm := NewCTRelationships()

	ordered := make([]string, len(rs.order))
	copy(ordered, rs.order)
	sort.SliceStable(ordered, func(i, j int) bool {
		ni, oki := parseRID(ordered[i])
		nj, okj := parseRID(ordered[j])
		if !oki {
			ni = 0
		}
		if !okj {
			nj = 0
		}
		if ni != nj {
			return ni < nj
		}
		return ordered[i] < ordered[j]
	})

	for _, rID := range ordered {
		r := rs.rels[rID]
		target := r.TargetRef
		if !r.IsExternal && r.Target != nil {
			target = r.Target.Partname.RelativeRef(rs.baseURI)
		}
		elm.AddRel(r.RID, r.Reltype, target, r.IsExternal)
	}
	return elm
}

// ---------------------------------------------------------------------------
// OpcPackage
// ---------------------------------------------------------------------------

// OpcPackage is an OPC package: a graph of parts reachable from package-level
// relationships.
type OpcPackage struct {
	Rels  *Relationships
	parts map[PackURI]*Part
	order []PackURI
}

// NewOpcPackage returns an empty package.
func NewOpcPackage() *OpcPackage {
	p := &OpcPackage{parts: map[PackURI]*Part{}}
	p.Rels = NewRelationships("/", p)
	return p
}

// AddPart registers a part with the package.
func (p *OpcPackage) AddPart(part *Part) {
	if _, exists := p.parts[part.Partname]; !exists {
		p.order = append(p.order, part.Partname)
	}
	p.parts[part.Partname] = part
	part.Package = p
}

// Part returns the part with the given partname.
func (p *OpcPackage) Part(partname PackURI) (*Part, bool) {
	part, ok := p.parts[partname]
	return part, ok
}

// IterParts returns every part in the package, sorted by partname.
//
// python-pptx walks the relationship graph and yields parts in traversal order;
// go-pptx sorts instead, because traversal order depends on map iteration in
// several places and sorting gives a stable package layout on every save.
func (p *OpcPackage) IterParts() []*Part {
	names := make([]string, 0, len(p.parts))
	for pn := range p.parts {
		names = append(names, string(pn))
	}
	sort.Strings(names)

	out := make([]*Part, 0, len(names))
	for _, n := range names {
		out = append(out, p.parts[PackURI(n)])
	}
	return out
}

// MainDocumentPart returns the part related from the package by the officeDocument
// relationship.
func (p *OpcPackage) MainDocumentPart() (*Part, error) {
	return p.Rels.PartWithReltype(RT_OFFICE_DOCUMENT)
}

// NextPartname returns the first available partname matching tmpl, which must
// contain a single %d verb, e.g. "/ppt/slides/slide%d.xml".
func (p *OpcPackage) NextPartname(tmpl string) PackURI {
	used := map[string]bool{}
	for pn := range p.parts {
		used[string(pn)] = true
	}
	for n := 1; ; n++ {
		candidate := fmt.Sprintf(tmpl, n)
		if !used[candidate] {
			return PackURI(candidate)
		}
	}
}

// SaveTo writes the package to path.
func (p *OpcPackage) SaveTo(path string) error {
	return WritePackageFile(path, p.Rels, p.IterParts())
}

// serializeChecked serializes the XML of the named package member, refusing
// text that would make the file unreadable. Setters such as SetText return no
// error, so this is where bad text is caught.
func serializeChecked(uri PackURI, e *oxml.Element) ([]byte, error) {
	if err := e.CheckText(); err != nil {
		return nil, &exc.ValueError{Msg: fmt.Sprintf("cannot save %s: %v", uri, err)}
	}
	return oxml.SerializePartXML(e), nil
}
