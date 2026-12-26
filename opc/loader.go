package opc

import (
	"fmt"
	"strings"

	"github.com/bigweeble/go-pptx/exc"
)

// Ported from pptx.opc.package._PackageLoader.

// OpenPackage reads a .pptx file (or an expanded package directory) and returns
// the loaded package.
func OpenPackage(path string) (*OpcPackage, error) {
	reader, err := OpenPackageReader(path)
	if err != nil {
		return nil, err
	}
	return LoadPackage(reader)
}

// OpenPackageBytes reads a zip-format package from memory.
func OpenPackageBytes(data []byte) (*OpcPackage, error) {
	reader, err := NewPackageReaderFromBytes(data)
	if err != nil {
		return nil, err
	}
	return LoadPackage(reader)
}

// LoadPackage builds the part graph from a PackageReader.
func LoadPackage(reader *PackageReader) (*OpcPackage, error) {
	l := &loader{
		reader:      reader,
		pkg:         NewOpcPackage(),
		contentType: map[PackURI]string{},
		parts:       map[PackURI]*Part{},
		relsXML:     map[PackURI]*CT_Relationships{},
		reachable:   map[PackURI]bool{},
		xml:         NewXMLBudget(),
	}
	if err := l.loadContentTypes(); err != nil {
		return nil, err
	}
	if err := l.loadReachableRels(); err != nil {
		return nil, err
	}
	if err := l.loadParts(); err != nil {
		return nil, err
	}
	if err := l.wireRelationships(); err != nil {
		return nil, err
	}
	return l.pkg, nil
}

type loader struct {
	reader *PackageReader
	pkg    *OpcPackage

	contentType map[PackURI]string
	defaults    map[string]string
	overrides   map[PackURI]string

	parts   map[PackURI]*Part
	relsXML map[PackURI]*CT_Relationships

	// reachable holds the partnames some chain of relationships leads to.
	reachable map[PackURI]bool

	// xml charges every part parsed as XML, whatever its name.
	xml *XMLBudget
}

// loadContentTypes parses [Content_Types].xml into the default and override
// lookups.
func (l *loader) loadContentTypes() error {
	blob, err := l.reader.Blob(ContentTypesURI)
	if err != nil {
		return fmt.Errorf("opc: package has no [Content_Types].xml: %w", err)
	}
	root, err := l.xml.Parse(string(ContentTypesURI), blob)
	if err != nil {
		return fmt.Errorf("opc: parsing [Content_Types].xml: %w", err)
	}
	types := &CT_Types{root}

	l.defaults = map[string]string{}
	l.overrides = map[PackURI]string{}

	for _, d := range types.DefaultLst() {
		// Extensions are matched case-insensitively, as in python-pptx's
		// CaseInsensitiveDict.
		l.defaults[lowerASCII(d.Extension())] = d.ContentType()
	}
	for _, o := range types.OverrideLst() {
		l.overrides[PackURI(o.PartName())] = o.ContentType()
	}
	return nil
}

// contentTypeFor resolves a partname's content type: an Override if present,
// otherwise the Default for its extension.
func (l *loader) contentTypeFor(partname PackURI) (string, bool) {
	if ct, ok := l.overrides[partname]; ok {
		return ct, true
	}
	if ct, ok := l.defaults[lowerASCII(partname.Ext())]; ok {
		return ct, true
	}
	return "", false
}

// loadReachableRels walks the relationship graph from the package root, parsing
// the .rels item of each part it reaches and recording the part as reachable.
//
// A target missing from the package is left for populate to report, as is one
// naming the content-types stream or a .rels item, neither of which is a part.
func (l *loader) loadReachableRels() error {
	seen := map[PackURI]bool{PackageURI: true}
	queue := []PackURI{PackageURI}

	for len(queue) > 0 {
		source := queue[0]
		queue = queue[1:]

		uri := source.RelsURI()
		if !l.reader.Contains(uri) {
			continue
		}
		blob, err := l.reader.Blob(uri)
		if err != nil {
			return err
		}
		root, err := l.xml.Parse(string(uri), blob)
		if err != nil {
			return fmt.Errorf("opc: parsing %s: %w", uri, err)
		}
		rels := &CT_Relationships{root}
		l.relsXML[uri] = rels

		for _, r := range rels.RelationshipLst() {
			if r.IsExternal() {
				continue
			}
			target, err := PackURIFromRelRef(source.BaseURI(), r.TargetRef())
			if err != nil {
				return fmt.Errorf("opc: resolving relationship %s target %q: %w",
					r.RID(), r.TargetRef(), err)
			}
			if seen[target] || !l.reader.Contains(target) ||
				target == ContentTypesURI || isRelsItem(target) {
				continue
			}
			seen[target] = true
			l.reachable[target] = true
			queue = append(queue, target)
		}
	}
	return nil
}

// loadParts creates a Part for every member reachable by relationships.
//
// Ported from _PackageLoader, which loads only what it reaches. Anything else
// in the zip is not part of the package: it may have no content type, and its
// name may be one that would be unsafe to write back, such as "../../x".
func (l *loader) loadParts() error {
	for _, uri := range l.reader.Partnames() {
		if !l.reachable[uri] {
			continue
		}
		blob, err := l.reader.Blob(uri)
		if err != nil {
			return err
		}
		contentType, ok := l.contentTypeFor(uri)
		if !ok {
			// A package member with no declared content type is malformed;
			// python-pptx raises KeyError from its content-type map.
			return &exc.KeyError{Msg: fmt.Sprintf(
				"no content type declared for package member %s", uri)}
		}

		var part *Part
		if IsXmlPartContentType(contentType) {
			root, err := l.xml.Parse(string(uri), blob)
			if err != nil {
				return fmt.Errorf("opc: parsing %s: %w", uri, err)
			}
			part = NewXmlPart(uri, contentType, root, l.pkg)
		} else {
			part = NewPart(uri, contentType, blob, l.pkg)
		}
		l.parts[uri] = part
		l.pkg.AddPart(part)
	}
	return nil
}

// isRelsItem reports whether a package member is a relationships item.
//
// Tested by filename suffix rather than by PackURI.Ext, because the package
// rels item is "/_rels/.rels" — a basename made only of a leading dot and a
// name, which posixpath (and therefore PackURI.Ext) correctly reports as having
// NO extension. An Ext=="rels" test silently misses it and then fails later
// with "no content type declared".
func isRelsItem(uri PackURI) bool {
	return strings.HasSuffix(uri.Filename(), ".rels")
}

// wireRelationships converts the parsed .rels items into Relationship objects
// pointing at real parts.
func (l *loader) wireRelationships() error {
	// Package-level relationships come from /_rels/.rels.
	if rx, ok := l.relsXML[PackageURI.RelsURI()]; ok {
		if err := l.populate(l.pkg.Rels, "/", rx); err != nil {
			return err
		}
	}

	for uri, part := range l.parts {
		rx, ok := l.relsXML[uri.RelsURI()]
		if !ok {
			continue
		}
		if err := l.populate(part.Rels, uri.BaseURI(), rx); err != nil {
			return err
		}
	}
	return nil
}

func (l *loader) populate(rels *Relationships, baseURI string, rx *CT_Relationships) error {
	for _, r := range rx.RelationshipLst() {
		rID, reltype, targetRef := r.RID(), r.Reltype(), r.TargetRef()

		if r.IsExternal() {
			rels.add(&Relationship{
				RID: rID, Reltype: reltype, TargetRef: targetRef, IsExternal: true,
			})
			continue
		}

		partname, err := PackURIFromRelRef(baseURI, targetRef)
		if err != nil {
			return fmt.Errorf("opc: resolving relationship %s target %q: %w", rID, targetRef, err)
		}
		target, ok := l.parts[partname]
		if !ok {
			// A relationship pointing at a missing part is a malformed package.
			// python-pptx would fail later with a KeyError; failing here names
			// the actual problem.
			return &exc.KeyError{Msg: fmt.Sprintf(
				"relationship %s targets %s, which is not present in the package", rID, partname)}
		}
		rels.add(&Relationship{
			RID: rID, Reltype: reltype, Target: target, TargetRef: targetRef,
		})
	}
	return nil
}
