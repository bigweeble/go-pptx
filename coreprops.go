package pptx

import (
	"fmt"
	"strconv"
	"strings"
	"time"

	"github.com/bigweeble/go-pptx/opc"
	"github.com/bigweeble/go-pptx/oxml"
)

// Ported from pptx/oxml/coreprops.py and pptx/parts/coreprops.py.

// maxCorePropLength is the character limit the spec puts on core property
// strings. python-pptx truncates rather than erroring.
const maxCorePropLength = 255

// defaultLastModifiedBy is who a new presentation says last modified it, the
// value python-pptx gives a new core-properties part.
const defaultLastModifiedBy = "python-pptx"

// CoreProperties exposes the Dublin Core metadata in /docProps/core.xml.
type CoreProperties struct{ element *oxml.Element }

// CoreProperties returns the presentation's core properties, creating the part
// when the package has none.
func (p *Presentation) CoreProperties() *CoreProperties {
	pkg := p.part.pkg
	part, err := pkg.pkg.Rels.PartWithReltype(opc.RT_CORE_PROPERTIES)
	if err != nil {
		part = newCorePropertiesPart(pkg)
	}
	return &CoreProperties{element: part.Element}
}

// newCorePropertiesPart creates a default core-properties part and relates the
// package to it.
//
// Ported from CorePropertiesPart.default, which seeds the same five values
// PowerPoint writes for a new file.
func newCorePropertiesPart(pkg *Package) *opc.Part {
	root := oxml.NewElement("cp:coreProperties", "cp", "dc", "dcterms")
	part := opc.NewXmlPart(opc.MustPackURI("/docProps/core.xml"),
		opc.CT_OPC_CORE_PROPERTIES, root, pkg.pkg)
	pkg.pkg.AddPart(part)
	pkg.pkg.Rels.GetOrAddRel(opc.RT_CORE_PROPERTIES, part)

	cp := &CoreProperties{element: root}
	cp.SetTitle("PowerPoint Presentation")
	cp.SetLastModifiedBy(defaultLastModifiedBy)
	cp.SetRevision(1)
	now := time.Now().UTC()
	cp.SetModified(now)
	return part
}

// text returns the text of a child element, "" when absent.
func (c *CoreProperties) text(tag string) string {
	el := c.element.Find(tag)
	if el == nil {
		return ""
	}
	return el.Text
}

// setText sets a child element's text, truncating to the 255-character limit.
//
// The limit counts characters, not bytes: cutting at a byte offset can split a
// multi-byte character, and the invalid UTF-8 makes the saved file unreadable.
func (c *CoreProperties) setText(tag, v string) {
	if r := []rune(v); len(r) > maxCorePropLength {
		v = string(r[:maxCorePropLength])
	}
	c.element.GetOrAdd(tag).Text = v
}

// Author is the document author, stored as `dc:creator`.
func (c *CoreProperties) Author() string { return c.text("dc:creator") }

// SetAuthor sets the document author.
func (c *CoreProperties) SetAuthor(v string) { c.setText("dc:creator", v) }

// Title is the document title.
func (c *CoreProperties) Title() string { return c.text("dc:title") }

// SetTitle sets the document title.
func (c *CoreProperties) SetTitle(v string) { c.setText("dc:title", v) }

// Subject is the document subject.
func (c *CoreProperties) Subject() string { return c.text("dc:subject") }

// SetSubject sets the document subject.
func (c *CoreProperties) SetSubject(v string) { c.setText("dc:subject", v) }

// Keywords are the document keywords.
func (c *CoreProperties) Keywords() string { return c.text("cp:keywords") }

// SetKeywords sets the document keywords.
func (c *CoreProperties) SetKeywords(v string) { c.setText("cp:keywords", v) }

// Comments is the document description, stored as `dc:description`.
func (c *CoreProperties) Comments() string { return c.text("dc:description") }

// SetComments sets the document description.
func (c *CoreProperties) SetComments(v string) { c.setText("dc:description", v) }

// Category is the document category.
func (c *CoreProperties) Category() string { return c.text("cp:category") }

// SetCategory sets the document category.
func (c *CoreProperties) SetCategory(v string) { c.setText("cp:category", v) }

// ContentStatus is the document's content status.
func (c *CoreProperties) ContentStatus() string { return c.text("cp:contentStatus") }

// SetContentStatus sets the document's content status.
func (c *CoreProperties) SetContentStatus(v string) { c.setText("cp:contentStatus", v) }

// Identifier is the document identifier.
func (c *CoreProperties) Identifier() string { return c.text("dc:identifier") }

// SetIdentifier sets the document identifier.
func (c *CoreProperties) SetIdentifier(v string) { c.setText("dc:identifier", v) }

// Language is the document language.
func (c *CoreProperties) Language() string { return c.text("dc:language") }

// SetLanguage sets the document language.
func (c *CoreProperties) SetLanguage(v string) { c.setText("dc:language", v) }

// LastModifiedBy is who last saved the document.
func (c *CoreProperties) LastModifiedBy() string { return c.text("cp:lastModifiedBy") }

// SetLastModifiedBy sets who last saved the document.
func (c *CoreProperties) SetLastModifiedBy(v string) { c.setText("cp:lastModifiedBy", v) }

// Version is the document version string.
func (c *CoreProperties) Version() string { return c.text("cp:version") }

// SetVersion sets the document version string.
func (c *CoreProperties) SetVersion(v string) { c.setText("cp:version", v) }

// Revision is the revision number, 0 when absent or unparseable.
func (c *CoreProperties) Revision() int {
	el := c.element.Find("cp:revision")
	if el == nil {
		return 0
	}
	n, err := strconv.Atoi(strings.TrimSpace(el.Text))
	if err != nil || n < 0 {
		return 0
	}
	return n
}

// SetRevision sets the revision number.
func (c *CoreProperties) SetRevision(v int) {
	c.element.GetOrAdd("cp:revision").Text = strconv.Itoa(v)
}

// Created is when the document was created, nil when absent or unparseable.
func (c *CoreProperties) Created() *time.Time { return c.datetime("dcterms:created") }

// SetCreated sets the creation time.
func (c *CoreProperties) SetCreated(v time.Time) { c.setDatetime("dcterms:created", v) }

// Modified is when the document was last modified.
func (c *CoreProperties) Modified() *time.Time { return c.datetime("dcterms:modified") }

// SetModified sets the last-modified time.
func (c *CoreProperties) SetModified(v time.Time) { c.setDatetime("dcterms:modified", v) }

// LastPrinted is when the document was last printed.
func (c *CoreProperties) LastPrinted() *time.Time { return c.datetime("cp:lastPrinted") }

// SetLastPrinted sets the last-printed time.
func (c *CoreProperties) SetLastPrinted(v time.Time) { c.setDatetime("cp:lastPrinted", v) }

// datetime reads a W3CDTF timestamp from a child element.
//
// An unparseable value yields nil rather than an error, matching python-pptx,
// which swallows ValueError here — a malformed timestamp in someone else's file
// should not stop the document opening.
func (c *CoreProperties) datetime(tag string) *time.Time {
	el := c.element.Find(tag)
	if el == nil {
		return nil
	}
	t, err := parseW3CDTF(el.Text)
	if err != nil {
		return nil
	}
	return &t
}

// setDatetime writes a W3CDTF timestamp, with the xsi:type the schema requires
// on the dcterms elements.
func (c *CoreProperties) setDatetime(tag string, v time.Time) {
	el := c.element.GetOrAdd(tag)
	if strings.HasPrefix(tag, "dcterms:") {
		// Both dcterms elements must declare their type, or Word and PowerPoint
		// treat the value as a plain string and lose the date.
		el.SetAttr("xsi:type", "dcterms:W3CDTF")
		ensureXSIDeclared(c.element)
	}
	el.Text = v.UTC().Format("2006-01-02T15:04:05Z")
}

// ensureXSIDeclared adds the xsi namespace declaration to the root when a
// dcterms element needs it.
func ensureXSIDeclared(root *oxml.Element) {
	for _, d := range root.NSDecls {
		if d.Prefix == "xsi" {
			return
		}
	}
	root.NSDecls = append(root.NSDecls, oxml.NSDecl{
		Prefix: "xsi", URI: oxml.NSURI("xsi"),
	})
}

// parseW3CDTF parses the date forms the core-properties schema allows.
//
// Ported from CT_CoreProperties._parse_W3CDTF_to_datetime. Go's time package
// handles the numeric offset that Python's strptime cannot, so the manual
// offset arithmetic in the reference is unnecessary here.
func parseW3CDTF(s string) (time.Time, error) {
	s = strings.TrimSpace(s)
	layouts := []string{
		"2006-01-02T15:04:05Z07:00",
		"2006-01-02T15:04:05Z",
		"2006-01-02T15:04:05",
		"2006-01-02",
		"2006-01",
		"2006",
	}
	for _, layout := range layouts {
		if t, err := time.Parse(layout, s); err == nil {
			return t.UTC(), nil
		}
	}
	return time.Time{}, fmt.Errorf("could not parse W3CDTF datetime string %q", s)
}
