package oxml

import (
	"strings"

	"github.com/bigweeble/go-pptx/exc"
)

// Attr is one XML attribute. Name carries its prefix when it has one, e.g.
// "val" or "r:embed", matching how Element.Tag stores element names.
type Attr struct {
	Name  string
	Value string

	// serName is the name as the source document spelled it, when that differs
	// from the canonical Name. See Element.serTag for why.
	serName string
}

// SerName returns the attribute name as it will be serialized.
func (a Attr) SerName() string {
	if a.serName != "" {
		return a.serName
	}
	return a.Name
}

// NSDecl is a namespace declaration made on a specific element.
//
// lxml emits declarations exactly where they were made — never hoisted to the
// root, never deduplicated against an identical declaration on an ancestor —
// and the differential harness compares that output byte for byte, so
// declarations are stored per element rather than resolved away at parse time.
type NSDecl struct {
	Prefix string // "" for a default (unprefixed) namespace declaration
	URI    string
}

// Element is a node in the XML tree.
//
// This is the single concrete DOM type. python-pptx has ~229 lxml element
// subclasses registered by tag name; go-pptx instead wraps this one type in
// zero-cost structs created on access (spec §4.2), so there is no class
// registry and no parse-time polymorphism.
//
// Text and Tail follow lxml's model: Text is character data before the first
// child, Tail is character data after this element within its parent.
type Element struct {
	Tag      string // "a:blip" — canonical prefix from nsmap
	Attrs    []Attr // ordered as written; see SetAttr for update semantics
	Children []*Element
	Text     string
	Tail     string
	Parent   *Element

	// NSDecls are the xmlns declarations made on this element.
	NSDecls []NSDecl

	// Kind distinguishes ordinary elements from comments and processing
	// instructions, both of which lxml preserves on round trip.
	Kind NodeKind

	// Target holds the PI target when Kind is NodePI, and Text holds its body.
	Target string

	// serTag is the tag as the source document spelled it, when that differs
	// from the canonical Tag.
	//
	// Tag is canonicalized against nsmap so element-class code can match on
	// "pr:Relationship" regardless of how the file wrote it. But a document may
	// bind that same namespace as the DEFAULT namespace and write
	// "<Relationship>" unprefixed — every .rels part in a .pptx does exactly
	// that. lxml round-trips the document's own spelling, so serializing the
	// canonical form would differ from python-pptx on every relationships part.
	// Matching uses Tag; serialization uses this.
	serTag string
}

// SerTag returns the tag as it will be serialized: the source document's
// spelling when it had one, otherwise the canonical Tag.
func (e *Element) SerTag() string {
	if e.serTag != "" {
		return e.serTag
	}
	return e.Tag
}

// NodeKind distinguishes the node types lxml preserves.
type NodeKind uint8

const (
	// NodeElement is an ordinary XML element.
	NodeElement NodeKind = iota
	// NodeComment is an XML comment; its body is in Text.
	NodeComment
	// NodePI is a processing instruction; Target holds the target, Text the body.
	NodePI
)

// NewElement returns a loose element with the given prefixed tag name, carrying
// namespace declarations for the given prefixes.
//
// Ported from pptx.oxml.xmlchemy.OxmlElement. When no prefixes are given, the
// element declares only its own tag's namespace, which is what python-pptx does
// by defaulting nsmap to the tag's own single-entry map.
func NewElement(nsptag string, nsPrefixes ...string) *Element {
	t := NewNamespacePrefixedTag(nsptag)
	if len(nsPrefixes) == 0 {
		nsPrefixes = []string{t.NSPfx()}
	}
	decls := make([]NSDecl, 0, len(nsPrefixes))
	for _, pfx := range nsPrefixes {
		decls = append(decls, NSDecl{Prefix: pfx, URI: NSURI(pfx)})
	}
	return &Element{Tag: t.String(), NSDecls: decls}
}

// NewDefaultNSElement returns an element whose name serializes WITHOUT a
// prefix, because its namespace is bound as the default namespace.
//
// The OPC parts — `.rels` files and `[Content_Types].xml` — are written this
// way, e.g. `<Relationships xmlns="…/relationships">` containing
// `<Relationship>` children. Tag stays canonical ("pr:Relationship") so
// matching works as everywhere else; only serialization differs.
//
// Pass declare=true for the element that carries the xmlns declaration (the
// root of such a part) and false for descendants, which inherit it.
func NewDefaultNSElement(nsptag string, declare bool) *Element {
	t := NewNamespacePrefixedTag(nsptag)
	e := &Element{Tag: t.String(), serTag: t.LocalPart()}
	if declare {
		e.NSDecls = []NSDecl{{Prefix: "", URI: t.NSURI()}}
	}
	return e
}

// ---------------------------------------------------------------------------
// Attribute access
// ---------------------------------------------------------------------------

// Get returns the value of the named attribute and whether it is present.
func (e *Element) Get(name string) (string, bool) {
	for _, a := range e.Attrs {
		if a.Name == name {
			return a.Value, true
		}
	}
	return "", false
}

// GetDefault returns the named attribute's value, or def when it is absent.
func (e *Element) GetDefault(name, def string) string {
	if v, ok := e.Get(name); ok {
		return v
	}
	return def
}

// MustGet returns the named attribute's value, panicking with
// *exc.InvalidXmlError when it is absent.
//
// This is the RequiredAttribute read path: python-pptx raises InvalidXmlError
// for a missing required attribute, and spec §9 maps XML invariant violations
// to panics.
func (e *Element) MustGet(name string) string {
	if v, ok := e.Get(name); ok {
		return v
	}
	panic(&exc.InvalidXmlError{Msg: "required '" + name + "' attribute not present on element " + e.Tag})
}

// SetAttr sets the named attribute.
//
// An attribute that already exists keeps its ORIGINAL position rather than
// moving to the end — measured behavior of lxml, and load-bearing because
// attribute order is part of the byte-for-byte comparison.
func (e *Element) SetAttr(name, value string) {
	for i := range e.Attrs {
		if e.Attrs[i].Name == name {
			e.Attrs[i].Value = value
			return
		}
	}
	e.Attrs = append(e.Attrs, Attr{Name: name, Value: value})
}

// DelAttr removes the named attribute if present.
func (e *Element) DelAttr(name string) {
	for i := range e.Attrs {
		if e.Attrs[i].Name == name {
			e.Attrs = append(e.Attrs[:i], e.Attrs[i+1:]...)
			return
		}
	}
}

// ---------------------------------------------------------------------------
// Tree navigation — the xmlchemy primitives (spec §4.3)
// ---------------------------------------------------------------------------

// Find returns the first child with the given prefixed tag name, or nil.
//
// Equivalent to lxml's find(qn(tag)) as python-pptx always calls it.
func (e *Element) Find(tag string) *Element {
	for _, c := range e.Children {
		if c.Kind == NodeElement && c.Tag == tag {
			return c
		}
	}
	return nil
}

// FindAll returns every child with the given prefixed tag name, in document
// order. It returns nil rather than an empty slice when there are no matches,
// so `len(...) == 0` and `== nil` agree.
func (e *Element) FindAll(tag string) []*Element {
	var out []*Element
	for _, c := range e.Children {
		if c.Kind == NodeElement && c.Tag == tag {
			out = append(out, c)
		}
	}
	return out
}

// FirstChildFoundIn returns the first child matching any of the given tag names,
// searching tag by tag in the order given — NOT in document order.
//
// Ported from BaseOxmlElement.first_child_found_in. The search order matters:
// it is how ZeroOrOneChoice picks the present member of an element group, and
// how insertion position is computed from a successor list.
func (e *Element) FirstChildFoundIn(tags ...string) *Element {
	for _, tag := range tags {
		if c := e.Find(tag); c != nil {
			return c
		}
	}
	return nil
}

// Append adds child as the last child of e.
func (e *Element) Append(child *Element) *Element {
	child.detach()
	child.Parent = e
	e.Children = append(e.Children, child)
	return child
}

// Insert inserts child at index i among e's children.
func (e *Element) Insert(i int, child *Element) *Element {
	child.detach()
	child.Parent = e
	if i < 0 {
		i = 0
	}
	if i > len(e.Children) {
		i = len(e.Children)
	}
	e.Children = append(e.Children, nil)
	copy(e.Children[i+1:], e.Children[i:])
	e.Children[i] = child
	return child
}

// Remove detaches child from e.
func (e *Element) Remove(child *Element) {
	for i, c := range e.Children {
		if c == child {
			e.Children = append(e.Children[:i], e.Children[i+1:]...)
			child.Parent = nil
			return
		}
	}
}

// detach removes e from its current parent, if any.
func (e *Element) detach() {
	if e.Parent != nil {
		e.Parent.Remove(e)
	}
}

// AddPrevious inserts sibling immediately before e.
func (e *Element) AddPrevious(sibling *Element) *Element {
	if e.Parent == nil {
		panic(&exc.InvalidXmlError{Msg: "cannot add a sibling to an element with no parent: " + e.Tag})
	}
	for i, c := range e.Parent.Children {
		if c == e {
			return e.Parent.Insert(i, sibling)
		}
	}
	panic(&exc.InvalidXmlError{Msg: "element not found among its parent's children: " + e.Tag})
}

// AddNext inserts sibling immediately after this element.
//
// The lxml counterpart python-pptx uses; needed where children are kept in an
// order the schema does not express as a tag sequence, such as the `c:dLbl`
// entries of a chart series, which sort by their index value.
func (e *Element) AddNext(sibling *Element) *Element {
	if e.Parent == nil {
		panic(&exc.InvalidXmlError{Msg: "cannot add a sibling to an element with no parent: " + e.Tag})
	}
	for i, c := range e.Parent.Children {
		if c == e {
			return e.Parent.Insert(i+1, sibling)
		}
	}
	panic(&exc.InvalidXmlError{Msg: "element not found among its parent's children: " + e.Tag})
}

// InsertElementBefore inserts elm before the first child matching any of
// successors, or appends it when none are present.
//
// Ported from BaseOxmlElement.insert_element_before. This is what keeps
// generated XML in schema sequence order: each element class declares a
// _tag_seq and passes the tail of it as the successor list.
func (e *Element) InsertElementBefore(elm *Element, successors ...string) *Element {
	if succ := e.FirstChildFoundIn(successors...); succ != nil {
		return succ.AddPrevious(elm)
	}
	return e.Append(elm)
}

// GetOrAdd returns the first child with the given tag, adding one in the
// correct sequence position when absent.
//
// This is the ZeroOrOne get_or_add_x() path.
func (e *Element) GetOrAdd(tag string, successors ...string) *Element {
	if c := e.Find(tag); c != nil {
		return c
	}
	return e.InsertElementBefore(NewElement(tag), successors...)
}

// AddChild creates a child with the given tag, inserts it in the correct
// sequence position, and returns it. Unlike GetOrAdd it always adds.
//
// This is the _add_x() path shared by ZeroOrOne, ZeroOrMore and OneOrMore.
func (e *Element) AddChild(tag string, successors ...string) *Element {
	return e.InsertElementBefore(NewElement(tag), successors...)
}

// RemoveAll removes every child having any of the given tag names.
//
// Ported from BaseOxmlElement.remove_all.
func (e *Element) RemoveAll(tags ...string) {
	if len(tags) == 0 {
		return
	}
	match := make(map[string]bool, len(tags))
	for _, t := range tags {
		match[t] = true
	}
	kept := e.Children[:0]
	for _, c := range e.Children {
		if c.Kind == NodeElement && match[c.Tag] {
			c.Parent = nil
			continue
		}
		kept = append(kept, c)
	}
	// Zero the tail so removed pointers are not retained by the backing array.
	for i := len(kept); i < len(e.Children); i++ {
		e.Children[i] = nil
	}
	e.Children = kept
}

// MustFind returns the single child with the given tag, panicking with
// *exc.InvalidXmlError when it is absent.
//
// This is the OneAndOnlyOne read path.
func (e *Element) MustFind(tag string) *Element {
	if c := e.Find(tag); c != nil {
		return c
	}
	panic(&exc.InvalidXmlError{Msg: "required `<" + tag + ">` child element not present"})
}

// ---------------------------------------------------------------------------
// Misc
// ---------------------------------------------------------------------------

// Root returns the outermost ancestor of e, or e itself when it has no parent.
func (e *Element) Root() *Element {
	for e.Parent != nil {
		e = e.Parent
	}
	return e
}

// Iter walks e and all its descendants in document order, calling fn for each.
// Walking stops early if fn returns false.
func (e *Element) Iter(fn func(*Element) bool) bool {
	if !fn(e) {
		return false
	}
	for _, c := range e.Children {
		if !c.Iter(fn) {
			return false
		}
	}
	return true
}

// ItersText reports whether the element holds any character data, directly or
// in a descendant. Used by the parser to decide blank-text handling.
func (e *Element) hasNonBlankText() bool {
	found := false
	e.Iter(func(n *Element) bool {
		if strings.TrimSpace(n.Text) != "" || strings.TrimSpace(n.Tail) != "" {
			found = true
			return false
		}
		return true
	})
	return found
}

// LocalName returns the tag's local part, without the namespace prefix.
func (e *Element) LocalName() string {
	if _, local, found := strings.Cut(e.Tag, ":"); found {
		return local
	}
	return e.Tag
}

// Prefix returns the tag's namespace prefix, or "" when it has none.
func (e *Element) Prefix() string {
	if pfx, _, found := strings.Cut(e.Tag, ":"); found {
		return pfx
	}
	return ""
}
