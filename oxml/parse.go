package oxml

import (
	"bytes"
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"strings"
)

// ParseXML parses an XML document into an Element tree.
//
// It reproduces the parser python-pptx configures:
//
//	etree.XMLParser(remove_blank_text=True, resolve_entities=False)
//
// Both settings change the resulting tree, so both are load-bearing for
// round-trip fidelity — see BlankText handling below and spec §4.5.
func ParseXML(data []byte) (*Element, error) {
	return ParseXMLBudget(data, nil)
}

// ErrTooManyNodes marks a document refused because it holds more nodes than
// its NodeBudget allows.
var ErrTooManyNodes = errors.New("oxml: document holds too many nodes")

// ErrTooComplex marks a document a budgeted parse refuses for its shape: a
// namespace prefix or URI longer than maxPrefix or maxURI, or nesting deeper
// than maxDepth.
var ErrTooComplex = errors.New("oxml: document is nested too deeply or has a namespace name too long")

const (
	// maxPrefix bounds what each built name adds to the bytes the document
	// spells: a default namespace can also be bound to a long prefix, which
	// then lands in the name of every short element. Real prefixes are under
	// 20 bytes.
	maxPrefix = 64
	// maxURI bounds a namespace's own name, which is hashed whole at every
	// lookup. Real ones are under 100 bytes.
	maxURI = 256
	// maxDepth bounds the scopes a name's namespace is looked up through.
	// Without it the lookups are quadratic in a deeply nested part.
	maxDepth = 256
)

// NodeBudget is how many more nodes (elements, attributes, comments and
// processing instructions) parses sharing it may build. A parsed node costs
// far more than its bytes: a 6-byte <a:x/> takes 150-200 bytes of heap.
type NodeBudget struct {
	Left int64
}

func (b *NodeBudget) take(n int) error {
	if b == nil {
		return nil
	}
	if int64(n) > b.Left {
		b.Left = 0
		return ErrTooManyNodes
	}
	b.Left -= int64(n)
	return nil
}

// ParseXMLBudget is ParseXML charging every node it builds to budget, and
// refusing with ErrTooManyNodes once the budget is spent, or ErrTooComplex
// for a document shaped to cost far more than its nodes. A nil budget is
// unbounded.
func ParseXMLBudget(data []byte, budget *NodeBudget) (*Element, error) {
	dec := xml.NewDecoder(bytes.NewReader(data))
	// resolve_entities=False: do not expand entity references. Go's decoder
	// does not expand custom entities anyway, and Strict keeps it from
	// silently accepting malformed markup.
	dec.Strict = true
	dec.Entity = xml.HTMLEntity

	p := &parser{dec: dec, budget: budget}
	root, err := p.parse()
	if err != nil {
		return nil, err
	}
	if root == nil {
		return nil, fmt.Errorf("oxml: document has no root element")
	}
	removeBlankText(root, false)
	return root, nil
}

type parser struct {
	dec    *xml.Decoder
	budget *NodeBudget
	// scopes tracks in-scope namespace bindings, innermost last, so a URI can
	// be resolved back to the prefix the document used.
	scopes []map[string]string

	// names shares one string between equal built names.
	names map[[2]string]string

	// text gathers a run of character data until the next node, then lands
	// in one assignment. The decoder reports each CDATA section as its own
	// token, so appending every token to the string would copy the run once
	// per section: quadratic in a crafted part.
	text strings.Builder
}

// flushText lands the pending run on cur: its text when no child has been
// seen yet, otherwise the tail of the most recent child (lxml's model). A run
// is ended by every node, so its target is the one it started on.
func (p *parser) flushText(cur *Element) {
	if p.text.Len() == 0 {
		return
	}
	s := p.text.String()
	p.text.Reset()
	if n := len(cur.Children); n > 0 {
		cur.Children[n-1].Tail += s
	} else {
		cur.Text += s
	}
}

func (p *parser) parse() (*Element, error) {
	var root, cur *Element
	for {
		tok, err := p.dec.Token()
		if err == io.EOF {
			break
		}
		if err != nil {
			return nil, fmt.Errorf("oxml: parsing XML: %w", err)
		}

		switch t := tok.(type) {
		case xml.StartElement:
			if cur != nil {
				p.flushText(cur)
			}
			if err := p.budget.take(1 + len(t.Attr)); err != nil {
				return nil, err
			}
			if p.budget != nil && tooComplex(t, len(p.scopes)) {
				return nil, ErrTooComplex
			}
			el := p.startElement(t)
			if cur == nil {
				if root != nil {
					return nil, fmt.Errorf("oxml: document has more than one root element")
				}
				root = el
			} else {
				cur.Append(el)
			}
			cur = el

		case xml.EndElement:
			if cur == nil {
				return nil, fmt.Errorf("oxml: unbalanced end element </%s>", t.Name.Local)
			}
			p.flushText(cur)
			p.popScope()
			cur = cur.Parent

		case xml.CharData:
			if cur == nil {
				// Character data outside the root element: only whitespace is
				// legal, and it is not represented in the tree.
				continue
			}
			p.text.Write(t)

		case xml.Comment:
			if cur == nil {
				continue // comment outside the root is dropped, as in lxml
			}
			if err := p.budget.take(1); err != nil {
				return nil, err
			}
			p.flushText(cur)
			cur.Append(&Element{Kind: NodeComment, Text: string(t)})

		case xml.ProcInst:
			if t.Target == "xml" {
				continue // the XML declaration is not a tree node
			}
			if cur == nil {
				continue
			}
			if err := p.budget.take(1); err != nil {
				return nil, err
			}
			p.flushText(cur)
			cur.Append(&Element{Kind: NodePI, Target: t.Target, Text: string(t.Inst)})

		case xml.Directive:
			// DOCTYPE and friends: not present in OOXML parts, not represented.
			continue
		}
	}
	return root, nil
}

// tooComplex reports whether an element opened at depth breaks maxDepth or
// declares a prefix longer than maxPrefix or a URI longer than maxURI.
func tooComplex(t xml.StartElement, depth int) bool {
	if depth >= maxDepth {
		return true
	}
	for _, a := range t.Attr {
		prefixed := a.Name.Space == "xmlns"
		if prefixed && len(a.Name.Local) > maxPrefix {
			return true
		}
		if (prefixed || a.Name.Space == "" && a.Name.Local == "xmlns") && len(a.Value) > maxURI {
			return true
		}
	}
	return false
}

// join builds "prefix:local" once per distinct name.
func (p *parser) join(prefix, local string) string {
	key := [2]string{prefix, local}
	name, ok := p.names[key]
	if !ok {
		if p.names == nil {
			p.names = map[[2]string]string{}
		}
		name = prefix + ":" + local
		p.names[key] = name
	}
	return name
}

// startElement converts a decoder StartElement into an Element, canonicalizing
// namespace prefixes and recording the declarations made on this element.
func (p *parser) startElement(t xml.StartElement) *Element {
	// Collect declarations made here. Go's decoder reports them as ordinary
	// attributes with Space=="xmlns" (prefixed) or Name.Local=="xmlns"
	// (default), while ALSO resolving Name.Space on every name to the URI.
	var scope map[string]string // nil when nothing is declared here
	declare := func(uri, prefix string) {
		if scope == nil {
			scope = map[string]string{}
		}
		scope[uri] = prefix
	}
	el := &Element{Kind: NodeElement}
	for _, a := range t.Attr {
		switch {
		case a.Name.Space == "xmlns":
			el.NSDecls = append(el.NSDecls, NSDecl{Prefix: a.Name.Local, URI: a.Value})
			declare(a.Value, a.Name.Local)
		case a.Name.Space == "" && a.Name.Local == "xmlns":
			el.NSDecls = append(el.NSDecls, NSDecl{Prefix: "", URI: a.Value})
			declare(a.Value, "")
		}
	}
	p.scopes = append(p.scopes, scope)

	el.Tag = p.qname(t.Name)
	if lit := p.docName(t.Name); lit != el.Tag {
		el.serTag = lit
	}
	for _, a := range t.Attr {
		if a.Name.Space == "xmlns" || (a.Name.Space == "" && a.Name.Local == "xmlns") {
			continue // declarations are held in NSDecls, not Attrs
		}
		attr := Attr{Name: p.qname(a.Name), Value: a.Value}
		if lit := p.docName(a.Name); lit != attr.Name {
			attr.serName = lit
		}
		el.Attrs = append(el.Attrs, attr)
	}
	return el
}

// docName renders a decoded name the way the source document spelled it, using
// the prefix actually bound to its namespace in the enclosing scopes.
//
// This is what gets serialized. It differs from qname whenever the document
// bound a known namespace to a non-canonical prefix, or as the default
// namespace — the case every .rels part hits.
func (p *parser) docName(n xml.Name) string {
	if n.Space == "" {
		return n.Local
	}
	for i := len(p.scopes) - 1; i >= 0; i-- {
		if pfx, ok := p.scopes[i][n.Space]; ok {
			if pfx == "" {
				return n.Local
			}
			return p.join(pfx, n.Local)
		}
	}
	if n.Space == xmlNamespaceURI {
		return p.join("xml", n.Local)
	}
	// No declaration in scope for this URI: fall back to the canonical form.
	return p.qname(n)
}

func (p *parser) popScope() {
	if n := len(p.scopes); n > 0 {
		p.scopes = p.scopes[:n-1]
	}
}

// qname renders a decoded name as "prefix:local".
//
// Canonicalization rule: when the URI is one go-pptx knows, the canonical
// prefix from nsmap is used regardless of what the document wrote, so
// element-class code can match on "a:blip" unconditionally. An unknown
// namespace keeps whatever prefix the document bound to it, and an unnamespaced
// name keeps its bare local part.
func (p *parser) qname(n xml.Name) string {
	if n.Space == "" {
		return n.Local
	}
	if pfx, ok := pfxmap[n.Space]; ok {
		return p.join(pfx, n.Local)
	}
	if n.Space == xmlNamespaceURI {
		return p.join("xml", n.Local)
	}
	// Unknown namespace: reuse the document's own prefix if one is in scope.
	for i := len(p.scopes) - 1; i >= 0; i-- {
		if pfx, ok := p.scopes[i][n.Space]; ok {
			if pfx == "" {
				return n.Local
			}
			return p.join(pfx, n.Local)
		}
	}
	return n.Local
}

// removeBlankText reproduces lxml's remove_blank_text=True.
//
// Measured semantics (spec §4.5), which are narrower than "strip whitespace":
//
//   - whitespace-only text is removed only when the element HAS element
//     children — inter-element whitespace is formatting, not content
//   - an element with no element children keeps its text verbatim, so
//     `<a:t>   </a:t>` survives; run text is whitespace-significant and
//     stripping it would silently corrupt every space-only run
//   - text containing any non-whitespace is kept entirely, surrounding
//     whitespace included
//   - xml:space="preserve" disables stripping for the subtree
func removeBlankText(e *Element, preserve bool) {
	if e.Kind != NodeElement {
		return
	}
	if v, ok := e.Get("xml:space"); ok {
		switch v {
		case "preserve":
			preserve = true
		case "default":
			preserve = false
		}
	}

	hasElementChild := false
	for _, c := range e.Children {
		if c.Kind == NodeElement {
			hasElementChild = true
			break
		}
	}

	if !preserve && hasElementChild {
		if strings.TrimSpace(e.Text) == "" {
			e.Text = ""
		}
		for _, c := range e.Children {
			if strings.TrimSpace(c.Tail) == "" {
				c.Tail = ""
			}
		}
	}

	for _, c := range e.Children {
		removeBlankText(c, preserve)
	}
}
