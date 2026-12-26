package oxml

import (
	"bytes"
	"fmt"
	"strings"
	"unicode/utf8"
)

// xmlDeclaration is what lxml emits for
// etree.tostring(elm, encoding="UTF-8", standalone=True), which is exactly the
// call python-pptx's serialize_part_xml makes.
//
// The single quotes are not a stylistic choice — they are what libxml2 writes,
// and the differential harness compares these bytes.
const xmlDeclaration = `<?xml version='1.0' encoding='UTF-8' standalone='yes'?>` + "\n"

// SerializePartXML returns the bytes for a complete XML part, including the
// declaration.
//
// Ported from pptx.opc.oxml.serialize_part_xml.
func SerializePartXML(e *Element) []byte {
	var buf bytes.Buffer
	buf.WriteString(xmlDeclaration)
	writeElement(&buf, e)
	return buf.Bytes()
}

// SerializeElement returns the bytes for an element subtree with no XML
// declaration, matching etree.tostring(elm) as python-pptx uses it for
// fragments and test comparisons.
func SerializeElement(e *Element) []byte {
	var buf bytes.Buffer
	writeElement(&buf, e)
	return buf.Bytes()
}

// XML returns the element serialized as a string, without a declaration.
func (e *Element) XML() string { return string(SerializeElement(e)) }

func writeElement(buf *bytes.Buffer, e *Element) {
	switch e.Kind {
	case NodeComment:
		buf.WriteString("<!--")
		buf.WriteString(e.Text)
		buf.WriteString("-->")
		buf.WriteString(escapeText(e.Tail))
		return
	case NodePI:
		buf.WriteString("<?")
		buf.WriteString(e.Target)
		if e.Text != "" {
			buf.WriteByte(' ')
			buf.WriteString(e.Text)
		}
		buf.WriteString("?>")
		buf.WriteString(escapeText(e.Tail))
		return
	}

	buf.WriteByte('<')
	buf.WriteString(e.SerTag())

	// Namespace declarations precede ordinary attributes, in the order they
	// were made. lxml never hoists them to the root and never removes one that
	// duplicates an ancestor's.
	for _, d := range e.NSDecls {
		if d.Prefix == "" {
			buf.WriteString(` xmlns="`)
		} else {
			buf.WriteString(` xmlns:`)
			buf.WriteString(d.Prefix)
			buf.WriteString(`="`)
		}
		buf.WriteString(escapeAttr(d.URI))
		buf.WriteByte('"')
	}

	for _, a := range e.Attrs {
		buf.WriteByte(' ')
		buf.WriteString(a.SerName())
		buf.WriteString(`="`)
		buf.WriteString(escapeAttr(a.Value))
		buf.WriteByte('"')
	}

	// An element with no text and no children self-closes, as lxml does.
	if e.Text == "" && len(e.Children) == 0 {
		buf.WriteString("/>")
		buf.WriteString(escapeText(e.Tail))
		return
	}

	buf.WriteByte('>')
	buf.WriteString(escapeText(e.Text))
	for _, c := range e.Children {
		writeElement(buf, c)
	}
	buf.WriteString("</")
	buf.WriteString(e.SerTag())
	buf.WriteByte('>')
	buf.WriteString(escapeText(e.Tail))
}

// escapeText escapes character data per libxml2's rules, measured against
// lxml 6.1.1 (spec §4.5).
//
// Escaped: & < > and CR. NOT escaped: " ' tab LF. Non-ASCII is emitted as raw
// UTF-8, because python-pptx serializes with encoding="UTF-8"; the numeric
// character references lxml produces by default appear only under its ASCII
// default encoding, which python-pptx never uses.
func escapeText(s string) string {
	if !strings.ContainsAny(s, "&<>\r") {
		return s
	}
	var b strings.Builder
	b.Grow(len(s) + 16)
	for _, r := range s {
		switch r {
		case '&':
			b.WriteString("&amp;")
		case '<':
			b.WriteString("&lt;")
		case '>':
			b.WriteString("&gt;")
		case '\r':
			b.WriteString("&#13;")
		default:
			b.WriteRune(r)
		}
	}
	return b.String()
}

// escapeAttr escapes an attribute value per libxml2's rules.
//
// Escaped: & < > " tab LF CR. NOT escaped: ' — libxml2 always quotes attribute
// values with double quotes, so an apostrophe needs no escaping.
func escapeAttr(s string) string {
	if !strings.ContainsAny(s, "&<>\"\t\n\r") {
		return s
	}
	var b strings.Builder
	b.Grow(len(s) + 16)
	for _, r := range s {
		switch r {
		case '&':
			b.WriteString("&amp;")
		case '<':
			b.WriteString("&lt;")
		case '>':
			b.WriteString("&gt;")
		case '"':
			b.WriteString("&quot;")
		case '\t':
			b.WriteString("&#9;")
		case '\n':
			b.WriteString("&#10;")
		case '\r':
			b.WriteString("&#13;")
		default:
			b.WriteRune(r)
		}
	}
	return b.String()
}

// ValidXMLChar reports whether r is legal in an XML 1.0 document.
//
// lxml raises rather than escaping control characters other than tab, LF and
// CR, so go-pptx rejects them too instead of emitting bytes no parser will read
// back.
func ValidXMLChar(r rune) bool {
	switch {
	case r == 0x09, r == 0x0A, r == 0x0D:
		return true
	case r >= 0x20 && r <= 0xD7FF:
		return true
	case r >= 0xE000 && r <= 0xFFFD:
		return true
	case r >= 0x10000 && r <= 0x10FFFF:
		return true
	}
	return false
}

// CheckText returns an error when any text or attribute value in the tree holds
// something XML cannot, which would make the serialized part unreadable. It
// checks the strings rather than the output because escaping turns some invalid
// bytes into U+FFFD.
func (e *Element) CheckText() error {
	for _, d := range e.NSDecls {
		if err := CheckXMLText(d.URI); err != nil {
			return fmt.Errorf("namespace on <%s>: %w", e.SerTag(), err)
		}
	}
	for _, a := range e.Attrs {
		if err := CheckXMLText(a.Value); err != nil {
			return fmt.Errorf("attribute %s of <%s>: %w", a.SerName(), e.SerTag(), err)
		}
	}
	if err := CheckXMLText(e.Text); err != nil {
		return fmt.Errorf("text of <%s>: %w", e.SerTag(), err)
	}
	if err := CheckXMLText(e.Tail); err != nil {
		return fmt.Errorf("text after <%s>: %w", e.SerTag(), err)
	}
	for _, c := range e.Children {
		if err := c.CheckText(); err != nil {
			return err
		}
	}
	return nil
}

// CheckXMLText returns an error when s contains a character XML 1.0 forbids.
func CheckXMLText(s string) error {
	for i, r := range s {
		// A literal U+FFFD is valid; ranging yields the same rune for a bad byte.
		if r == utf8.RuneError && !strings.HasPrefix(s[i:], "\uFFFD") {
			return fmt.Errorf("oxml: invalid UTF-8 at byte %d", i)
		}
		if !ValidXMLChar(r) {
			return fmt.Errorf("oxml: character U+%04X at byte %d is not valid in XML 1.0", r, i)
		}
	}
	return nil
}
