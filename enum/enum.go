// Package enum provides the enumerations used throughout go-pptx.
//
// Ported from pptx/enum/. python-pptx defines each enumeration as a Python Enum
// subclass whose members carry an MS API integer value, an optional XML
// attribute value, and a docstring. Go constants cannot carry data, so each
// enumeration here is a defined int32 type paired with a package-level table
// holding the per-member values.
//
// Most of this package is generated from the python-pptx source by
// internal/tools/enumgen; see enum/GENERATED.md.
package enum

import "fmt"

// member is one enumeration member: python-pptx's
// (ms_api_value, xml_value, docstring) triple, minus the docstring, which
// becomes a Go doc comment on the constant instead.
type member struct {
	Name string
	Val  int32
	XML  string // "" means the member has no XML representation
}

// table holds the members of one enumeration and the lookups over them.
type table struct {
	typeName string
	members  []member
	byVal    map[int32]member
	byXML    map[string]int32
}

func newTable(typeName string, members ...member) *table {
	t := &table{
		typeName: typeName,
		members:  members,
		byVal:    make(map[int32]member, len(members)),
		byXML:    make(map[string]int32, len(members)),
	}
	for _, m := range members {
		t.byVal[m.Val] = m
		// First declaration wins. This is load-bearing, not incidental:
		// BaseXmlEnum.from_xml resolves with
		// `next((m for m in cls if m.xml_value == xml_value), None)`, which
		// stops at the first member in declaration order. Several
		// enumerations declare the same XML value on two members — e.g.
		// MSO_LANGUAGE_ID's ENGLISH_US/GAELIC_SCOTLAND/NO_PROOFING all carry
		// "en-US", and MSO_AUTO_SHAPE_TYPE pairs each LINE_CALLOUT_3* member
		// with its LINE_CALLOUT_4* sibling — so overwriting here would make
		// the LAST member win and silently disagree with python-pptx.
		if m.XML != "" {
			if _, dup := t.byXML[m.XML]; !dup {
				t.byXML[m.XML] = m.Val
			}
		}
	}
	return t
}

// fromXML mirrors BaseXmlEnum.from_xml.
//
// The empty string never maps to a member, even though members that have no XML
// representation carry xml_value == "". Those members are return-value-only:
// code selects them explicitly, they are never read out of an attribute.
func (t *table) fromXML(x string) (int32, error) {
	if x != "" {
		if v, ok := t.byXML[x]; ok {
			return v, nil
		}
	}
	return 0, fmt.Errorf("%s has no XML mapping for %q", t.typeName, x)
}

// toXML mirrors BaseXmlEnum.to_xml, which raises ValueError both for values that
// are not members and for members with no XML representation.
func (t *table) toXML(v int32) (string, error) {
	m, ok := t.byVal[v]
	if !ok {
		return "", fmt.Errorf("%d not a member of %s enumeration", v, t.typeName)
	}
	if m.XML == "" {
		return "", fmt.Errorf("%s.%s has no XML representation", t.typeName, m.Name)
	}
	return m.XML, nil
}

// str mirrors BaseEnum.__str__, e.g. "MIDDLE (3)".
func (t *table) str(v int32) string {
	if m, ok := t.byVal[v]; ok {
		return fmt.Sprintf("%s (%d)", m.Name, m.Val)
	}
	return fmt.Sprintf("<unknown %s (%d)>", t.typeName, v)
}

// validate mirrors BaseXmlEnum.validate.
func (t *table) validate(v int32) error {
	if _, ok := t.byVal[v]; !ok {
		return fmt.Errorf("%d not a member of %s enumeration", v, t.typeName)
	}
	return nil
}

// mustToXML panics with the error toXML would return. Generated MustToXML
// methods call it. Use it only where the value is known valid — typically an
// oxml call site downstream of a setter that already validated it.
func (t *table) mustToXML(v int32) string {
	s, err := t.toXML(v)
	if err != nil {
		panic(err)
	}
	return s
}
