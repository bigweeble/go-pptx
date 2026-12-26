package enum

import (
	"strings"
	"testing"
)

// A stand-in enum exercising the table machinery, including a member with no
// XML representation (python-pptx spells this xml_value == "").
var probeTable = newTable("PROBE",
	member{"NO_XML", 0, ""},
	member{"FIRST", 1, "first"},
	member{"SECOND", 2, "second"},
)

func TestTableFromXML(t *testing.T) {
	v, err := probeTable.fromXML("second")
	if err != nil {
		t.Fatalf("fromXML(\"second\") returned %v", err)
	}
	if v != 2 {
		t.Errorf("fromXML(\"second\") = %d, want 2", v)
	}
}

func TestTableFromXMLRejectsEmptyString(t *testing.T) {
	// python-pptx: "the empty string never maps to a member", even though
	// NO_XML carries xml_value == "".
	if _, err := probeTable.fromXML(""); err == nil {
		t.Fatal("fromXML(\"\") succeeded, want error")
	}
}

func TestTableFromXMLRejectsUnknownValue(t *testing.T) {
	_, err := probeTable.fromXML("third")
	if err == nil {
		t.Fatal("fromXML(\"third\") succeeded, want error")
	}
	if !strings.Contains(err.Error(), "PROBE") || !strings.Contains(err.Error(), "third") {
		t.Errorf("error %q should name both the type and the value", err)
	}
}

func TestTableToXML(t *testing.T) {
	s, err := probeTable.toXML(1)
	if err != nil {
		t.Fatalf("toXML(1) returned %v", err)
	}
	if s != "first" {
		t.Errorf("toXML(1) = %q, want %q", s, "first")
	}
}

func TestTableToXMLRejectsMemberWithoutXMLValue(t *testing.T) {
	_, err := probeTable.toXML(0)
	if err == nil {
		t.Fatal("toXML(0) succeeded, want error")
	}
	if !strings.Contains(err.Error(), "NO_XML") {
		t.Errorf("error %q should name the member", err)
	}
}

func TestTableToXMLRejectsNonMember(t *testing.T) {
	if _, err := probeTable.toXML(99); err == nil {
		t.Fatal("toXML(99) succeeded, want error")
	}
}

func TestTableStr(t *testing.T) {
	// python-pptx's __str__ is "NAME (value)".
	if got := probeTable.str(2); got != "SECOND (2)" {
		t.Errorf("str(2) = %q, want %q", got, "SECOND (2)")
	}
}

func TestTableValidate(t *testing.T) {
	if err := probeTable.validate(1); err != nil {
		t.Errorf("validate(1) returned %v", err)
	}
	if err := probeTable.validate(99); err == nil {
		t.Error("validate(99) succeeded, want error")
	}
}

// A stand-in enum with two members sharing one XML value, mirroring the real
// collisions in MSO_LANGUAGE_ID and MSO_AUTO_SHAPE_TYPE.
var dupTable = newTable("DUP",
	member{"FIRST_WINS", 1, "shared"},
	member{"ALSO_SHARED", 2, "shared"},
	member{"UNIQUE", 3, "unique"},
)

func TestTableFromXMLIsFirstWins(t *testing.T) {
	// BaseXmlEnum.from_xml is
	// `next((m for m in cls if m.xml_value == xml_value), None)`, so the
	// first member declared with a given XML value is the one returned.
	// Building byXML with a plain assignment in a loop would make the LAST
	// win instead, which is wrong for the six real collisions in this package.
	v, err := dupTable.fromXML("shared")
	if err != nil {
		t.Fatalf("fromXML(\"shared\") returned %v", err)
	}
	if v != 1 {
		t.Errorf("fromXML(\"shared\") = %d (%s), want 1 (FIRST_WINS)", v, dupTable.str(v))
	}
}

func TestMsoAutoSizeIsABaseEnum(t *testing.T) {
	// MSO_AUTO_SIZE has FOUR members in python-pptx: the three sizing modes plus
	// the MIXED (-2) return-value-only sentinel. Assert the count so a dropped
	// member fails here rather than surviving to the Task 5 parity test.
	if got := len(msoAutoSizeTable.members); got != 4 {
		t.Errorf("MSO_AUTO_SIZE has %d members, want 4 (NONE, SHAPE_TO_FIT_TEXT, TEXT_TO_FIT_SHAPE, MIXED)", got)
	}
	if got := MSO_AUTO_SIZE_MIXED.String(); got != "MIXED (-2)" {
		t.Errorf("MIXED String() = %q, want %q", got, "MIXED (-2)")
	}
	if got := MSO_AUTO_SIZE_TEXT_TO_FIT_SHAPE.String(); got != "TEXT_TO_FIT_SHAPE (2)" {
		t.Errorf("String() = %q, want %q", got, "TEXT_TO_FIT_SHAPE (2)")
	}
	if err := MSO_AUTO_SIZE_NONE.Validate(); err != nil {
		t.Errorf("Validate() returned %v", err)
	}
	if err := MSO_AUTO_SIZE(99).Validate(); err == nil {
		t.Error("Validate() on a non-member succeeded, want error")
	}
}
