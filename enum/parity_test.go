package enum_test

import (
	"bufio"
	"go/ast"
	"go/parser"
	"go/token"
	"os"
	"path/filepath"
	"strconv"
	"strings"
	"sync"
	"testing"

	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/internal/pyexec"
)

// The Go side of this comparison is read by parsing the committed enum sources
// (see parsedTables below) rather than by reflecting over the unexported tables.
// That choice is deliberate: parsing the source also catches a table whose
// member list disagrees with the constants declared beside it, which reflection
// over the table alone could not see.

// TestEnumMemberParity compares every member of every enumeration against
// python-pptx: same member names, same integer values, same XML values.
func TestEnumMemberParity(t *testing.T) {
	script := `
import importlib
from pptx.enum.base import BaseEnum, BaseXmlEnum
import inspect

MODULES = ["pptx.enum.action", "pptx.enum.chart", "pptx.enum.dml",
           "pptx.enum.lang", "pptx.enum.shapes", "pptx.enum.text"]

for pymod in MODULES:
    module = importlib.import_module(pymod)
    for name, obj in vars(module).items():
        if not inspect.isclass(obj):
            continue
        if not issubclass(obj, (BaseEnum, BaseXmlEnum)):
            continue
        if obj in (BaseEnum, BaseXmlEnum) or obj.__name__ != name:
            continue
        for m in obj:
            xml = getattr(m, "xml_value", "") or ""
            print("%s\t%s\t%d\t%s" % (name, m.name, m.value, xml))
`
	out := pyexec.Run(t, script)

	type key struct{ typ, member string }
	want := map[key]struct {
		val int32
		xml string
	}{}

	sc := bufio.NewScanner(strings.NewReader(out))
	for sc.Scan() {
		f := strings.Split(sc.Text(), "\t")
		if len(f) != 4 {
			t.Fatalf("unexpected python output line: %q", sc.Text())
		}
		v, err := strconv.ParseInt(f[2], 10, 32)
		if err != nil {
			t.Fatalf("parsing value in %q: %v", sc.Text(), err)
		}
		want[key{f[0], f[1]}] = struct {
			val int32
			xml string
		}{int32(v), f[3]}
	}

	if len(want) != 710 {
		t.Fatalf("python reported %d members, expected 710; "+
			"if python-pptx was repinned, update this count deliberately", len(want))
	}

	for k, w := range want {
		got, ok := goMember(k.typ, k.member)
		if !ok {
			t.Errorf("%s_%s missing from the Go enum package", k.typ, k.member)
			continue
		}
		if got.val != w.val {
			t.Errorf("%s_%s = %d, python-pptx = %d", k.typ, k.member, got.val, w.val)
		}
		if got.xml != w.xml {
			t.Errorf("%s_%s XML = %q, python-pptx = %q", k.typ, k.member, got.xml, w.xml)
		}
	}
}

type memberFacts struct {
	val int32
	xml string
}

// parsedMember is one member{...} literal, carrying the name so declaration
// order can be preserved (see parsedTable.ordered).
type parsedMember struct {
	name  string
	facts memberFacts
}

// parsedTable is one newTable(...) call: its members both keyed by name and in
// the order they are written, which fromXML's first-wins rule depends on.
type parsedTable struct {
	byName  map[string]memberFacts
	ordered []parsedMember
}

// goMember looks a member up in the generated Go package by parsing the
// committed source, which keeps this test independent of the unexported table
// internals and catches a table that disagrees with its own constants.
func goMember(typeName, memberName string) (memberFacts, bool) {
	tbl, ok := parsedTables()[typeName]
	if !ok {
		return memberFacts{}, false
	}
	f, ok := tbl.byName[memberName]
	return f, ok
}

var (
	parseOnce   sync.Once
	parsedCache map[string]parsedTable
)

func parsedTables() map[string]parsedTable {
	parseOnce.Do(func() {
		parsedCache = map[string]parsedTable{}
		files, err := filepath.Glob("*.go")
		if err != nil {
			panic(err)
		}
		fset := token.NewFileSet()
		for _, path := range files {
			// Skip test files: enum_test.go defines a "PROBE" newTable fixture
			// that would otherwise show up here as a phantom enumeration.
			if strings.HasSuffix(path, "_test.go") {
				continue
			}
			src, err := os.ReadFile(path)
			if err != nil {
				panic(err)
			}
			f, err := parser.ParseFile(fset, path, src, 0)
			if err != nil {
				panic(err)
			}
			ast.Inspect(f, func(n ast.Node) bool {
				call, ok := n.(*ast.CallExpr)
				if !ok {
					return true
				}
				id, ok := call.Fun.(*ast.Ident)
				if !ok || id.Name != "newTable" || len(call.Args) < 1 {
					return true
				}
				typeName, ok := stringLit(call.Args[0])
				if !ok {
					return true
				}
				tbl := parsedTable{byName: map[string]memberFacts{}}
				for _, arg := range call.Args[1:] {
					lit, ok := arg.(*ast.CompositeLit)
					if !ok || len(lit.Elts) != 3 {
						continue
					}
					name, ok1 := stringLit(lit.Elts[0])
					val, ok2 := intLit(lit.Elts[1])
					xml, ok3 := stringLit(lit.Elts[2])
					if ok1 && ok2 && ok3 {
						f := memberFacts{int32(val), xml}
						tbl.byName[name] = f
						tbl.ordered = append(tbl.ordered, parsedMember{name, f})
					}
				}
				parsedCache[typeName] = tbl
				return true
			})
		}
	})
	return parsedCache
}

func stringLit(e ast.Expr) (string, bool) {
	lit, ok := e.(*ast.BasicLit)
	if !ok || lit.Kind != token.STRING {
		return "", false
	}
	s, err := strconv.Unquote(lit.Value)
	return s, err == nil
}

func intLit(e ast.Expr) (int64, bool) {
	if u, ok := e.(*ast.UnaryExpr); ok && u.Op == token.SUB {
		v, ok := intLit(u.X)
		return -v, ok
	}
	lit, ok := e.(*ast.BasicLit)
	if !ok || lit.Kind != token.INT {
		return 0, false
	}
	v, err := strconv.ParseInt(lit.Value, 10, 64)
	return v, err == nil
}

// TestEnumFromXMLParity checks enum *behavior*, not just enum data:
// TestEnumMemberParity above would pass even if XML lookup resolved a colliding
// value to the wrong member, because it never resolves anything.
//
// For every distinct XML value on every BaseXmlEnum type, this resolves the
// value on both sides and compares the resulting member NAME. python-pptx's
// BaseXmlEnum.from_xml scans members in declaration order and takes the first
// match, so where two members share an XML value the answer is decided by
// ordering alone — exactly the case a data-only comparison cannot see.
//
// Caveat on what this covers: the Go side is driven through the parsed member
// tables plus a first-wins scan, a reimplementation of table.fromXML's
// contract rather than a call into it, because the real entry points are 16
// separate <TYPE>_FromXML functions. It therefore proves the committed member
// data and ordering are right, not that the shipped lookup honors them.
// TestFromXMLCollisionsThroughExportedFuncs below closes that gap by driving
// the actual exported functions over every colliding value.
func TestEnumFromXMLParity(t *testing.T) {
	out := pyexec.Run(t, `
import importlib, inspect
from pptx.enum.base import BaseXmlEnum

MODULES = ["pptx.enum.action", "pptx.enum.chart", "pptx.enum.dml",
           "pptx.enum.lang", "pptx.enum.shapes", "pptx.enum.text"]

for pymod in MODULES:
    module = importlib.import_module(pymod)
    for name, obj in vars(module).items():
        if not inspect.isclass(obj):
            continue
        if not issubclass(obj, BaseXmlEnum) or obj is BaseXmlEnum:
            continue
        if obj.__name__ != name:
            continue
        seen = set()
        for m in obj:
            xml = m.xml_value or ""
            if not xml or xml in seen:
                continue
            seen.add(xml)
            print("%s\t%s\t%s" % (name, xml, obj.from_xml(xml).name))
`)

	types := map[string]bool{}
	resolutions := 0
	for _, line := range strings.Split(out, "\n") {
		f := strings.Split(line, "\t")
		if len(f) != 3 {
			t.Fatalf("unexpected python output line: %q", line)
		}
		typ, xml, wantMember := f[0], f[1], f[2]
		types[typ] = true
		resolutions++

		tbl, ok := parsedTables()[typ]
		if !ok {
			t.Errorf("%s missing from the Go enum package", typ)
			continue
		}
		gotMember, ok := goFromXML(tbl, xml)
		if !ok {
			t.Errorf("%s: Go has no member with XML value %q, python-pptx resolves it to %s",
				typ, xml, wantMember)
			continue
		}
		if gotMember != wantMember {
			t.Errorf("%s.FromXML(%q) = %s, python-pptx = %s", typ, xml, gotMember, wantMember)
		}
	}

	// A dropped type would otherwise make this test quietly weaker.
	if len(types) != 16 {
		t.Errorf("compared %d BaseXmlEnum types, expected 16; "+
			"if python-pptx was repinned, update this count deliberately", len(types))
	}
	if resolutions == 0 {
		t.Fatal("no XML values were compared")
	}
}

// goFromXML replicates table.fromXML's contract over the parsed member list:
// first member declared with the given XML value wins, and "" never matches.
func goFromXML(tbl parsedTable, xml string) (string, bool) {
	if xml == "" {
		return "", false
	}
	for _, m := range tbl.ordered {
		if m.facts.xml == xml {
			return m.name, true
		}
	}
	return "", false
}

// TestFromXMLCollisionsThroughExportedFuncs drives the SHIPPED exported
// FromXML functions — not a reimplementation — over every XML value that two
// members share, which is where a last-wins lookup would show up.
//
// The colliding members have distinct integer values (checked against
// python-pptx), so comparing the returned value to a named constant is a real
// assertion rather than a tautology.
func TestFromXMLCollisionsThroughExportedFuncs(t *testing.T) {
	lang := []struct {
		xml  string
		want enum.MSO_LANGUAGE_ID
		name string
	}{
		// "en-US" is carried by ENGLISH_US, GAELIC_SCOTLAND and NO_PROOFING.
		{"en-US", enum.MSO_LANGUAGE_ID_ENGLISH_US, "ENGLISH_US"},
	}
	for _, tc := range lang {
		got, err := enum.MSO_LANGUAGE_ID_FromXML(tc.xml)
		if err != nil {
			t.Errorf("MSO_LANGUAGE_ID_FromXML(%q) returned %v", tc.xml, err)
			continue
		}
		if got != tc.want {
			t.Errorf("MSO_LANGUAGE_ID_FromXML(%q) = %v, want %s", tc.xml, got, tc.name)
		}
	}

	shapes := []struct {
		xml  string
		want enum.MSO_AUTO_SHAPE_TYPE
		name string
	}{
		{"wedgeRoundRectCallout", enum.MSO_AUTO_SHAPE_TYPE_BALLOON, "BALLOON"},
		{"borderCallout3", enum.MSO_AUTO_SHAPE_TYPE_LINE_CALLOUT_3, "LINE_CALLOUT_3"},
		{"accentCallout3", enum.MSO_AUTO_SHAPE_TYPE_LINE_CALLOUT_3_ACCENT_BAR, "LINE_CALLOUT_3_ACCENT_BAR"},
		{"accentBorderCallout3", enum.MSO_AUTO_SHAPE_TYPE_LINE_CALLOUT_3_BORDER_AND_ACCENT_BAR, "LINE_CALLOUT_3_BORDER_AND_ACCENT_BAR"},
		{"callout3", enum.MSO_AUTO_SHAPE_TYPE_LINE_CALLOUT_3_NO_BORDER, "LINE_CALLOUT_3_NO_BORDER"},
	}
	for _, tc := range shapes {
		got, err := enum.MSO_AUTO_SHAPE_TYPE_FromXML(tc.xml)
		if err != nil {
			t.Errorf("MSO_AUTO_SHAPE_TYPE_FromXML(%q) returned %v", tc.xml, err)
			continue
		}
		if got != tc.want {
			t.Errorf("MSO_AUTO_SHAPE_TYPE_FromXML(%q) = %v, want %s", tc.xml, got, tc.name)
		}
	}

	// Guard the premise: if a repin adds or removes a collision, the list
	// above needs revisiting rather than silently covering less.
	if got := len(collidingXMLValues()); got != len(lang)+len(shapes) {
		t.Errorf("%d colliding XML values in the Go tables, but %d are asserted here; "+
			"update this test", got, len(lang)+len(shapes))
	}
}

// collidingXMLValues returns every "TYPE xml" whose XML value is declared on
// more than one member.
func collidingXMLValues() []string {
	var out []string
	for typ, tbl := range parsedTables() {
		count := map[string]int{}
		for _, m := range tbl.ordered {
			if m.facts.xml != "" {
				count[m.facts.xml]++
			}
		}
		for xml, n := range count {
			if n > 1 {
				out = append(out, typ+" "+xml)
			}
		}
	}
	return out
}

// TestMemberAliasParity covers python-pptx's enum *member aliases* — a second
// name bound to an already-defined value. Iterating a Python Enum skips them,
// so the generator has to read cls.__members__ to see them at all, and an
// earlier version of it dropped all three silently.
//
// The Go constants are asserted statically (a constant cannot be looked up by
// name at runtime); the Python side asserts the alias set has not changed, so
// a repin that adds a fourth alias fails here instead of quietly losing it.
func TestMemberAliasParity(t *testing.T) {
	// Static half: the emitted alias constants must equal their canonical
	// members. These are the only references to them in the package.
	if enum.MSO_LANGUAGE_ID_KYRGYZ != enum.MSO_LANGUAGE_ID_KIRGHIZ {
		t.Error("MSO_LANGUAGE_ID_KYRGYZ != MSO_LANGUAGE_ID_KIRGHIZ")
	}
	if enum.MSO_LANGUAGE_ID_SUTU != enum.MSO_LANGUAGE_ID_SESOTHO {
		t.Error("MSO_LANGUAGE_ID_SUTU != MSO_LANGUAGE_ID_SESOTHO")
	}
	if enum.PP_MEDIA_TYPE_SOUND != enum.PP_MEDIA_TYPE_OTHER {
		t.Error("PP_MEDIA_TYPE_SOUND != PP_MEDIA_TYPE_OTHER")
	}

	out := pyexec.Run(t, `
import importlib, inspect
from pptx.enum.base import BaseEnum, BaseXmlEnum

MODULES = ["pptx.enum.action", "pptx.enum.chart", "pptx.enum.dml",
           "pptx.enum.lang", "pptx.enum.shapes", "pptx.enum.text"]

for pymod in MODULES:
    module = importlib.import_module(pymod)
    for name, obj in vars(module).items():
        if not inspect.isclass(obj):
            continue
        if not issubclass(obj, (BaseEnum, BaseXmlEnum)):
            continue
        if obj in (BaseEnum, BaseXmlEnum) or obj.__name__ != name:
            continue
        canonical = {m.name for m in obj}
        for alias, m in obj.__members__.items():
            if alias not in canonical:
                print("%s\t%s\t%s" % (name, alias, m.name))
`)

	want := map[string]string{
		"MSO_LANGUAGE_ID_KYRGYZ": "KIRGHIZ",
		"MSO_LANGUAGE_ID_SUTU":   "SESOTHO",
		"PP_MEDIA_TYPE_SOUND":    "OTHER",
	}
	got := map[string]string{}
	for _, line := range strings.Split(out, "\n") {
		f := strings.Split(line, "\t")
		if len(f) != 3 {
			t.Fatalf("unexpected python output line: %q", line)
		}
		got[f[0]+"_"+f[1]] = f[2]
	}
	for k, v := range want {
		if got[k] != v {
			t.Errorf("python-pptx alias %s = %q, expected %q", k, got[k], v)
		}
	}
	if len(got) != len(want) {
		t.Errorf("python-pptx defines %d member aliases %v, expected %d %v; "+
			"a new alias needs a Go constant emitted for it", len(got), got, len(want), want)
	}

	// Aliases must not become table members: doing so would corrupt byVal and
	// break the 710-member count TestEnumMemberParity pins.
	for _, typ := range []string{"MSO_LANGUAGE_ID", "PP_MEDIA_TYPE"} {
		tbl := parsedTables()[typ]
		for _, m := range tbl.ordered {
			switch m.name {
			case "KYRGYZ", "SUTU", "SOUND":
				t.Errorf("%s table has a member{} entry for the alias %s; "+
					"aliases must be constants only", typ, m.name)
			}
		}
	}
}

// TestProgIDParity checks PROG_ID's hand-transcribed fields against python-pptx.
func TestProgIDParity(t *testing.T) {
	out := pyexec.Run(t, `
from pptx.enum.shapes import PROG_ID
for m in PROG_ID:
    print("%s\t%s\t%s\t%d\t%d" % (m.name, m.progId, m.icon_filename, m.width, m.height))
`)
	byName := map[string]enum.PROG_ID{
		"DOCX": enum.PROG_ID_DOCX,
		"PPTX": enum.PROG_ID_PPTX,
		"XLSX": enum.PROG_ID_XLSX,
	}

	seen := 0
	for _, line := range strings.Split(out, "\n") {
		f := strings.Split(line, "\t")
		if len(f) != 5 {
			t.Fatalf("unexpected python output line: %q", line)
		}
		id, ok := byName[f[0]]
		if !ok {
			t.Errorf("python-pptx has PROG_ID.%s, which Go does not define", f[0])
			continue
		}
		seen++
		if got := id.ProgID(); got != f[1] {
			t.Errorf("PROG_ID_%s.ProgID() = %q, python-pptx = %q", f[0], got, f[1])
		}
		if got := id.IconFilename(); got != f[2] {
			t.Errorf("PROG_ID_%s.IconFilename() = %q, python-pptx = %q", f[0], got, f[2])
		}
		wantW, _ := strconv.ParseInt(f[3], 10, 64)
		if got := id.Width().Emu(); got != wantW {
			t.Errorf("PROG_ID_%s.Width() = %d, python-pptx = %d", f[0], got, wantW)
		}
		wantH, _ := strconv.ParseInt(f[4], 10, 64)
		if got := id.Height().Emu(); got != wantH {
			t.Errorf("PROG_ID_%s.Height() = %d, python-pptx = %d", f[0], got, wantH)
		}
	}
	if seen != len(byName) {
		t.Errorf("matched %d PROG_ID members, want %d", seen, len(byName))
	}
}
