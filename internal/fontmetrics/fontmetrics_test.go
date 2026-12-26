package fontmetrics

import (
	"os"
	"path/filepath"
	"runtime"
	"strings"
	"sync"
	"testing"
)

// The measurement itself is compared against Pillow from the root package,
// where the Python harness lives. What is covered here is everything else: font
// discovery, collection handling, the style parsing that Find matches on, and
// the behaviour on input that is not a font at all.

// anyInstalledFont returns the path of a font present on this machine.
func anyInstalledFont(t *testing.T) string {
	t.Helper()
	for _, dir := range FontDirectories() {
		var found string
		_ = filepath.Walk(dir, func(path string, info os.FileInfo, err error) error {
			if err != nil || info == nil || info.IsDir() || found != "" {
				return nil
			}
			if strings.EqualFold(filepath.Ext(path), ".ttf") {
				found = path
			}
			return nil
		})
		if found != "" {
			return found
		}
	}
	t.Skip("no TrueType font found on this machine")
	return ""
}

func TestStyleFromSubfamily(t *testing.T) {
	// Cases beyond the obvious: "Oblique" is a slanted rather than a true
	// italic and is treated as italic because that is the face a caller asking
	// for italic wants; "Semibold" is deliberately NOT bold, since matching it
	// would make Find return a semibold face for a bold request.
	cases := []struct {
		subfamily            string
		wantBold, wantItalic bool
	}{
		{"Regular", false, false},
		{"Bold", true, false},
		{"Italic", false, true},
		{"Bold Italic", true, true},
		{"BoldItalic", true, true},
		{"Oblique", false, true},
		{"Bold Oblique", true, true},
		{"bold italic", true, true},
		{"", false, false},
		{"Semibold", false, false},
		{"SemiBold Italic", false, true},
		{"Demi Bold", false, false},
		{"ExtraBold", false, false},
		{"Ultra-Bold Oblique", false, true},
		{"Condensed", false, false},
		{"Condensed Bold", true, false},
	}

	for _, c := range cases {
		bold, italic := styleFromSubfamily(c.subfamily)
		if bold != c.wantBold || italic != c.wantItalic {
			t.Errorf("styleFromSubfamily(%q) = (%v, %v), want (%v, %v)",
				c.subfamily, bold, italic, c.wantBold, c.wantItalic)
		}
	}
}

func TestParseRejectsNonFonts(t *testing.T) {
	cases := []struct {
		name string
		blob []byte
	}{
		{"empty", nil},
		{"too short", []byte{0, 1, 0}},
		{"not a font", []byte("this is plain text, not a font file at all")},
		// A truncated collection header: the tag is right but there is no
		// offset table behind it, which would panic a parser that trusted it.
		{"truncated collection", []byte("ttcf\x00\x01\x00\x00")},
	}

	for _, c := range cases {
		if _, err := Parse(c.blob); err == nil {
			t.Errorf("Parse(%s) returned no error", c.name)
		}
	}
}

func TestParseFileReportsMissingFile(t *testing.T) {
	if _, err := ParseFile(filepath.Join(t.TempDir(), "nope.ttf")); err == nil {
		t.Error("ParseFile on a missing path returned no error")
	}
}

func TestParseRealFont(t *testing.T) {
	path := anyInstalledFont(t)
	font, err := ParseFile(path)
	if err != nil {
		t.Fatalf("ParseFile(%s): %v", path, err)
	}
	if font.FamilyName() == "" {
		t.Errorf("%s parsed with an empty family name", path)
	}
	// A font that measures every string as nothing would pass a weaker check.
	if w := font.TextWidth("Hello", 12); w <= 0 {
		t.Errorf("TextWidth = %v for a real font, want > 0", w)
	}
	if h := font.LineHeight(12); h <= 0 {
		t.Errorf("LineHeight = %v for a real font, want > 0", h)
	}
}

func TestMeasurementEdgeCases(t *testing.T) {
	font, err := ParseFile(anyInstalledFont(t))
	if err != nil {
		t.Fatal(err)
	}

	if w := font.TextWidth("", 12); w != 0 {
		t.Errorf("empty string measured %v wide, want 0", w)
	}
	// A string of spaces has no ink, so its bounding box is empty even though
	// the text occupies horizontal room. Pillow reports the same.
	if w := font.TextWidth("   ", 12); w != 0 {
		t.Errorf("a run of spaces measured %v wide, want 0 (no ink)", w)
	}
	// Width must scale with point size; a parser that ignored ppem would
	// return the same number for both.
	small, large := font.TextWidth("Hello", 12), font.TextWidth("Hello", 48)
	if large <= small {
		t.Errorf("width at 48pt (%v) is not greater than at 12pt (%v)", large, small)
	}
	// A rune the font has no glyph for measures as a space rather than as
	// nothing, so unmappable text still takes up room.
	if w := font.TextWidth("\U0010FFFF", 12); w < 0 {
		t.Errorf("an unmappable rune measured %v, want a non-negative width", w)
	}
}

func TestFontIsSafeForConcurrentUse(t *testing.T) {
	font, err := ParseFile(anyInstalledFont(t))
	if err != nil {
		t.Fatal(err)
	}

	// sfnt.Buffer is not safe to share, so each measurement allocates its own.
	// Run under -race to make a regression here visible.
	const n = 32
	var wg sync.WaitGroup
	widths := make([]float64, n)
	for i := 0; i < n; i++ {
		wg.Add(1)
		go func(i int) {
			defer wg.Done()
			widths[i] = font.TextWidth("The quick brown fox", 18)
		}(i)
	}
	wg.Wait()

	for i, w := range widths {
		if w != widths[0] {
			t.Fatalf("concurrent measurement %d gave %v, first gave %v", i, w, widths[0])
		}
	}
}

func TestFontDirectoriesAreAbsolute(t *testing.T) {
	dirs := FontDirectories()
	if len(dirs) == 0 {
		t.Fatalf("no font directories for %s", runtime.GOOS)
	}
	for _, d := range dirs {
		if !filepath.IsAbs(d) {
			t.Errorf("font directory %q is not absolute", d)
		}
	}
}

func TestFindMissingFamily(t *testing.T) {
	if path, ok := Find("No Such Font Family At All", false, false); ok {
		t.Errorf("Find returned %q for a font that does not exist", path)
	}
	if _, err := Load("No Such Font Family At All", false, false); err == nil {
		t.Error("Load returned no error for a font that does not exist")
	}
}

func TestFindFallsBackToRegularFace(t *testing.T) {
	// Find falls back to the regular face when the requested style is not
	// installed, so a missing bold face still measures approximately right
	// rather than failing outright.
	path := anyInstalledFont(t)
	font, err := ParseFile(path)
	if err != nil {
		t.Fatal(err)
	}
	family := font.FamilyName()
	if family == "" || font.IsBold() || font.IsItalic() {
		t.Skip("need a regular face with a family name to test the fallback")
	}

	// Whatever the machine has, a request for this family in any style must
	// resolve to something rather than fail.
	for _, style := range []struct{ bold, italic bool }{
		{false, false}, {true, false}, {false, true}, {true, true},
	} {
		if _, ok := Find(family, style.bold, style.italic); !ok {
			t.Errorf("Find(%q, bold=%v, italic=%v) found nothing, but the "+
				"regular face is installed and should have been the fallback",
				family, style.bold, style.italic)
		}
	}
}
