package pptx

import (
	"encoding/json"
	"math"
	"os"
	"testing"

	"github.com/bigweeble/go-pptx/internal/fontmetrics"
	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/util"
)

// Text fitting is the one part of this port that cannot be made exact.
//
// python-pptx measures text by rasterizing it with Pillow, which runs the
// font's TrueType hinting bytecode and grid-fits each outline before measuring
// the result. golang.org/x/image/font/sfnt quantizes advances the same way but
// does not interpret hinting bytecode — its own source says so — so glyph ink
// boxes come out of the unhinted outline and land up to two pixels taller.
//
// The tests below pin down how far that propagates. They are differential: the
// expected values come from running python-pptx, not from constants recorded
// here, so they track the reference rather than a snapshot of it.

// parityFontFile is a font present on the test machine, used by both sides.
//
// The comparison needs one font file both implementations can open; which font
// it is does not matter, only that it is the same one.
func parityFontFile(t *testing.T) string {
	t.Helper()
	for _, path := range []string{
		"/System/Library/Fonts/Supplemental/Arial.ttf",
		"/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
		"/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
		`C:\Windows\Fonts\arial.ttf`,
	} {
		if _, err := os.Stat(path); err == nil {
			return path
		}
	}
	t.Skip("no font file available on this machine for a parity comparison")
	return ""
}

// fitCase is one text-and-box combination to fit.
type fitCase struct {
	text string
	w, h float64 // inches
}

// fitCases spans short and long text, wide and tall boxes, and the pathological
// widths — a string of the narrowest glyph and of the widest.
//
// The tight boxes in the first group matter most: a roomy box fits at the 18pt
// cap whatever the measurement, so a corpus of roomy boxes agrees perfectly
// while testing nothing. Every case where this port and python-pptx have been
// observed to disagree is in that group.
var fitCases = []fitCase{
	{"Hello, World!", 1.0, 0.4},
	{"A somewhat longer heading that must wrap onto several lines to fit", 1.5, 0.5},
	{"A somewhat longer heading that must wrap onto several lines to fit", 2.0, 0.75},
	{"A somewhat longer heading that must wrap onto several lines to fit", 1.2, 1.2},
	{"Executive Summary: FY2026 Operating Results and Outlook", 1.2, 1.2},
	{"Quarterly Revenue Growth", 1.0, 0.4},
	{"The quick brown fox jumps over the lazy dog", 1.0, 0.4},
	{"iiiiiiiiiiiiiiiiiiii", 1.0, 0.4},

	{"Hello, World!", 1.5, 0.5}, {"Hello, World!", 2.5, 1.0}, {"Hello, World!", 4.0, 1.0},
	{"AVATAR Wave", 1.5, 0.5}, {"AVATAR Wave", 2.5, 1.0}, {"AVATAR Wave", 5.0, 0.6},
	{"The quick brown fox jumps over the lazy dog", 2.0, 0.75},
	{"The quick brown fox jumps over the lazy dog", 4.0, 1.0},
	{"The quick brown fox jumps over the lazy dog", 3.0, 0.5},
	{"Quarterly Revenue Growth", 1.5, 0.5}, {"Quarterly Revenue Growth", 2.5, 1.0},
	{"A somewhat longer heading that must wrap onto several lines to fit", 2.5, 1.0},
	{"A somewhat longer heading that must wrap onto several lines to fit", 4.0, 1.0},
	{"Executive Summary: FY2026 Operating Results and Outlook", 4.0, 1.0},
	{"Executive Summary: FY2026 Operating Results and Outlook", 2.5, 1.0},
	{"gjpqy", 1.5, 0.5}, {"gjpqy", 2.5, 1.0},
	{"iiiiiiiiiiiiiiiiiiii", 2.0, 0.75}, {"iiiiiiiiiiiiiiiiiiii", 4.0, 1.0},
	{"WWWWWWWWWW", 4.0, 1.0}, {"WWWWWWWWWW", 5.0, 0.6},
	{"Supercalifragilisticexpialidocious", 4.0, 1.0},
	{"Short", 1.5, 0.5}, {"Short", 1.2, 1.2},
}

// TestFitTextSizeMatchesPythonPptx compares the point size this port chooses
// against the one python-pptx chooses, for the same text, box and font.
//
// The chosen size is the only part of fitting that reaches the saved file, so
// it is the quantity that has to agree. Where the two differ this port must
// choose the SMALLER size: text one point small is invisible, text one point
// large overflows its shape, so the residual error from unhinted measurement is
// only acceptable in that direction.
func TestFitTextSizeMatchesPythonPptx(t *testing.T) {
	pyexec.SkipIfUnavailable(t)
	fontFile := parityFontFile(t)

	want := pythonBestFitSizes(t, fontFile, fitCases)

	font, err := fontmetrics.ParseFile(fontFile)
	if err != nil {
		t.Fatal(err)
	}

	var exact, smaller int
	for i, c := range fitCases {
		if want[i] == nil {
			// python-pptx raises TypeError when no single word fits the width
			// at any size — _break_line returns None and _wrap_lines unpacks
			// it. This port returns a size instead, giving the too-long word a
			// line of its own, so there is nothing to compare.
			continue
		}
		got := int(bestFitFontSize(c.text, util.Inches(c.w), util.Inches(c.h), 18, font))

		switch {
		case got == *want[i]:
			exact++
		case got < *want[i]:
			smaller++
		default:
			t.Errorf("fitting %q into %gx%g in: chose %dpt, python-pptx chose %dpt; "+
				"choosing a LARGER size than the reference overflows the shape",
				c.text, c.w, c.h, got, *want[i])
		}
	}

	compared := exact + smaller
	if compared == 0 {
		t.Fatal("no cases compared")
	}

	// Unhinted measurement costs a point on a minority of cases. Holding the
	// rate here means a change that makes measurement worse fails, rather than
	// silently widening the gap.
	//
	// This corpus is deliberately weighted toward tight boxes, where the fitter
	// is actually deciding something, so the rate here understates agreement on
	// ordinary text: over a corpus with realistic box sizes it is about 94%.
	// The unconditional check above is the real guarantee — never larger than
	// the reference — and this threshold guards the size of the gap.
	const minExactRate = 0.80
	if rate := float64(exact) / float64(compared); rate < minExactRate {
		t.Errorf("chose the same size as python-pptx in %d of %d cases (%.1f%%), want at least %.0f%%",
			exact, compared, rate*100, minExactRate*100)
	}
	t.Logf("size parity: %d/%d exact, %d one-or-more points smaller", exact, compared, smaller)
}

// pythonBestFitSizes returns TextFitter.best_fit_font_size for each case, with
// nil where python-pptx raises.
func pythonBestFitSizes(t *testing.T, fontFile string, cases []fitCase) []*int {
	t.Helper()

	type inCase struct {
		Text string  `json:"text"`
		W    float64 `json:"w"`
		H    float64 `json:"h"`
	}
	in := make([]inCase, len(cases))
	for i, c := range cases {
		in[i] = inCase{c.text, c.w, c.h}
	}
	// The font path travels in the payload because RunStdin passes no argv.
	payload, err := json.Marshal(map[string]any{"font": fontFile, "cases": in})
	if err != nil {
		t.Fatal(err)
	}

	out := pyexec.RunStdin(t, `
import json, sys
from pptx.text.layout import TextFitter
from pptx.util import Inches

payload = json.load(sys.stdin)
font_file = payload["font"]
results = []
for c in payload["cases"]:
    try:
        results.append(TextFitter.best_fit_font_size(
            c["text"], (Inches(c["w"]), Inches(c["h"])), 18, font_file))
    except Exception:
        # python-pptx cannot fit text whose longest word exceeds the width.
        results.append(None)
sys.stdout.write(json.dumps(results))
`+"\n", string(payload))

	var sizes []*int
	if err := json.Unmarshal([]byte(out), &sizes); err != nil {
		t.Fatalf("decoding python-pptx sizes from %q: %v", out, err)
	}
	if len(sizes) != len(cases) {
		t.Fatalf("python-pptx returned %d sizes for %d cases", len(sizes), len(cases))
	}
	return sizes
}

// TestRenderedSizeMatchesPillow compares the measurement itself, not just the
// size it leads to, so a regression in measurement is visible directly rather
// than only when it happens to move a fitted size across a boundary.
func TestRenderedSizeMatchesPillow(t *testing.T) {
	pyexec.SkipIfUnavailable(t)
	fontFile := parityFontFile(t)

	texts := []string{
		"Hello, World!", "AVATAR Wave", "iiiiiiiiii", "WWWWWWWWWW", "Ty",
		"gjpqy", "The quick brown fox jumps over the lazy dog", "A", "V", "AV",
	}
	sizes := []int{9, 12, 14, 18, 24, 36}

	type probe struct {
		Text string `json:"text"`
		Size int    `json:"size"`
	}
	var probes []probe
	for _, s := range texts {
		for _, sz := range sizes {
			probes = append(probes, probe{s, sz})
		}
	}
	payload, err := json.Marshal(map[string]any{"font": fontFile, "probes": probes})
	if err != nil {
		t.Fatal(err)
	}

	out := pyexec.RunStdin(t, `
import json, sys
from PIL import ImageFont

payload = json.load(sys.stdin)
font_file = payload["font"]
results = []
for p in payload["probes"]:
    f = ImageFont.truetype(font_file, p["size"])
    left, top, right, bottom = f.getbbox(p["text"])
    # This is exactly what pptx.text.layout._rendered_size measures.
    results.append([right - left, bottom - top])
sys.stdout.write(json.dumps(results))
`+"\n", string(payload))

	var want [][2]int
	if err := json.Unmarshal([]byte(out), &want); err != nil {
		t.Fatalf("decoding Pillow extents from %q: %v", out, err)
	}

	font, err := fontmetrics.ParseFile(fontFile)
	if err != nil {
		t.Fatal(err)
	}

	// Tolerances are the measured consequence of sfnt not running hinting
	// bytecode, confirmed against Pillow 11.3. Width tracks closely because
	// advances are quantized identically; height is systematically a pixel or
	// two greater because an unhinted outline is not grid-fitted.
	const (
		maxWidthErrPx  = 4
		maxHeightErrPx = 2
	)

	var worstW, worstH int
	for i, p := range probes {
		gotW, gotH := font.RenderedSize(p.Text, float64(p.Size))

		dw := int(math.Abs(gotW - float64(want[i][0])))
		dh := int(math.Abs(gotH - float64(want[i][1])))
		if dw > worstW {
			worstW = dw
		}
		if dh > worstH {
			worstH = dh
		}

		if dw > maxWidthErrPx {
			t.Errorf("width of %q at %dpt: got %.0fpx, Pillow %dpx (off by %d, tolerance %d)",
				p.Text, p.Size, gotW, want[i][0], dw, maxWidthErrPx)
		}
		if dh > maxHeightErrPx {
			t.Errorf("height of %q at %dpt: got %.0fpx, Pillow %dpx (off by %d, tolerance %d)",
				p.Text, p.Size, gotH, want[i][1], dh, maxHeightErrPx)
		}
	}
	t.Logf("worst deviation from Pillow over %d probes: width %dpx, height %dpx",
		len(probes), worstW, worstH)
}

// TestFitTextIgnoresExplicitNewlines pins the reference's treatment of "\n".
//
// python-pptx builds its line candidates from str.split(), which collapses all
// whitespace, so a newline in the text does not force a line break when
// fitting. Breaking on it instead made this port choose sizes up to six points
// smaller, which is why this is worth a test of its own.
func TestFitTextIgnoresExplicitNewlines(t *testing.T) {
	font, err := fontmetrics.ParseFile(parityFontFile(t))
	if err != nil {
		t.Fatal(err)
	}

	const width = util.Length(2 * 914400)
	withBreaks := wrapLines("Line one\nline two\nline three", width, 12, font)
	withSpaces := wrapLines("Line one line two line three", width, 12, font)

	if len(withBreaks) != len(withSpaces) {
		t.Fatalf("newlines changed the wrap: %d lines with \\n, %d with spaces\n%q\n%q",
			len(withBreaks), len(withSpaces), withBreaks, withSpaces)
	}
	for i := range withBreaks {
		if withBreaks[i] != withSpaces[i] {
			t.Errorf("line %d: %q with \\n, %q with spaces", i, withBreaks[i], withSpaces[i])
		}
	}
}
