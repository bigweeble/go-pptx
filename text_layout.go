package pptx

import (
	"strings"

	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/internal/fontmetrics"
	"github.com/bigweeble/go-pptx/util"
)

// Ported from pptx/text/layout.py and pptx/text/fonts.py.

// FitTextOptions carries the optional arguments to FitText.
type FitTextOptions struct {
	// FontFamily names the typeface to measure with. Defaults to Calibri, as
	// python-pptx does.
	FontFamily string
	// Bold and Italic select the face, since a bold face is wider.
	Bold, Italic bool
	// MaxSize is the largest point size to consider. Defaults to 18.
	MaxSize float64
	// FontFile measures with a specific font file instead of searching the
	// system for FontFamily.
	FontFile string
}

// defaultFitFontFamily and defaultFitMaxSize match python-pptx's defaults.
const (
	defaultFitFontFamily = "Calibri"
	defaultFitMaxSize    = 18.0
)

// FitText sets the frame's text and shrinks the font until it fits.
//
// Ported from TextFrame.fit_text. The frame's own extents less its insets give
// the available area; the largest whole point size whose wrapped text fits
// within it is applied to every run.
//
// Measurement uses the font's metric tables rather than a rasterizer, which is
// what python-pptx uses Pillow for. The two agree to within about a point at
// the borderline, and metrics are what a layout engine works from.
func (f *TextFrame) FitText(text string, width, height util.Length, opts *FitTextOptions) error {
	if opts == nil {
		opts = &FitTextOptions{}
	}
	family := opts.FontFamily
	if family == "" {
		family = defaultFitFontFamily
	}
	maxSize := opts.MaxSize
	if maxSize <= 0 {
		maxSize = defaultFitMaxSize
	}

	font, err := loadFitFont(opts, family)
	if err != nil {
		return err
	}

	// The text does not get the frame's full extent: the insets reduce it on
	// each side, and ignoring them produces text that overflows visibly.
	availWidth := width - f.MarginLeft() - f.MarginRight()
	availHeight := height - f.MarginTop() - f.MarginBottom()
	if availWidth <= 0 || availHeight <= 0 {
		return &exc.ValueError{Msg: "text frame has no usable area after margins"}
	}

	size := bestFitFontSize(text, availWidth, availHeight, maxSize, font)

	f.SetText(text)
	f.applyFontSize(util.Pt(size), family, opts.Bold, opts.Italic)

	// Autofit must be off, or PowerPoint recomputes the size and undoes the
	// fitting that was just done.
	return f.SetAutoSize(enum.MSO_AUTO_SIZE_NONE)
}

// loadFitFont resolves the font to measure with.
func loadFitFont(opts *FitTextOptions, family string) (*fontmetrics.Font, error) {
	if opts.FontFile != "" {
		return fontmetrics.ParseFile(opts.FontFile)
	}
	font, err := fontmetrics.Load(family, opts.Bold, opts.Italic)
	if err != nil {
		return nil, &exc.ValueError{Msg: err.Error()}
	}
	return font, nil
}

// applyFontSize sets size and typeface on every run in the frame.
func (f *TextFrame) applyFontSize(size util.Length, family string, bold, italic bool) {
	for para := range f.Paragraphs().All() {
		pf := para.Font()
		pf.SetSize(size)
		pf.SetName(family)
		if bold {
			pf.SetBold(true)
		}
		if italic {
			pf.SetItalic(true)
		}
		for run := range para.Runs().All() {
			rf := run.Font()
			rf.SetSize(size)
			rf.SetName(family)
			if bold {
				rf.SetBold(true)
			}
			if italic {
				rf.SetItalic(true)
			}
		}
	}
}

// bestFitFontSize returns the largest whole point size at or below maxSize
// whose wrapped text fits within the given extents.
//
// python-pptx uses a binary-search tree over the candidate sizes; a plain
// binary search over the same range does the same work with less machinery,
// and fitting is monotonic — if text fits at size n it fits at every size
// below — so the search is sound.
func bestFitFontSize(text string, width, height util.Length, maxSize float64, font *fontmetrics.Font) float64 {
	fits := func(size float64) bool {
		lines := wrapLines(text, width, size, font)
		lineHeight := util.Pt(font.LineHeight(size))
		return util.Length(len(lines))*lineHeight <= height
	}

	lo, hi := 1, int(maxSize)
	if hi < 1 {
		return 1
	}
	best := 1
	for lo <= hi {
		mid := (lo + hi) / 2
		if fits(float64(mid)) {
			best = mid
			lo = mid + 1
			continue
		}
		hi = mid - 1
	}
	return float64(best)
}

// wrapLines breaks text into lines that each fit within width.
//
// Ported from TextFitter._wrap_lines, which builds its candidate breaks from
// `text.split()` and rejoins the words with single spaces. That collapses every
// run of whitespace, newlines included, so an explicit line break in the text
// does NOT force a break here — the fitter is choosing a font size, and the
// line structure it works from is the one wrapping produces. Honouring "\n"
// instead makes this port choose a size up to six points smaller than
// python-pptx on the same text.
//
// Words are packed greedily, which selects the same breaks as the reference's
// longest-line-that-fits search because adding a word never makes a line
// narrower. A word too long for the line gets one to itself rather than being
// split.
func wrapLines(text string, width util.Length, pointSize float64, font *fontmetrics.Font) []string {
	words := strings.Fields(text)
	if len(words) == 0 {
		return nil
	}

	var lines []string
	current := ""
	for _, word := range words {
		candidate := word
		if current != "" {
			candidate = current + " " + word
		}
		if textFits(candidate, width, pointSize, font) {
			current = candidate
			continue
		}
		if current != "" {
			lines = append(lines, current)
		}
		current = word
	}
	if current != "" {
		lines = append(lines, current)
	}
	return lines
}

// textFits reports whether a string rendered at pointSize fits within width.
func textFits(s string, width util.Length, pointSize float64, font *fontmetrics.Font) bool {
	return util.Pt(font.TextWidth(s, pointSize)) <= width
}

// FitText sets the shape's text and shrinks it to fit the shape's own extents.
func (s *Shape_) FitText(text string, opts *FitTextOptions) error {
	w, h := s.Width(), s.Height()
	if w == nil || h == nil {
		return &exc.ValueError{Msg: "shape has no explicit size to fit text within"}
	}
	return s.TextFrame().FitText(text, *w, *h, opts)
}

// TextWidth returns the rendered width of s at pointSize in the named font.
//
// Exposed because callers doing their own layout need the same measurement the
// fitter uses.
func TextWidth(s, fontFamily string, bold, italic bool, pointSize float64) (util.Length, error) {
	font, err := fontmetrics.Load(fontFamily, bold, italic)
	if err != nil {
		return 0, &exc.ValueError{Msg: err.Error()}
	}
	return util.Pt(font.TextWidth(s, pointSize)), nil
}

// FontIsInstalled reports whether a font family is available for measurement.
func FontIsInstalled(fontFamily string, bold, italic bool) bool {
	_, ok := fontmetrics.Find(fontFamily, bold, italic)
	return ok
}
