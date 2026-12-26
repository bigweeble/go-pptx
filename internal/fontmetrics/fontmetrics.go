// Package fontmetrics measures text using the metrics in TrueType and OpenType
// font files, and locates the fonts installed on the system.
//
// python-pptx measures text by rasterizing it with Pillow's ImageFont and
// taking the pixel bounding box. golang.org/x/image/font/sfnt is the closest
// equivalent available here: the same font parsing, exposed as outlines and
// metrics rather than as pixels. RenderedSize composes the same ink bounding
// box Pillow reports, and its doc comment records which details of Pillow's
// behaviour were measured rather than assumed.
//
// One difference cannot be closed. Pillow runs the font's TrueType hinting
// bytecode, which grid-fits each outline before measuring it; sfnt does not
// interpret that bytecode. Widths agree because advances are quantized the same
// way, but an unhinted ink box is up to two pixels taller. The consequence for
// the only observable output — the point size fit_text settles on — is measured
// by TestFitTextSizeMatchesPythonPptx, which also holds the error to the safe
// direction of choosing a smaller size.
//
// This package also supplies the font discovery that sfnt deliberately leaves
// out — sfnt parses a font you hand it and has no opinion about where fonts
// live — so Find and Load correspond to python-pptx's FontFiles.
package fontmetrics

import (
	"fmt"
	"os"
	"path/filepath"
	"runtime"
	"strings"
	"sync"

	"golang.org/x/image/font"
	"golang.org/x/image/font/sfnt"
	"golang.org/x/image/math/fixed"
)

// Font measures text in one face.
//
// A Font is safe for concurrent use: sfnt.Buffer is not, so each measurement
// allocates its own rather than sharing one across calls.
type Font struct {
	sf         *sfnt.Font
	familyName string
	// bold and italic describe the face, and are what Find matches on.
	bold, italic bool
}

// FamilyName returns the font's family name.
func (f *Font) FamilyName() string { return f.familyName }

// IsBold reports whether the face is bold.
func (f *Font) IsBold() bool { return f.bold }

// IsItalic reports whether the face is italic.
func (f *Font) IsItalic() bool { return f.italic }

// ppemFor converts a point size to pixels-per-em.
//
// Type is measured at 72 points to the inch and this measurement has no screen
// behind it, so one point is one pixel and the point size is the ppem directly.
func ppemFor(pointSize float64) fixed.Int26_6 {
	return fixed.Int26_6(pointSize * 64)
}

// glyph returns the glyph index for r, falling back to the space glyph.
//
// A rune the font has no glyph for measures as a space rather than as nothing,
// so a run of missing glyphs still takes up room.
func (f *Font) glyph(buf *sfnt.Buffer, r rune) (sfnt.GlyphIndex, bool) {
	if gid, err := f.sf.GlyphIndex(buf, r); err == nil && gid != 0 {
		return gid, true
	}
	if gid, err := f.sf.GlyphIndex(buf, ' '); err == nil {
		return gid, true
	}
	return 0, false
}

// TextWidth returns the width of s in points when rendered at pointSize.
//
// python-pptx measures with Pillow's getbbox and takes right-left, which is the
// ink bounding box of the rendered string rather than the sum of its advances.
// The two differ by the side bearings: an Arial "A" advances 8px at 12pt but
// its ink box is 10px wide, because the glyph overhangs its origin. Summing
// advances therefore understates what python-pptx would measure, so this
// composes the same ink box instead.
func (f *Font) TextWidth(s string, pointSize float64) float64 {
	w, _ := f.RenderedSize(s, pointSize)
	return w
}

// LineHeight returns the height of one line of text in points.
//
// python-pptx does not use the font's line height for this. It measures the
// rendered height of the literal string "Ty" — an ascender and a descender —
// and multiplies by the line count, so that is what this returns. Substituting
// ascent+descent+lineGap gives a noticeably taller line and a different
// best-fit size.
func (f *Font) LineHeight(pointSize float64) float64 {
	if f.sf == nil {
		return pointSize
	}
	_, h := f.RenderedSize("Ty", pointSize)
	return h
}

// RenderedSize returns the ink bounding box of s at pointSize, in points.
//
// Ported from _rendered_size, which is Pillow's getbbox. Glyphs are laid out
// along the baseline at their unrounded advances and the union of their ink
// boxes is taken; kerning is not applied, because Pillow kerns only through the
// optional Raqm layout engine, which a default install does not have. Measured
// against Pillow 11.3, it reports "AV" as exactly the sum of "A" and "V".
func (f *Font) RenderedSize(s string, pointSize float64) (width, height float64) {
	if f.sf == nil || s == "" {
		return 0, 0
	}
	ppem := ppemFor(pointSize)
	var buf sfnt.Buffer

	var penX fixed.Int26_6
	var minX, maxX, minY, maxY fixed.Int26_6
	first := true

	for _, r := range s {
		gid, ok := f.glyph(&buf, r)
		if !ok {
			continue
		}
		bounds, adv, err := f.sf.GlyphBounds(&buf, gid, ppem, font.HintingFull)
		if err != nil {
			continue
		}

		// A space has no ink. Including its empty box would drag the right
		// edge out to the pen position and overstate a trailing space.
		if bounds.Min.X != bounds.Max.X || bounds.Min.Y != bounds.Max.Y {
			l, r := penX+bounds.Min.X, penX+bounds.Max.X
			if first {
				minX, maxX, minY, maxY = l, r, bounds.Min.Y, bounds.Max.Y
				first = false
			} else {
				if l < minX {
					minX = l
				}
				if r > maxX {
					maxX = r
				}
				if bounds.Min.Y < minY {
					minY = bounds.Min.Y
				}
				if bounds.Max.Y > maxY {
					maxY = bounds.Max.Y
				}
			}
		}
		penX += adv
	}

	if first {
		// Nothing with ink in it, e.g. a string of spaces. Pillow reports an
		// empty box for that.
		return 0, 0
	}

	// Pillow reports the box in whole pixels, flooring the near edges and
	// ceiling the far ones so the ink is never clipped.
	return float64(ceilPx(maxX) - floorPx(minX)), float64(ceilPx(maxY) - floorPx(minY))
}

// floorPx and ceilPx convert a 26.6 value to the whole pixel below and above.
func floorPx(v fixed.Int26_6) int { return int(v >> 6) }
func ceilPx(v fixed.Int26_6) int  { return int((v + 63) >> 6) }

// Parse reads a font from its bytes.
//
// blob must remain unmodified for the lifetime of the returned Font: sfnt reads
// through to it lazily rather than copying the tables out.
func Parse(blob []byte) (*Font, error) {
	sf, err := parseOneFont(blob)
	if err != nil {
		return nil, err
	}

	f := &Font{sf: sf}

	var buf sfnt.Buffer
	// A font with no family name is still usable for measuring; it just cannot
	// be found by name, so an error here is not fatal.
	if name, err := sf.Name(&buf, sfnt.NameIDFamily); err == nil {
		f.familyName = name
	}
	if sub, err := sf.Name(&buf, sfnt.NameIDSubfamily); err == nil {
		f.bold, f.italic = styleFromSubfamily(sub)
	}
	return f, nil
}

// parseOneFont parses a font file, taking the first face of a collection.
func parseOneFont(blob []byte) (*sfnt.Font, error) {
	if len(blob) >= 4 && string(blob[:4]) == "ttcf" {
		coll, err := sfnt.ParseCollection(blob)
		if err != nil {
			return nil, fmt.Errorf("fontmetrics: parsing font collection: %w", err)
		}
		if coll.NumFonts() == 0 {
			return nil, fmt.Errorf("fontmetrics: font collection is empty")
		}
		sf, err := coll.Font(0)
		if err != nil {
			return nil, fmt.Errorf("fontmetrics: reading first font of collection: %w", err)
		}
		return sf, nil
	}

	sf, err := sfnt.Parse(blob)
	if err != nil {
		return nil, fmt.Errorf("fontmetrics: parsing font: %w", err)
	}
	return sf, nil
}

// nearlyBoldWeights are weight names that CONTAIN "bold" without being bold.
//
// A plain substring test classifies Semibold as bold, which puts a semibold
// face in the index under the family's bold slot and makes Find return the
// wrong weight. The head table's macStyle bold bit is 0 for all of these, so
// excluding them is what agrees with the reference rather than a judgement
// call about how heavy they look.
var nearlyBoldWeights = []string{
	"semibold", "semi bold", "semi-bold",
	"demibold", "demi bold", "demi-bold",
	"extrabold", "extra bold", "extra-bold",
	"ultrabold", "ultra bold", "ultra-bold",
}

// styleFromSubfamily reads bold and italic out of a subfamily name such as
// "Bold Italic".
//
// The head table's macStyle bits are the canonical source, but sfnt does not
// expose them and the subfamily name agrees with them on the faces that ship
// with an operating system. "Oblique" is a slanted rather than a true italic;
// it is treated as italic because that is the face a caller asking for italic
// wants.
func styleFromSubfamily(subfamily string) (bold, italic bool) {
	s := strings.ToLower(subfamily)

	bold = strings.Contains(s, "bold")
	for _, w := range nearlyBoldWeights {
		if strings.Contains(s, w) {
			bold = false
			break
		}
	}
	return bold, strings.Contains(s, "italic") || strings.Contains(s, "oblique")
}

// ParseFile reads a font from a file on disk.
func ParseFile(path string) (*Font, error) {
	blob, err := os.ReadFile(path)
	if err != nil {
		return nil, fmt.Errorf("fontmetrics: reading %q: %w", path, err)
	}
	return Parse(blob)
}

var (
	fontIndexOnce sync.Once
	fontIndex     map[fontKey]string
)

// fontKey identifies a face within a family.
type fontKey struct {
	family       string
	bold, italic bool
}

// FontDirectories returns the directories searched for installed fonts.
//
// Ported from FontFiles._font_directories, extended with the Linux paths the
// reference omits — python-pptx supports only macOS and Windows here, but Go's
// reach is wider.
func FontDirectories() []string {
	home, _ := os.UserHomeDir()

	switch runtime.GOOS {
	case "darwin":
		return []string{
			"/Library/Fonts",
			"/System/Library/Fonts",
			"/System/Library/Fonts/Supplemental",
			filepath.Join(home, "Library", "Fonts"),
		}
	case "windows":
		windir := os.Getenv("WINDIR")
		if windir == "" {
			windir = `C:\Windows`
		}
		return []string{filepath.Join(windir, "Fonts")}
	default:
		return []string{
			"/usr/share/fonts",
			"/usr/local/share/fonts",
			filepath.Join(home, ".fonts"),
			filepath.Join(home, ".local", "share", "fonts"),
		}
	}
}

// buildIndex scans the font directories once, mapping family and style to a
// file path.
func buildIndex() {
	fontIndex = map[fontKey]string{}

	for _, dir := range FontDirectories() {
		_ = filepath.Walk(dir, func(path string, info os.FileInfo, err error) error {
			if err != nil || info == nil || info.IsDir() {
				// A missing or unreadable font directory is normal; skip it
				// rather than failing the whole scan.
				return nil
			}
			switch strings.ToLower(filepath.Ext(path)) {
			case ".ttf", ".otf", ".ttc":
			default:
				return nil
			}
			font, err := ParseFile(path)
			if err != nil || font.familyName == "" {
				return nil
			}
			key := fontKey{
				family: strings.ToLower(font.familyName),
				bold:   font.bold,
				italic: font.italic,
			}
			if _, seen := fontIndex[key]; !seen {
				fontIndex[key] = path
			}
			return nil
		})
	}
}

// Find returns the path of an installed font matching family and style.
//
// Ported from FontFiles.find. Falls back to the regular face of the same family
// when the exact style is not installed, because a missing bold face should
// still measure approximately right rather than fail.
func Find(family string, bold, italic bool) (string, bool) {
	fontIndexOnce.Do(buildIndex)

	lower := strings.ToLower(family)
	if path, ok := fontIndex[fontKey{lower, bold, italic}]; ok {
		return path, true
	}
	if path, ok := fontIndex[fontKey{lower, false, false}]; ok {
		return path, true
	}
	return "", false
}

// Load returns the metrics for an installed font matching family and style.
func Load(family string, bold, italic bool) (*Font, error) {
	path, ok := Find(family, bold, italic)
	if !ok {
		return nil, fmt.Errorf("fontmetrics: no installed font found for family %q", family)
	}
	return ParseFile(path)
}
