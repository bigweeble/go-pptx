package pptx_test

import (
	"bytes"
	"errors"
	"os"
	"path/filepath"
	"testing"

	pptx "github.com/bigweeble/go-pptx"
	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/opc"
	"github.com/bigweeble/go-pptx/util"
)

// TestAddPictureRejectsZeroSizedImage checks an image whose header claims no
// width or height is an error, not a division by zero while scaling.
func TestAddPictureRejectsZeroSizedImage(t *testing.T) {
	for name, size := range map[string]string{
		"zero width":  "\x00\x00\x01\x00",
		"zero height": "\x01\x00\x00\x00",
	} {
		t.Run(name, func(t *testing.T) {
			if _, err := pptx.ImageFromBlob([]byte("GIF89a"+size+"\x00\x00\x00"), "x.gif"); err == nil {
				t.Error("ImageFromBlob accepted an image with no area")
			}
		})
	}
}

// TestDirectoryPackageIgnoresLinks checks a link in an expanded package is not
// followed out of the directory.
func TestDirectoryPackageIgnoresLinks(t *testing.T) {
	outside := filepath.Join(t.TempDir(), "outside.txt")
	if err := os.WriteFile(outside, []byte("private"), 0o600); err != nil {
		t.Fatal(err)
	}
	dir := t.TempDir()
	if err := os.WriteFile(filepath.Join(dir, "real.xml"), []byte("<a/>"), 0o600); err != nil {
		t.Fatal(err)
	}
	if err := os.Symlink(outside, filepath.Join(dir, "link.xml")); err != nil {
		t.Skipf("cannot create a symbolic link: %v", err)
	}

	r, err := opc.OpenPackageReader(dir)
	if err != nil {
		t.Fatal(err)
	}
	if r.Contains("/link.xml") {
		t.Error("the reader followed a symbolic link")
	}
	if !r.Contains("/real.xml") {
		t.Error("the reader skipped a regular file")
	}
}

// TestDirectoryPackageIsLimited checks the expanded-size limit applies to a
// directory as it does to a zip.
func TestDirectoryPackageIsLimited(t *testing.T) {
	previous := opc.CurrentLimits()
	t.Cleanup(func() { opc.SetLimits(previous) })
	opc.SetLimits(opc.Limits{Expanded: 10})

	dir := t.TempDir()
	for _, name := range []string{"a.xml", "b.xml"} {
		if err := os.WriteFile(filepath.Join(dir, name), []byte("<abcd/>"), 0o600); err != nil {
			t.Fatal(err)
		}
	}
	if _, err := opc.OpenPackageReader(dir); !errors.Is(err, opc.ErrPackageTooLarge) {
		t.Errorf("err = %v, want ErrPackageTooLarge", err)
	}
}

// TestStringsXMLCannotHoldAreErrors checks a filename or progID that XML cannot
// hold is an error, not a panic while building the shape.
func TestStringsXMLCannotHoldAreErrors(t *testing.T) {
	blob, err := os.ReadFile(makePNG(t, "x.png", 2, 2, 72))
	if err != nil {
		t.Fatal(err)
	}
	at := util.Inches(1)

	for _, tc := range []struct {
		name, text string
		wantErr    bool
	}{
		{"control character", "a\x01b", true},
		{"invalid UTF-8", "a\xffb", true},
		{"replacement character", "a\uFFFDb", false},
		{"markup and accents", "é<&>\"b", false},
	} {
		t.Run(tc.name, func(t *testing.T) {
			prs, err := pptx.New()
			if err != nil {
				t.Fatal(err)
			}
			layouts, err := prs.SlideLayouts()
			if err != nil {
				t.Fatal(err)
			}
			layout, err := layouts.At(8) // "Picture with Caption"
			if err != nil {
				t.Fatal(err)
			}
			slide, err := prs.Slides().Add(layout)
			if err != nil {
				t.Fatal(err)
			}

			check := func(what string, err error) {
				t.Helper()
				if (err != nil) != tc.wantErr {
					t.Errorf("%s: err = %v, want error: %v", what, err, tc.wantErr)
				}
			}
			_, err = slide.Shapes().AddPictureFromBytes(blob, tc.text, at, at, nil, nil)
			check("AddPictureFromBytes", err)
			_, err = slide.Shapes().AddOleObjectFromBytes([]byte("x"), tc.text, at, at, nil)
			check("AddOleObjectFromBytes", err)
			placeholder, err := slide.Placeholders().Get(1)
			if err != nil {
				t.Fatal(err)
			}
			_, err = placeholder.(*pptx.Shape_).InsertPictureFromBytes(blob, tc.text)
			check("InsertPictureFromBytes", err)
		})
	}
}

// TestSaveRejectsTextXMLCannotHold checks bad text set through a method with no
// error result is reported by Save, and that the file already there survives.
func TestSaveRejectsTextXMLCannotHold(t *testing.T) {
	for _, tc := range []struct {
		name string
		set  func(*pptx.Presentation, *pptx.Shape_)
	}{
		{"text", func(_ *pptx.Presentation, s *pptx.Shape_) { s.SetText("a\xffb") }},
		{"text with markup", func(_ *pptx.Presentation, s *pptx.Shape_) { s.SetText("a\xff&b") }},
		{"name", func(_ *pptx.Presentation, s *pptx.Shape_) { s.SetName("a\x01b") }},
		{"title property", func(p *pptx.Presentation, _ *pptx.Shape_) { p.CoreProperties().SetTitle("a\xffb") }},
		{"link", func(_ *pptx.Presentation, s *pptx.Shape_) {
			if err := s.Hyperlink().SetAddress("https://example.com/\xff"); err != nil {
				t.Fatal(err)
			}
		}},
	} {
		t.Run(tc.name, func(t *testing.T) {
			prs, shape := deckWithTextbox(t)
			path := filepath.Join(t.TempDir(), "deck.pptx")
			if err := prs.Save(path); err != nil {
				t.Fatal(err)
			}
			before, err := os.ReadFile(path)
			if err != nil {
				t.Fatal(err)
			}

			tc.set(prs, shape)
			var valueErr *exc.ValueError
			if err := prs.Save(path); !errors.As(err, &valueErr) {
				t.Errorf("Save error = %v, want a *exc.ValueError", err)
			}
			after, err := os.ReadFile(path)
			if err != nil {
				t.Fatal(err)
			}
			if !bytes.Equal(before, after) {
				t.Error("a refused save changed the existing file")
			}
		})
	}
}

// TestSaveKeepsUnusualValidText checks the check does not refuse good text.
func TestSaveKeepsUnusualValidText(t *testing.T) {
	const text = "é 日本 😀 \uFFFD <&>\""
	prs, shape := deckWithTextbox(t)
	shape.SetText(text)
	path := filepath.Join(t.TempDir(), "deck.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatal(err)
	}
	reopened, err := pptx.Open(path)
	if err != nil {
		t.Fatal(err)
	}
	if got := reopened.Slides().At(0).Shapes().At(0).(*pptx.Shape_).TextFrame().Text(); got != text {
		t.Errorf("text = %q, want %q", got, text)
	}
}

// TestInsertIntoBadlyNamedPlaceholder checks a placeholder's name cannot make
// building its replacement panic.
func TestInsertIntoBadlyNamedPlaceholder(t *testing.T) {
	prs, err := pptx.New()
	if err != nil {
		t.Fatal(err)
	}
	layouts, err := prs.SlideLayouts()
	if err != nil {
		t.Fatal(err)
	}
	layout, err := layouts.At(1) // "Title and Content"
	if err != nil {
		t.Fatal(err)
	}
	slide, err := prs.Slides().Add(layout)
	if err != nil {
		t.Fatal(err)
	}
	placeholder, err := slide.Placeholders().Get(1)
	if err != nil {
		t.Fatal(err)
	}
	shape := placeholder.(*pptx.Shape_)
	shape.SetName("a\x01b")
	if _, err := shape.InsertTable(2, 2); err == nil {
		t.Error("InsertTable accepted a name XML cannot hold")
	}
}

func deckWithTextbox(t *testing.T) (*pptx.Presentation, *pptx.Shape_) {
	t.Helper()
	prs, err := pptx.New()
	if err != nil {
		t.Fatal(err)
	}
	layouts, err := prs.SlideLayouts()
	if err != nil {
		t.Fatal(err)
	}
	layout, err := layouts.At(6) // "Blank"
	if err != nil {
		t.Fatal(err)
	}
	slide, err := prs.Slides().Add(layout)
	if err != nil {
		t.Fatal(err)
	}
	at := util.Inches(1)
	return prs, slide.Shapes().AddTextbox(at, at, at, at)
}
