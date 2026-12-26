package pptx_test

import (
	"os"
	"path/filepath"
	"testing"

	pptx "github.com/bigweeble/go-pptx"
	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/util"
)

// makePNG writes a PNG of the given size and dpi with Pillow and returns its
// path.
func makePNG(t *testing.T, name string, w, h, dpi int) string {
	t.Helper()
	pyexec.SkipIfUnavailable(t)

	path := filepath.Join(t.TempDir(), name)
	pyexec.RunArgs(t, `
import sys
from PIL import Image
path, w, h, dpi = sys.argv[1], int(sys.argv[2]), int(sys.argv[3]), int(sys.argv[4])
Image.new("RGB", (w, h), "blue").save(path, dpi=(dpi, dpi))
print("ok")
`, path, itoaTest(w), itoaTest(h), itoaTest(dpi))
	return path
}

func itoaTest(i int) string {
	if i == 0 {
		return "0"
	}
	var b [20]byte
	p := len(b)
	for i > 0 {
		p--
		b[p] = byte('0' + i%10)
		i /= 10
	}
	return string(b[p:])
}

// TestAddPictureNativeSize places an image with no explicit size and checks the
// size is derived from its pixels and dpi.
func TestAddPictureNativeSize(t *testing.T) {
	// 144x72 pixels at 144 dpi is exactly 1.0 x 0.5 inches.
	imgPath := makePNG(t, "native.png", 144, 72, 144)

	prs, _ := pptx.New()
	layouts, _ := prs.SlideLayouts()
	blank, _ := layouts.At(6)
	slide, err := prs.Slides().Add(blank)
	if err != nil {
		t.Fatalf("Add slide: %v", err)
	}

	pic, err := slide.Shapes().AddPicture(imgPath, util.Inches(1), util.Inches(1), nil, nil)
	if err != nil {
		t.Fatalf("AddPicture: %v", err)
	}

	if w := pic.Width(); w == nil || *w != util.Inches(1) {
		t.Errorf("picture width = %v, want %d EMU", w, int64(util.Inches(1)))
	}
	if h := pic.Height(); h == nil || *h != util.Inches(0.5) {
		t.Errorf("picture height = %v, want %d EMU", h, int64(util.Inches(0.5)))
	}
	if pic.ShapeType() != enum.MSO_SHAPE_TYPE_PICTURE {
		t.Errorf("shape type = %v, want PICTURE", pic.ShapeType())
	}
}

// TestAddPictureAspectRatio checks that giving one dimension derives the other.
func TestAddPictureAspectRatio(t *testing.T) {
	imgPath := makePNG(t, "aspect.png", 200, 100, 72)

	prs, _ := pptx.New()
	layouts, _ := prs.SlideLayouts()
	blank, _ := layouts.At(6)
	slide, _ := prs.Slides().Add(blank)

	width := util.Inches(4)
	pic, err := slide.Shapes().AddPicture(imgPath, 0, 0, &width, nil)
	if err != nil {
		t.Fatalf("AddPicture: %v", err)
	}

	// 2:1 source, so a 4-inch width implies a 2-inch height.
	if h := pic.Height(); h == nil || *h != util.Inches(2) {
		t.Errorf("derived height = %v, want %d EMU", h, int64(util.Inches(2)))
	}
}

// TestAddPictureDeduplicates checks that inserting the same image twice reuses
// one image part rather than embedding it twice.
func TestAddPictureDeduplicates(t *testing.T) {
	imgPath := makePNG(t, "dup.png", 50, 50, 72)

	prs, _ := pptx.New()
	layouts, _ := prs.SlideLayouts()
	blank, _ := layouts.At(6)
	slide, _ := prs.Slides().Add(blank)

	if _, err := slide.Shapes().AddPicture(imgPath, 0, 0, nil, nil); err != nil {
		t.Fatalf("first AddPicture: %v", err)
	}
	if _, err := slide.Shapes().AddPicture(imgPath, util.Inches(2), 0, nil, nil); err != nil {
		t.Fatalf("second AddPicture: %v", err)
	}

	path := filepath.Join(t.TempDir(), "dedup.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys, zipfile
names = [n for n in zipfile.ZipFile(sys.argv[1]).namelist() if n.startswith("ppt/media/")]
print(len(names))
`, path)

	if got != "1" {
		t.Errorf("package holds %s media parts, want 1 (the image should be reused)", got)
	}
}

// TestPictureReadBackByPython is the parity gate: python-pptx must read the
// picture go-pptx wrote, at the right size, with the image intact.
func TestPictureReadBackByPython(t *testing.T) {
	imgPath := makePNG(t, "parity.png", 300, 150, 150)

	prs, _ := pptx.New()
	layouts, _ := prs.SlideLayouts()
	blank, _ := layouts.At(6)
	slide, _ := prs.Slides().Add(blank)

	pic, err := slide.Shapes().AddPicture(imgPath,
		util.Inches(1), util.Inches(2), nil, nil)
	if err != nil {
		t.Fatalf("AddPicture: %v", err)
	}
	pic.SetDesc("a blue rectangle")

	outPath := filepath.Join(t.TempDir(), "pic.pptx")
	if err := prs.Save(outPath); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
prs = Presentation(sys.argv[1])
pic = prs.slides[0].shapes[0]
print("|".join([
    str(pic.shape_type),
    str(pic.left), str(pic.top), str(pic.width), str(pic.height),
    pic.image.ext,
    str(pic.image.size),
    str(pic.image.dpi),
]))
`, outPath)

	// 300x150 px at 150 dpi is 2.0 x 1.0 inches: 1828800 x 914400 EMU.
	want := "PICTURE (13)|914400|1828800|1828800|914400|png|(300, 150)|(150, 150)"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestAddPictureFromBytes checks the in-memory path.
func TestAddPictureFromBytes(t *testing.T) {
	imgPath := makePNG(t, "bytes.png", 60, 60, 72)
	blob, err := os.ReadFile(imgPath)
	if err != nil {
		t.Fatalf("reading image: %v", err)
	}

	prs, _ := pptx.New()
	layouts, _ := prs.SlideLayouts()
	blank, _ := layouts.At(6)
	slide, _ := prs.Slides().Add(blank)

	pic, err := slide.Shapes().AddPictureFromBytes(blob, "bytes.png", 0, 0, nil, nil)
	if err != nil {
		t.Fatalf("AddPictureFromBytes: %v", err)
	}
	if pic.ImageRID() == "" {
		t.Error("picture has no image relationship")
	}
}

// TestAddPictureRejectsNonImage checks the format guard.
func TestAddPictureRejectsNonImage(t *testing.T) {
	prs, _ := pptx.New()
	layouts, _ := prs.SlideLayouts()
	blank, _ := layouts.At(6)
	slide, _ := prs.Slides().Add(blank)

	_, err := slide.Shapes().AddPictureFromBytes([]byte("not an image"), "x.png", 0, 0, nil, nil)
	if err == nil {
		t.Error("AddPictureFromBytes accepted a non-image, want an error")
	}
}
