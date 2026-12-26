package imgmeta_test

import (
	"os"
	"path/filepath"
	"strconv"
	"strings"
	"testing"

	"github.com/bigweeble/go-pptx/internal/imgmeta"
	"github.com/bigweeble/go-pptx/internal/pyexec"
)

// makeImages writes a set of test images with Pillow, covering each format and
// a range of resolutions, and returns the directory holding them.
//
// Generating them with Pillow rather than committing fixtures means the parity
// test compares against the exact library python-pptx uses, on files that
// library produced.
func makeImages(t *testing.T) string {
	t.Helper()
	pyexec.SkipIfUnavailable(t)

	dir := t.TempDir()
	pyexec.RunArgs(t, `
import sys
from PIL import Image

outdir = sys.argv[1]

def save(name, mode, size, **kw):
    Image.new(mode, size, "red").save(f"{outdir}/{name}", **kw)

# PNG with and without a pHYs chunk.
save("plain.png", "RGB", (100, 50))
save("dpi300.png", "RGB", (100, 50), dpi=(300, 300))
save("dpi_asym.png", "RGB", (64, 32), dpi=(150, 300))

# JPEG carries resolution in a JFIF APP0 segment.
save("plain.jpg", "RGB", (120, 60))
save("dpi200.jpg", "RGB", (120, 60), dpi=(200, 200))

# GIF has no resolution field at all.
save("plain.gif", "P", (80, 40))

# BMP records pels-per-metre.
save("plain.bmp", "RGB", (30, 20))
save("dpi96.bmp", "RGB", (30, 20), dpi=(96, 96))

# TIFF records a rational resolution plus a unit.
save("plain.tiff", "RGB", (77, 33))
save("dpi72.tiff", "RGB", (77, 33), dpi=(72, 72))
save("dpi600.tiff", "RGB", (10, 10), dpi=(600, 600))
print("ok")
`, dir)
	return dir
}

// TestParseMatchesPillow compares format, pixel size and dpi against Pillow —
// the three values python-pptx actually asks Pillow for.
func TestParseMatchesPillow(t *testing.T) {
	dir := makeImages(t)

	entries, err := os.ReadDir(dir)
	if err != nil {
		t.Fatalf("reading image dir: %v", err)
	}
	if len(entries) == 0 {
		t.Fatal("no test images were generated")
	}

	for _, ent := range entries {
		name := ent.Name()
		t.Run(name, func(t *testing.T) {
			path := filepath.Join(dir, name)

			// Ask Pillow the same three questions python-pptx asks.
			want := pyexec.RunArgs(t, `
import sys
from PIL import Image
im = Image.open(sys.argv[1])

def int_dpi(dpi):
    try:
        v = int(round(float(dpi)))
        if v < 1 or v > 2048:
            v = 72
    except (TypeError, ValueError):
        v = 72
    return v

pil_dpi = im.info.get("dpi")
if isinstance(pil_dpi, tuple):
    dpi = (int_dpi(pil_dpi[0]), int_dpi(pil_dpi[1]))
else:
    dpi = (72, 72)

print("%s|%d|%d|%d|%d" % (im.format, im.size[0], im.size[1], dpi[0], dpi[1]))
`, path)

			blob, err := os.ReadFile(path)
			if err != nil {
				t.Fatalf("reading %s: %v", name, err)
			}
			info, err := imgmeta.Parse(blob)
			if err != nil {
				t.Fatalf("Parse(%s): %v", name, err)
			}

			got := strings.Join([]string{
				info.Format.String(),
				strconv.Itoa(info.Width),
				strconv.Itoa(info.Height),
				strconv.Itoa(info.HorzDPI),
				strconv.Itoa(info.VertDPI),
			}, "|")

			if got != want {
				t.Errorf("%s\n  go:     %s\n  pillow: %s", name, got, want)
			}
		})
	}
}

// TestExtMatchesPython checks the canonical extension mapping, where JPEG maps
// to "jpg" rather than "jpeg".
func TestExtMatchesPython(t *testing.T) {
	for _, tc := range []struct {
		format imgmeta.Format
		want   string
	}{
		{imgmeta.FormatBMP, "bmp"},
		{imgmeta.FormatGIF, "gif"},
		{imgmeta.FormatJPEG, "jpg"},
		{imgmeta.FormatPNG, "png"},
		{imgmeta.FormatTIFF, "tiff"},
		{imgmeta.FormatWMF, "wmf"},
	} {
		got, err := tc.format.Ext()
		if err != nil {
			t.Errorf("%s.Ext(): %v", tc.format, err)
			continue
		}
		if got != tc.want {
			t.Errorf("%s.Ext() = %q, want %q", tc.format, got, tc.want)
		}
	}
}

// TestParseRejectsUnknownFormat checks that a non-image fails cleanly.
func TestParseRejectsUnknownFormat(t *testing.T) {
	if _, err := imgmeta.Parse([]byte("this is not an image")); err == nil {
		t.Error("Parse accepted a non-image, want an error")
	}
}

// TestEMFHeaderParses covers the EMF icons go-pptx embeds for OLE objects,
// which Pillow cannot open and so cannot be compared against it.
func TestEMFHeaderParses(t *testing.T) {
	blob, err := os.ReadFile("../../templates/pptx-icon.emf")
	if err != nil {
		t.Skipf("EMF template not available: %v", err)
	}
	info, err := imgmeta.Parse(blob)
	if err != nil {
		t.Fatalf("Parse EMF: %v", err)
	}
	if info.Format != imgmeta.FormatEMF {
		t.Errorf("format = %s, want EMF", info.Format)
	}
	if info.Width <= 0 || info.Height <= 0 {
		t.Errorf("EMF size = %dx%d, want positive dimensions", info.Width, info.Height)
	}
}
