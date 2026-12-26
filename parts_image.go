package pptx

import (
	"crypto/sha1"
	"encoding/hex"
	"fmt"
	"os"
	"path/filepath"

	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/internal/imgmeta"
	"github.com/bigweeble/go-pptx/opc"
	"github.com/bigweeble/go-pptx/oxml"
	"github.com/bigweeble/go-pptx/util"
)

// Ported from pptx/parts/image.py.

// Image is an immutable value describing an image file.
type Image struct {
	blob     []byte
	filename string
	info     imgmeta.Info
}

// ImageFromBlob returns an Image for the given bytes. The filename is recorded
// in the slide's XML, so one that XML cannot hold is an error.
func ImageFromBlob(blob []byte, filename string) (*Image, error) {
	if err := oxml.CheckXMLText(filename); err != nil {
		return nil, &exc.ValueError{Msg: fmt.Sprintf("image filename %q: %v", filename, err)}
	}
	info, err := imgmeta.Parse(blob)
	if err != nil {
		return nil, &exc.ValueError{Msg: err.Error()}
	}
	return &Image{blob: blob, filename: filename, info: info}, nil
}

// ImageFromFile returns an Image loaded from a path.
func ImageFromFile(path string) (*Image, error) {
	blob, err := os.ReadFile(path)
	if err != nil {
		return nil, fmt.Errorf("pptx: reading image %q: %w", path, err)
	}
	return ImageFromBlob(blob, filepath.Base(path))
}

// Blob returns the image bytes.
func (i *Image) Blob() []byte { return i.blob }

// Filename returns the name the image was loaded from, "" when loaded from
// memory.
func (i *Image) Filename() string { return i.filename }

// ContentType returns the image's MIME type.
func (i *Image) ContentType() (string, error) { return i.info.Format.ContentType() }

// Ext returns the canonical extension for the image's format, regardless of the
// extension its filename used.
func (i *Image) Ext() (string, error) { return i.info.Format.Ext() }

// Size returns the image's pixel dimensions.
func (i *Image) Size() (width, height int) { return i.info.Width, i.info.Height }

// DPI returns the image's resolution.
func (i *Image) DPI() (horz, vert int) { return i.info.HorzDPI, i.info.VertDPI }

// SHA1 returns the hex SHA-1 digest of the image bytes, used to recognize an
// image already present in the package.
func (i *Image) SHA1() string {
	sum := sha1.Sum(i.blob)
	return hex.EncodeToString(sum[:])
}

// NativeSize returns the image's size in EMU at its own resolution.
//
// Ported from Image._native_size. A dpi of 0 cannot occur — imgmeta normalizes
// it — but the reference guards anyway, since a division by zero here would be
// a crash rather than a bad size.
func (i *Image) NativeSize() (width, height util.Length) {
	const emuPerInch = 914400
	horz, vert := i.DPI()
	if horz <= 0 {
		horz = 72
	}
	if vert <= 0 {
		vert = 72
	}
	w := util.Length(int64(emuPerInch) * int64(i.info.Width) / int64(horz))
	h := util.Length(int64(emuPerInch) * int64(i.info.Height) / int64(vert))
	return w, h
}

// Scale returns the display size to use for the image.
//
// Ported from ImagePart.scale. When neither dimension is given the native size
// is used; when only one is given the other is derived from the aspect ratio,
// which is what makes AddPicture with a single dimension behave as users expect.
func (i *Image) Scale(width, height *util.Length) (util.Length, util.Length) {
	nativeW, nativeH := i.NativeSize()

	switch {
	case width == nil && height == nil:
		return nativeW, nativeH
	case width == nil:
		w := util.Length(int64(*height) * int64(nativeW) / int64(nativeH))
		return w, *height
	case height == nil:
		h := util.Length(int64(*width) * int64(nativeH) / int64(nativeW))
		return *width, h
	}
	return *width, *height
}

// ImagePart is an image part in the package.
type ImagePart struct {
	part  *opc.Part
	image *Image
}

// Part returns the underlying package part.
func (p *ImagePart) Part() *opc.Part { return p.part }

// Image returns the image this part holds.
func (p *ImagePart) Image() *Image { return p.image }

// Desc returns the filename to record as the picture's descriptive name.
//
// Ported from ImagePart.desc, which falls back to a generic name when the image
// was loaded from a stream and has no filename.
func (p *ImagePart) Desc() string {
	if p.image.filename != "" {
		return p.image.filename
	}
	return "image.png"
}

// getOrAddImagePart returns the package's part for this image, adding one only
// when an identical image is not already present.
//
// Ported from _ImageParts.get_or_add_image_part, which matches on the SHA-1 of
// the image bytes. Without this, inserting the same logo on twenty slides would
// embed it twenty times.
func (p *Package) getOrAddImagePart(image *Image) (*ImagePart, error) {
	sha := image.SHA1()
	for _, part := range p.pkg.IterParts() {
		if !isImageContentType(part.ContentType) {
			continue
		}
		existing, err := ImageFromBlob(part.Blob_, "")
		if err != nil {
			continue
		}
		if existing.SHA1() == sha {
			return &ImagePart{part: part, image: existing}, nil
		}
	}

	ext, err := image.Ext()
	if err != nil {
		return nil, &exc.ValueError{Msg: err.Error()}
	}
	contentType, err := image.ContentType()
	if err != nil {
		return nil, &exc.ValueError{Msg: err.Error()}
	}

	partname := p.pkg.NextPartname("/ppt/media/image%d." + ext)
	part := opc.NewPart(partname, contentType, image.blob, p.pkg)
	p.pkg.AddPart(part)
	return &ImagePart{part: part, image: image}, nil
}

// isImageContentType reports whether a content type denotes an image part.
func isImageContentType(ct string) bool {
	switch ct {
	case "image/bmp", "image/gif", "image/jpeg", "image/png",
		"image/tiff", "image/x-wmf", "image/x-emf", "image/vnd.ms-photo":
		return true
	}
	return false
}
