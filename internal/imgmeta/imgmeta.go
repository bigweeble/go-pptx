// Package imgmeta extracts the format, pixel size and resolution of an image
// from its header bytes.
//
// This replaces python-pptx's use of Pillow, which it calls for exactly three
// values: the format name, the (width, height) pixel size, and the dpi pair.
// Decoding the pixel data is never needed, so the parsers here read headers
// only — which is why go-pptx can support these formats without a dependency.
package imgmeta

import (
	"encoding/binary"
	"fmt"
	"math"
	"strings"
)

// Format identifies an image file format.
type Format string

// The formats python-pptx recognizes.
const (
	FormatBMP  Format = "BMP"
	FormatGIF  Format = "GIF"
	FormatJPEG Format = "JPEG"
	FormatPNG  Format = "PNG"
	FormatTIFF Format = "TIFF"
	FormatWMF  Format = "WMF"
	FormatEMF  Format = "EMF"
)

// Info describes an image.
type Info struct {
	Format Format
	// Width and Height are in pixels.
	Width, Height int
	// HorzDPI and VertDPI are the resolution, defaulting to 72 when the file
	// does not record one.
	HorzDPI, VertDPI int
}

// defaultDPI is used when a file specifies no resolution, or an implausible
// one. python-pptx applies the same fallback.
const defaultDPI = 72

// normalizeDPI clamps a resolution to the range python-pptx accepts.
//
// Ported from Image.dpi's int_dpi helper: anything below 1 or above 2048 is
// treated as missing and replaced with 72. Rounding is Python's round(), so
// ties go to even.
func normalizeDPI(v float64) int {
	if math.IsNaN(v) || math.IsInf(v, 0) {
		return defaultDPI
	}
	n := int(math.RoundToEven(v))
	if n < 1 || n > 2048 {
		return defaultDPI
	}
	return n
}

// Parse reads an image's header and returns its format, size and resolution.
func Parse(blob []byte) (Info, error) {
	info, err := parse(blob)
	if err != nil {
		return Info{}, err
	}
	// Callers divide by the size to keep an image's aspect ratio.
	if info.Width <= 0 || info.Height <= 0 {
		return Info{}, fmt.Errorf("imgmeta: image has no area: %d x %d pixels", info.Width, info.Height)
	}
	return info, nil
}

func parse(blob []byte) (Info, error) {
	switch {
	case hasPrefix(blob, "\x89PNG\r\n\x1a\n"):
		return parsePNG(blob)
	case hasPrefix(blob, "\xff\xd8"):
		return parseJPEG(blob)
	case hasPrefix(blob, "GIF87a"), hasPrefix(blob, "GIF89a"):
		return parseGIF(blob)
	case hasPrefix(blob, "BM"):
		return parseBMP(blob)
	case hasPrefix(blob, "II*\x00"), hasPrefix(blob, "MM\x00*"):
		return parseTIFF(blob)
	case hasPrefix(blob, "\xd7\xcd\xc6\x9a"):
		return parseWMF(blob)
	case len(blob) >= 44 && binary.LittleEndian.Uint32(blob[0:4]) == 1 &&
		string(blob[40:44]) == " EMF":
		return parseEMF(blob)
	}
	return Info{}, fmt.Errorf("imgmeta: unrecognized image format")
}

func hasPrefix(b []byte, prefix string) bool {
	return len(b) >= len(prefix) && string(b[:len(prefix)]) == prefix
}

// parsePNG reads the IHDR chunk for size and the optional pHYs chunk for
// resolution.
func parsePNG(blob []byte) (Info, error) {
	info := Info{Format: FormatPNG, HorzDPI: defaultDPI, VertDPI: defaultDPI}

	// Chunks follow the 8-byte signature: length(4) type(4) data(length) crc(4).
	off := 8
	for off+8 <= len(blob) {
		length := int(binary.BigEndian.Uint32(blob[off : off+4]))
		if length < 0 || off+8+length+4 > len(blob) {
			break
		}
		chunkType := string(blob[off+4 : off+8])
		data := blob[off+8 : off+8+length]

		switch chunkType {
		case "IHDR":
			if len(data) < 8 {
				return Info{}, fmt.Errorf("imgmeta: PNG IHDR chunk is truncated")
			}
			info.Width = int(binary.BigEndian.Uint32(data[0:4]))
			info.Height = int(binary.BigEndian.Uint32(data[4:8]))
		case "pHYs":
			// pHYs records pixels per unit; unit 1 means metres, and anything
			// else means "aspect ratio only", which carries no real dpi.
			if len(data) >= 9 && data[8] == 1 {
				xPPM := float64(binary.BigEndian.Uint32(data[0:4]))
				yPPM := float64(binary.BigEndian.Uint32(data[4:8]))
				info.HorzDPI = normalizeDPI(xPPM * 0.0254)
				info.VertDPI = normalizeDPI(yPPM * 0.0254)
			}
		case "IEND":
			return info, nil
		}
		off += 8 + length + 4
	}

	if info.Width == 0 && info.Height == 0 {
		return Info{}, fmt.Errorf("imgmeta: PNG has no IHDR chunk")
	}
	return info, nil
}

// parseJPEG walks the marker segments for the frame header and the JFIF or EXIF
// resolution.
func parseJPEG(blob []byte) (Info, error) {
	info := Info{Format: FormatJPEG, HorzDPI: defaultDPI, VertDPI: defaultDPI}
	gotSize, gotDPI := false, false

	off := 2 // skip SOI
	for off+4 <= len(blob) {
		if blob[off] != 0xFF {
			off++
			continue
		}
		marker := blob[off+1]
		// Standalone markers carry no length.
		if marker == 0xD8 || marker == 0x01 || (marker >= 0xD0 && marker <= 0xD7) {
			off += 2
			continue
		}
		if marker == 0xD9 { // EOI
			break
		}
		if off+4 > len(blob) {
			break
		}
		segLen := int(binary.BigEndian.Uint16(blob[off+2 : off+4]))
		if segLen < 2 || off+2+segLen > len(blob) {
			break
		}
		data := blob[off+4 : off+2+segLen]

		switch {
		case marker == 0xE0 && !gotDPI: // APP0, JFIF
			if len(data) >= 12 && string(data[0:5]) == "JFIF\x00" {
				units := data[7]
				xDensity := float64(binary.BigEndian.Uint16(data[8:10]))
				yDensity := float64(binary.BigEndian.Uint16(data[10:12]))
				switch units {
				case 1: // dots per inch
					info.HorzDPI = normalizeDPI(xDensity)
					info.VertDPI = normalizeDPI(yDensity)
					gotDPI = true
				case 2: // dots per centimetre
					info.HorzDPI = normalizeDPI(xDensity * 2.54)
					info.VertDPI = normalizeDPI(yDensity * 2.54)
					gotDPI = true
				}
			}
		case marker == 0xE1 && !gotDPI: // APP1, EXIF
			if h, v, ok := exifResolution(data); ok {
				info.HorzDPI, info.VertDPI = normalizeDPI(h), normalizeDPI(v)
				gotDPI = true
			}
		case isSOF(marker) && !gotSize:
			// SOFn: precision(1) height(2) width(2) components(1)
			if len(data) >= 5 {
				info.Height = int(binary.BigEndian.Uint16(data[1:3]))
				info.Width = int(binary.BigEndian.Uint16(data[3:5]))
				gotSize = true
			}
		}
		off += 2 + segLen
	}

	if !gotSize {
		return Info{}, fmt.Errorf("imgmeta: JPEG has no frame header")
	}
	return info, nil
}

// isSOF reports whether a marker starts a frame.
//
// SOF0-SOF15 are 0xC0-0xCF except 0xC4 (Huffman tables), 0xC8 (JPEG extension)
// and 0xCC (arithmetic coding conditioning), which are not frame headers.
func isSOF(marker byte) bool {
	if marker < 0xC0 || marker > 0xCF {
		return false
	}
	switch marker {
	case 0xC4, 0xC8, 0xCC:
		return false
	}
	return true
}

// exifResolution reads XResolution and YResolution from an EXIF APP1 segment.
func exifResolution(data []byte) (h, v float64, ok bool) {
	if len(data) < 14 || string(data[0:6]) != "Exif\x00\x00" {
		return 0, 0, false
	}
	tiff := data[6:]
	if len(tiff) < 8 {
		return 0, 0, false
	}

	var bo binary.ByteOrder
	switch {
	case string(tiff[0:2]) == "II":
		bo = binary.LittleEndian
	case string(tiff[0:2]) == "MM":
		bo = binary.BigEndian
	default:
		return 0, 0, false
	}

	ifdOff := int(bo.Uint32(tiff[4:8]))
	if ifdOff+2 > len(tiff) {
		return 0, 0, false
	}
	count := int(bo.Uint16(tiff[ifdOff : ifdOff+2]))

	const (
		tagXResolution = 0x011A
		tagYResolution = 0x011B
		typeRational   = 5
	)

	readRational := func(off int) (float64, bool) {
		if off+8 > len(tiff) {
			return 0, false
		}
		num := bo.Uint32(tiff[off : off+4])
		den := bo.Uint32(tiff[off+4 : off+8])
		if den == 0 {
			return 0, false
		}
		return float64(num) / float64(den), true
	}

	for i := 0; i < count; i++ {
		entry := ifdOff + 2 + i*12
		if entry+12 > len(tiff) {
			break
		}
		tag := bo.Uint16(tiff[entry : entry+2])
		typ := bo.Uint16(tiff[entry+2 : entry+4])
		if typ != typeRational {
			continue
		}
		valueOff := int(bo.Uint32(tiff[entry+8 : entry+12]))

		switch tag {
		case tagXResolution:
			if r, good := readRational(valueOff); good {
				h, ok = r, true
			}
		case tagYResolution:
			if r, good := readRational(valueOff); good {
				v = r
			}
		}
	}
	if ok && v == 0 {
		v = h
	}
	return h, v, ok
}

// parseGIF reads the logical screen descriptor.
//
// GIF carries no resolution, so the default applies — which is also what Pillow
// reports, so python-pptx sees the same 72 dpi.
func parseGIF(blob []byte) (Info, error) {
	if len(blob) < 10 {
		return Info{}, fmt.Errorf("imgmeta: GIF header is truncated")
	}
	return Info{
		Format:  FormatGIF,
		Width:   int(binary.LittleEndian.Uint16(blob[6:8])),
		Height:  int(binary.LittleEndian.Uint16(blob[8:10])),
		HorzDPI: defaultDPI,
		VertDPI: defaultDPI,
	}, nil
}

// parseBMP reads the DIB header for size and pels-per-metre resolution.
func parseBMP(blob []byte) (Info, error) {
	if len(blob) < 26 {
		return Info{}, fmt.Errorf("imgmeta: BMP header is truncated")
	}
	info := Info{Format: FormatBMP, HorzDPI: defaultDPI, VertDPI: defaultDPI}

	dibSize := binary.LittleEndian.Uint32(blob[14:18])
	if dibSize < 40 {
		// BITMAPCOREHEADER: 16-bit dimensions, no resolution fields.
		info.Width = int(int16(binary.LittleEndian.Uint16(blob[18:20])))
		info.Height = int(int16(binary.LittleEndian.Uint16(blob[20:22])))
		return info, nil
	}

	info.Width = int(int32(binary.LittleEndian.Uint32(blob[18:22])))
	// Height is negative for a top-down bitmap; the magnitude is the size.
	h := int(int32(binary.LittleEndian.Uint32(blob[22:26])))
	if h < 0 {
		h = -h
	}
	info.Height = h

	if len(blob) >= 42 {
		xPPM := float64(int32(binary.LittleEndian.Uint32(blob[38:42])))
		if xPPM > 0 {
			info.HorzDPI = normalizeDPI(xPPM * 0.0254)
		}
	}
	if len(blob) >= 46 {
		yPPM := float64(int32(binary.LittleEndian.Uint32(blob[42:46])))
		if yPPM > 0 {
			info.VertDPI = normalizeDPI(yPPM * 0.0254)
		}
	}
	return info, nil
}

// parseTIFF reads the first IFD for size and resolution.
func parseTIFF(blob []byte) (Info, error) {
	// TIFF's default resolution is 1, NOT 72.
	//
	// Pillow's TiffImagePlugin reads XResolution and YResolution with a default
	// of 1 when the tags are absent, and reports that as the dpi. python-pptx
	// consumes Pillow's value and its int_dpi guard accepts 1 (the guard only
	// rejects values below 1), so a resolution-less TIFF genuinely yields 1 dpi
	// in python-pptx — which makes such an image enormous when placed at native
	// size. Surprising, but it is the reference behavior, and substituting 72
	// here would put every resolution-less TIFF at a different size than
	// python-pptx puts it.
	info := Info{Format: FormatTIFF, HorzDPI: 1, VertDPI: 1}
	if len(blob) < 8 {
		return Info{}, fmt.Errorf("imgmeta: TIFF header is truncated")
	}

	var bo binary.ByteOrder = binary.LittleEndian
	if string(blob[0:2]) == "MM" {
		bo = binary.BigEndian
	}

	ifdOff := int(bo.Uint32(blob[4:8]))
	if ifdOff+2 > len(blob) {
		return Info{}, fmt.Errorf("imgmeta: TIFF IFD offset is out of range")
	}
	count := int(bo.Uint16(blob[ifdOff : ifdOff+2]))

	const (
		tagImageWidth  = 0x0100
		tagImageLength = 0x0101
		tagXResolution = 0x011A
		tagYResolution = 0x011B
		tagResUnit     = 0x0128
	)
	resUnit := 2 // inches, the TIFF default

	var xRes, yRes float64
	for i := 0; i < count; i++ {
		entry := ifdOff + 2 + i*12
		if entry+12 > len(blob) {
			break
		}
		tag := bo.Uint16(blob[entry : entry+2])
		typ := bo.Uint16(blob[entry+2 : entry+4])
		valueField := blob[entry+8 : entry+12]

		readShortOrLong := func() int {
			if typ == 3 { // SHORT
				return int(bo.Uint16(valueField[0:2]))
			}
			return int(bo.Uint32(valueField)) // LONG
		}
		readRational := func() float64 {
			off := int(bo.Uint32(valueField))
			if off+8 > len(blob) {
				return 0
			}
			num := bo.Uint32(blob[off : off+4])
			den := bo.Uint32(blob[off+4 : off+8])
			if den == 0 {
				return 0
			}
			return float64(num) / float64(den)
		}

		switch tag {
		case tagImageWidth:
			info.Width = readShortOrLong()
		case tagImageLength:
			info.Height = readShortOrLong()
		case tagXResolution:
			xRes = readRational()
		case tagYResolution:
			yRes = readRational()
		case tagResUnit:
			resUnit = readShortOrLong()
		}
	}

	// Unit 3 is centimetres and needs converting. Unit 1 means "no absolute
	// unit" — the values are strictly an aspect ratio — but Pillow reports them
	// as dpi regardless, and python-pptx consumes whatever Pillow says. A TIFF
	// written with unit 1 and XResolution 1 therefore yields 1 dpi, not 72.
	// Matching Pillow here matters more than matching the TIFF spec.
	switch resUnit {
	case 3:
		if xRes > 0 {
			info.HorzDPI = normalizeDPI(xRes * 2.54)
		}
		if yRes > 0 {
			info.VertDPI = normalizeDPI(yRes * 2.54)
		}
	default:
		if xRes > 0 {
			info.HorzDPI = normalizeDPI(xRes)
		}
		if yRes > 0 {
			info.VertDPI = normalizeDPI(yRes)
		}
	}
	return info, nil
}

// parseWMF reads a placeable-metafile header.
//
// The header records a bounding box in twips-like metafile units together with
// the units per inch, which together give a pixel size at that resolution.
func parseWMF(blob []byte) (Info, error) {
	if len(blob) < 22 {
		return Info{}, fmt.Errorf("imgmeta: WMF header is truncated")
	}
	left := int(int16(binary.LittleEndian.Uint16(blob[6:8])))
	top := int(int16(binary.LittleEndian.Uint16(blob[8:10])))
	right := int(int16(binary.LittleEndian.Uint16(blob[10:12])))
	bottom := int(int16(binary.LittleEndian.Uint16(blob[12:14])))
	inch := int(binary.LittleEndian.Uint16(blob[14:16]))
	if inch == 0 {
		inch = 1440
	}

	widthUnits, heightUnits := right-left, bottom-top
	if widthUnits < 0 {
		widthUnits = -widthUnits
	}
	if heightUnits < 0 {
		heightUnits = -heightUnits
	}

	return Info{
		Format:  FormatWMF,
		Width:   widthUnits * defaultDPI / inch,
		Height:  heightUnits * defaultDPI / inch,
		HorzDPI: defaultDPI,
		VertDPI: defaultDPI,
	}, nil
}

// parseEMF reads the enhanced-metafile header, which records the frame in
// hundredths of a millimetre alongside the device size in pixels.
func parseEMF(blob []byte) (Info, error) {
	if len(blob) < 40 {
		return Info{}, fmt.Errorf("imgmeta: EMF header is truncated")
	}
	// rclBounds is the device-unit bounding box at bytes 8..24.
	left := int(int32(binary.LittleEndian.Uint32(blob[8:12])))
	top := int(int32(binary.LittleEndian.Uint32(blob[12:16])))
	right := int(int32(binary.LittleEndian.Uint32(blob[16:20])))
	bottom := int(int32(binary.LittleEndian.Uint32(blob[20:24])))

	return Info{
		Format:  FormatEMF,
		Width:   right - left + 1,
		Height:  bottom - top + 1,
		HorzDPI: defaultDPI,
		VertDPI: defaultDPI,
	}, nil
}

// Ext returns the canonical file extension for a format.
//
// Ported from Image.ext's ext_map. Note JPEG maps to "jpg" and that the map is
// the authority regardless of the filename the image was loaded from.
func (f Format) Ext() (string, error) {
	switch f {
	case FormatBMP:
		return "bmp", nil
	case FormatGIF:
		return "gif", nil
	case FormatJPEG:
		return "jpg", nil
	case FormatPNG:
		return "png", nil
	case FormatTIFF:
		return "tiff", nil
	case FormatWMF:
		return "wmf", nil
	case FormatEMF:
		return "emf", nil
	}
	return "", fmt.Errorf(
		"unsupported image format, expected one of: [BMP GIF JPEG PNG TIFF WMF], got '%s'",
		string(f))
}

// ContentType returns the MIME type for a format.
func (f Format) ContentType() (string, error) {
	switch f {
	case FormatBMP:
		return "image/bmp", nil
	case FormatGIF:
		return "image/gif", nil
	case FormatJPEG:
		return "image/jpeg", nil
	case FormatPNG:
		return "image/png", nil
	case FormatTIFF:
		return "image/tiff", nil
	case FormatWMF:
		return "image/x-wmf", nil
	case FormatEMF:
		return "image/x-emf", nil
	}
	return "", fmt.Errorf("unsupported image format '%s'", string(f))
}

// String returns the format name, matching Pillow's format strings so that
// diagnostics read the same as python-pptx's.
func (f Format) String() string { return strings.ToUpper(string(f)) }
