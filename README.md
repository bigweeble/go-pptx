# go-pptx

Create, read and update PowerPoint 2007+ (`.pptx`) files from Go.

A port of [python-pptx](https://github.com/scanny/python-pptx) that keeps its
object model and method names, so code and documentation translate directly
between the two.

This is an unofficial port, not affiliated with or endorsed by the python-pptx
project. The API is pre-1.0 and may still change.

## Install

```
go get github.com/bigweeble/go-pptx
```

Requires Go 1.25 or later.

**Two dependencies, both `golang.org/x`.** lxml, XlsxWriter and Pillow's image
handling are reimplemented against the standard library; text measurement uses
`golang.org/x/image/font/sfnt`, with `golang.org/x/text` arriving behind it. A
test holds the module to that allow-list, so a third dependency has to be a
decision rather than an accident.

## Quick start

```go
package main

import (
    "log"

    pptx "github.com/bigweeble/go-pptx"
    "github.com/bigweeble/go-pptx/util"
)

func main() {
    prs, err := pptx.New()
    if err != nil {
        log.Fatal(err)
    }

    layouts, _ := prs.SlideLayouts()
    titleLayout, _ := layouts.At(0)
    slide, _ := prs.Slides().Add(titleLayout)

    slide.Shapes().Title().(*pptx.Shape_).SetText("Hello, World!")

    box := slide.Shapes().AddTextbox(
        util.Inches(1), util.Inches(3), util.Inches(6), util.Inches(1))
    box.SetText("Built with go-pptx")
    box.TextFrame().Paragraphs().At(0).Runs().At(0).Font().SetBold(true)

    if err := prs.Save("hello.pptx"); err != nil {
        log.Fatal(err)
    }
}
```

[`examples/hello`](examples/hello/main.go) is a longer example with shapes, a
table, a chart and speaker notes. Run it with `go run ./examples/hello`.
[`examples/report`](examples/report/main.go) builds a styled widescreen report.

## What it does

| Area | Support |
|---|---|
| Packages | Open, modify and save `.pptx`, from a path or from memory; content the library does not model is kept |
| Slides | Add from any layout, with placeholder inheritance; solid, gradient and patterned backgrounds |
| Layouts & masters | Read layouts, masters and their placeholders |
| Shapes | Text boxes, 182 auto shapes, groups, connectors, freeform |
| Text | Frames, paragraphs, runs, fonts, alignment, line and paragraph spacing, margins, anchoring |
| Formatting | Solid / gradient / patterned / background fills, theme colours, lines |
| Pictures | PNG, JPEG, GIF, BMP, TIFF, WMF, EMF; aspect-ratio scaling; cropping, also to a shape; borders; reading the image back |
| Tables | Rows, columns, cells, merging and splitting, per-cell formatting |
| Charts | Bar, column, line, pie, doughnut, area, radar, XY, bubble; XY and bubble take explicit (x, y) and (x, y, size) points |
| Chart formatting | Axes, gridlines, tick marks and labels, scale bounds, plots, data labels, markers, series and per-point formatting, legend placement, chart style |
| Placeholders | Inherited geometry resolved through layout and master; insert pictures, tables and charts |
| Effects | Shadow inheritance on shapes and groups |
| Adjustments | Auto-shape adjustment handles |
| Notes | Notes slides, created on demand |
| Metadata | Core document properties |
| Links | Hyperlinks on shapes, pictures, connectors and runs; click actions; connectors attached to shapes |
| OLE objects | Embed Word, PowerPoint, Excel or arbitrary files as icons |
| Media | Movie shapes with poster frame and play controls |
| Autofit | Shrink text to fit a shape, measured from real font metrics |

## Correspondence with python-pptx

The mapping is mechanical, so a python-pptx example is usually a
search-and-replace away:

| python-pptx | go-pptx |
|---|---|
| `Presentation()` | `pptx.New()` |
| `Presentation("f.pptx")` | `pptx.Open("f.pptx")` |
| `shape.left` / `shape.left = x` | `shape.Left()` / `shape.SetLeft(x)` |
| `for shape in slide.shapes:` | `for shape := range slide.Shapes().All()` |
| `len(shapes)`, `shapes[0]` | `shapes.Len()`, `shapes.At(0)` |
| `MSO_SHAPE.ROUNDED_RECTANGLE` | `enum.MSO_SHAPE_ROUNDED_RECTANGLE` |
| `Inches(1.5)`, `Pt(18)` | `util.Inches(1.5)`, `util.Pt(18)` |

Two things differ by necessity:

**Optional values are pointers.** A property python-pptx returns as `None` when
inherited — a placeholder's position, say — returns `*util.Length` here, and
`nil` means the same thing.

**Errors are returned where python-pptx raises recoverably** — file I/O, image
loading, chart creation, key-style lookups. Pure XML mutations (`SetLeft`,
`SetText`, `AddParagraph`) return nothing, as in Python. Corrupt XML panics with
a typed value from the `exc` package.

Those setters accept any string, so text XML cannot hold, such as invalid UTF-8,
is reported by `Save`, which returns an error and leaves an existing file alone.

Because Go has one package where Python has several modules, `Shape` is the
interface and `Shape_` the concrete `p:sp` type; and the chart-authoring
`Category`/`Categories` classes are `ChartDataCategory`/`ChartDataCategories`,
leaving the unprefixed names to the chart-reading types.

## Untrusted files

A small `.pptx` can unpack to gigabytes, so the reader limits a package's total
expanded size (256 MB), its XML (8 MB a part, 32 MB in all) and its XML node
count (2 million). A file over a limit is refused with an error matching
`opc.ErrPackageTooLarge`. Change the limits with `opc.SetLimits`, which applies to
the whole process.

Corrupt XML can panic, as described above, so recover from panics when handling
files you do not control.

## How it is verified

Correctness is measured against python-pptx rather than asserted:

- **Round-trip fidelity.** Opening and saving the bundled template gives the same
  parts, with the same bytes once decompressed, as python-pptx doing the same.
  That is not the same as leaving the input file unchanged: like python-pptx,
  go-pptx rewrites the XML as it saves.
- **Behavioural parity.** Files go-pptx writes are opened by python-pptx, which
  reads back positions, sizes, colours, text, table contents, chart series and
  metadata for comparison.
- **Library parity.** Image headers are compared against Pillow, the embedded
  chart workbook against openpyxl, text measurement against Pillow's `getbbox`,
  fitted font sizes against python-pptx's own `TextFitter`, and all 713 enum
  members against the real enum classes.

Tests needing Python skip cleanly when it is absent, so `go test ./...` works
without it. To run them:

```
make venv    # clones python-pptx and installs it in .reference/venv
go test ./...
```

## Performance

Building 200 decks of 20 slides, 8 at a time, takes 0.54 s and 87 MB here, against
1.27 s and 534 MB for python-pptx in 8 processes on the same machine. Opening and
saving a deck is only about 1.2x faster, and a 500-slide deck uses slightly more
memory. [benchmarks](benchmarks/README.md) has every result and how to run them.

## Notes on two implementation choices

**Text measurement.** python-pptx sizes text by rasterizing it with Pillow and
taking the pixel bounding box. go-pptx composes the same bounding box from
`golang.org/x/image/font/sfnt`, matching the details that turned out to matter —
Pillow's default layout engine does not kern, and it quantizes each advance to
a whole pixel.

One gap cannot be closed: Pillow runs the font's TrueType hinting bytecode
before measuring, and sfnt does not interpret it, so an ink box comes out up to
two pixels taller. `fit_text` picks the same point size as python-pptx on about
94% of realistic cases and a point smaller on the rest — never larger, which is
the direction that would overflow the shape. Both the measurement and the
chosen size are checked against python-pptx and Pillow directly.

**Image metadata.** Go's `image.DecodeConfig` gives format and pixel size but
not DPI, which is exactly what native-size calculation needs — so headers are
parsed directly. That also covers BMP, TIFF, WMF and EMF, which the standard
library does not decode.

## Not implemented

Chart support covers the types python-pptx itself can create; 3-D variants and
stock charts are rejected with a clear error rather than producing a broken
file. Audio media shapes are not supported (video is).

A chart's plot list cannot be added to; python-pptx cannot either.

## Differences from python-pptx

Some python-pptx 1.0.2 bugs are fixed here rather than reproduced, so output can
differ. [docs/differences.md](docs/differences.md) lists each case, and
[docs/design.md](docs/design.md) explains how the port is built.

## Licence

MIT. python-pptx is MIT licensed (Copyright © 2013 Steve Canny); this port
carries that notice alongside its own, and the bundled templates are
redistributed under the same terms.
