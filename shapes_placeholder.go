package pptx

import (
	"fmt"

	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/opc"
	"github.com/bigweeble/go-pptx/oxml"
	"github.com/bigweeble/go-pptx/util"
)

// Ported from the _InheritsDimensions mixin in pptx/shapes/placeholder.py.

// A placeholder usually carries no position or size of its own. The values a
// user sees come from the layout placeholder with the same idx, and where the
// layout is also silent, from the master placeholder of the corresponding type.
// In the template shipped with this library EVERY placeholder is silent and all
// four values come from the master, so a reader that stops at the element
// itself reports nothing at all for a freshly added slide.
//
// The chain is resolved on read rather than written into the slide, because
// writing it would turn an inherited value into an explicit one and break the
// link to the layout.

// masterPhTypeFor maps a layout placeholder's type to the master placeholder
// type it inherits from.
//
// Ported from LayoutPlaceholder._base_placeholder. Most content types fall back
// to the master's body placeholder, which is why a picture or chart placeholder
// inherits the body's geometry.
var masterPhTypeFor = map[string]string{
	"body":     "body",
	"chart":    "body",
	"clipArt":  "body",
	"ctrTitle": "title",
	"dgm":      "body", // ORG_CHART
	"dt":       "dt",
	"ftr":      "ftr",
	"media":    "body",
	"obj":      "body",
	"pic":      "body",
	"sldNum":   "sldNum",
	"subTitle": "body",
	"tbl":      "body",
	"title":    "title",
}

// phTypeOf returns a placeholder element's type, defaulting as the schema does.
//
// The `type` attribute is optional and defaults to "obj", so an absent one is
// an object placeholder rather than an unknown.
func phTypeOf(elm *oxml.BaseShapeElement) string {
	ph := elm.Ph()
	if ph == nil {
		return ""
	}
	if v, ok := ph.Element.Get("type"); ok {
		return v
	}
	return "obj"
}

// findPhByIdx returns the placeholder in tree with the given idx.
func findPhByIdx(tree *oxml.CT_GroupShape, idx int) *oxml.BaseShapeElement {
	for _, elm := range tree.IterPhElms() {
		e := &oxml.BaseShapeElement{Element: elm}
		if ph := e.Ph(); ph != nil && ph.Idx() == idx {
			return e
		}
	}
	return nil
}

// findPhByType returns the placeholder in tree with the given type.
func findPhByType(tree *oxml.CT_GroupShape, phType string) *oxml.BaseShapeElement {
	for _, elm := range tree.IterPhElms() {
		e := &oxml.BaseShapeElement{Element: elm}
		if phTypeOf(e) == phType {
			return e
		}
	}
	return nil
}

// lengthPicker reads one of the four geometry values off an element.
type lengthPicker func(*oxml.BaseShapeElement) *util.Length

// basePlaceholderOfLayoutPh returns the master placeholder a layout placeholder
// inherits from.
func basePlaceholderOfLayoutPh(layout *SlideLayout, layoutPh *oxml.BaseShapeElement) *oxml.BaseShapeElement {
	master, err := layout.SlideMaster()
	if err != nil {
		return nil
	}
	masterType, ok := masterPhTypeFor[phTypeOf(layoutPh)]
	if !ok {
		return nil
	}
	return findPhByType(master.element.SpTree(), masterType)
}

// inheritedLength walks the inheritance chain for one geometry value.
//
// slidePart is the part of the slide the placeholder is on, or nil when the
// placeholder is itself on a layout, in which case ownLayout says which.
func inheritedLength(elm *oxml.BaseShapeElement, slidePart *SlidePart, ownLayout *SlideLayout, pick lengthPicker) *util.Length {
	ph := elm.Ph()
	if ph == nil {
		return nil
	}

	// A placeholder on a layout inherits straight from the master.
	if ownLayout != nil {
		if masterPh := basePlaceholderOfLayoutPh(ownLayout, elm); masterPh != nil {
			return pick(masterPh)
		}
		return nil
	}

	if slidePart == nil {
		return nil
	}
	layout, err := slidePart.SlideLayout()
	if err != nil {
		return nil
	}
	layoutPh := findPhByIdx(layout.element.SpTree(), ph.Idx())
	if layoutPh == nil {
		return nil
	}
	if v := pick(layoutPh); v != nil {
		return v
	}
	// The layout is silent too, so continue to the master.
	if masterPh := basePlaceholderOfLayoutPh(layout, layoutPh); masterPh != nil {
		return pick(masterPh)
	}
	return nil
}

// effectiveLength returns a shape's own value, falling back to the inherited
// one when it has none.
func effectiveLength(elm *oxml.BaseShapeElement, slidePart *SlidePart, ownLayout *SlideLayout, pick lengthPicker) *util.Length {
	if v := pick(elm); v != nil {
		return v
	}
	return inheritedLength(elm, slidePart, ownLayout, pick)
}

// The four pickers, named so the accessors below read as their own definition.
var (
	pickX  lengthPicker = func(e *oxml.BaseShapeElement) *util.Length { return e.X() }
	pickY  lengthPicker = func(e *oxml.BaseShapeElement) *util.Length { return e.Y() }
	pickCX lengthPicker = func(e *oxml.BaseShapeElement) *util.Length { return e.CX() }
	pickCY lengthPicker = func(e *oxml.BaseShapeElement) *util.Length { return e.CY() }
)

// Inserting content into a placeholder, ported from ChartPlaceholder,
// PicturePlaceholder and TablePlaceholder.
//
// The placeholder element is REPLACED rather than filled: a `p:sp` cannot hold
// a picture or a graphic frame, so the new element takes its position in the
// shape tree and inherits its identity by taking over its `p:ph`. That is what
// keeps the result a placeholder — losing the `p:ph` would turn it into an
// ordinary shape that no longer follows the layout.

// phGeometry returns the placeholder's effective position and size.
//
// The values are usually inherited rather than explicit, which is why this is
// resolved through the layout and master rather than read off the element.
func (s *Shape_) phGeometry() (x, y, cx, cy util.Length, ok bool) {
	l, t, w, h := s.Left(), s.Top(), s.Width(), s.Height()
	if l == nil || t == nil || w == nil || h == nil {
		return 0, 0, 0, 0, false
	}
	return *l, *t, *w, *h, true
}

// replacePlaceholderWith substitutes element for this placeholder in the shape
// tree, moving the `p:ph` across so the replacement remains a placeholder.
func (s *Shape_) replacePlaceholderWith(element *oxml.Element) error {
	ph := s.element.Ph()
	if ph == nil {
		return &exc.ValueError{Msg: "shape is not a placeholder"}
	}
	parent := s.element.Parent
	if parent == nil {
		return &exc.InvalidXmlError{Msg: "placeholder has no parent shape tree"}
	}

	newElm := &oxml.BaseShapeElement{Element: element}
	nvPr := newElm.NvXxPr().GetOrAdd("p:nvPr")
	nvPr.Append(ph.Element)

	s.element.AddPrevious(element)
	parent.Remove(s.element.Element)
	return nil
}

// requirePlaceholder checks the shape is a placeholder of one of the given
// types, so that inserting content into the wrong one fails loudly.
func (s *Shape_) requirePlaceholder(what string, types ...string) error {
	// The replacement is built from XML that includes the shape's name.
	if err := oxml.CheckXMLText(s.Name()); err != nil {
		return &exc.ValueError{Msg: fmt.Sprintf("placeholder name %q: %v", s.Name(), err)}
	}
	if !s.IsPlaceholder() {
		return &exc.ValueError{Msg: "shape is not a placeholder, cannot insert " + what}
	}
	got := phTypeOf(s.base())
	for _, want := range types {
		if got == want {
			return nil
		}
	}
	return &exc.ValueError{Msg: fmt.Sprintf(
		"cannot insert %s into a %q placeholder, expected one of %v", what, got, types)}
}

// InsertPicture fills a picture placeholder with an image, cropped to fill it.
//
// The placeholder is replaced by the resulting picture, so the Shape_ it was
// reached through must not be used afterwards.
func (s *Shape_) InsertPicture(imagePath string) (*Picture, error) {
	image, err := ImageFromFile(imagePath)
	if err != nil {
		return nil, err
	}
	return s.insertPicture(image)
}

// InsertPictureFromBytes fills a picture placeholder with an in-memory image.
func (s *Shape_) InsertPictureFromBytes(blob []byte, filename string) (*Picture, error) {
	image, err := ImageFromBlob(blob, filename)
	if err != nil {
		return nil, err
	}
	return s.insertPicture(image)
}

func (s *Shape_) insertPicture(image *Image) (*Picture, error) {
	// "pic" is the picture placeholder type; "obj" and "body" placeholders
	// accept a picture too, which is how a content placeholder works.
	if err := s.requirePlaceholder("a picture", "pic", "obj", "body"); err != nil {
		return nil, err
	}
	if s.part == nil {
		return nil, &exc.ValueError{Msg: "pictures can only be inserted on a slide"}
	}

	imagePart, err := s.part.pkg.getOrAddImagePart(image)
	if err != nil {
		return nil, err
	}
	rID := s.part.part.RelateTo(imagePart.Part(), opc.RT_IMAGE)

	// The new `p:pic` deliberately carries NO transform, so it keeps
	// inheriting its extents from the layout placeholder rather than freezing
	// them at whatever they resolve to today.
	pic := oxml.NewPlaceholderPic(s.ShapeID(), s.Name(), imagePart.Desc(), rID)

	if _, _, cx, cy, ok := s.phGeometry(); ok {
		w, h := image.Size()
		l, t, r, b := fillCropping(w, h, cx, cy)
		pic.Crop(l, t, r, b)
	}

	if err := s.replacePlaceholderWith(pic.Element); err != nil {
		return nil, err
	}
	return &Picture{baseShape: baseShape{
		element: &oxml.BaseShapeElement{Element: pic.Element}, part: s.part,
	}}, nil
}

// fillCropping returns the crop insets that make an image of the given pixel
// size exactly fill a view of the given size with its aspect ratio preserved.
//
// Each value is a fraction of 1.0. Only one axis is ever cropped: whichever
// dimension is proportionally too large is trimmed equally at both ends, so the
// image stays centred.
func fillCropping(imageW, imageH int, viewCX, viewCY util.Length) (left, top, right, bottom float64) {
	if imageW <= 0 || imageH <= 0 || viewCX <= 0 || viewCY <= 0 {
		return 0, 0, 0, 0
	}
	arView := float64(viewCX) / float64(viewCY)
	arImage := float64(imageW) / float64(imageH)

	switch {
	case arView < arImage: // the image is too wide
		crop := (1.0 - (arView / arImage)) / 2.0
		return crop, 0, crop, 0
	case arView > arImage: // the image is too tall
		crop := (1.0 - (arImage / arView)) / 2.0
		return 0, crop, 0, crop
	}
	return 0, 0, 0, 0
}

// placeholderTableRowHeight is the per-row height a table inserted into a
// placeholder gets, taken from the reference's own constant.
const placeholderTableRowHeight = util.Length(370840)

// InsertTable fills a table placeholder with an empty table.
//
// The table takes the placeholder's position and width; its height is
// proportional to the row count rather than the placeholder's, which is what
// the reference does and what keeps rows a sensible height.
//
// The returned frame CONTAINS the table; reach it with Table().
func (s *Shape_) InsertTable(rows, cols int) (*GraphicFrame, error) {
	if err := s.requirePlaceholder("a table", "tbl", "obj", "body"); err != nil {
		return nil, err
	}
	if rows < 1 || cols < 1 {
		return nil, &exc.ValueError{Msg: fmt.Sprintf(
			"table must have at least one row and column, got %dx%d", rows, cols)}
	}
	x, y, cx, _, ok := s.phGeometry()
	if !ok {
		return nil, &exc.ValueError{Msg: "placeholder has no resolvable position and size"}
	}

	cy := util.Length(rows) * placeholderTableRowHeight
	frame := oxml.NewGraphicFrameWithTable(s.ShapeID(), s.Name(), rows, cols, x, y, cx, cy)
	if err := s.replacePlaceholderWith(frame.Element); err != nil {
		return nil, err
	}
	return &GraphicFrame{baseShape: baseShape{
		element: &oxml.BaseShapeElement{Element: frame.Element}, part: s.part,
	}}, nil
}

// InsertChart fills a chart placeholder with a chart of the given type.
//
// The returned frame CONTAINS the chart; reach it with Chart().
func (s *Shape_) InsertChart(chartType enum.XL_CHART_TYPE, data *ChartData) (*GraphicFrame, error) {
	if err := s.requirePlaceholder("a chart", "chart", "obj", "body"); err != nil {
		return nil, err
	}
	if s.part == nil {
		return nil, &exc.ValueError{Msg: "charts can only be inserted on a slide"}
	}
	if !SupportedChartType(chartType) {
		return nil, &exc.NotImplementedError{Msg: fmt.Sprintf(
			"chart type %v is not supported", chartType)}
	}
	x, y, cx, cy, ok := s.phGeometry()
	if !ok {
		return nil, &exc.ValueError{Msg: "placeholder has no resolvable position and size"}
	}

	chartPart, err := newChartPart(s.part.pkg, chartType, data)
	if err != nil {
		return nil, err
	}
	rID := s.part.part.RelateTo(chartPart.Part(), opc.RT_CHART)

	frame := oxml.NewGraphicFrameWithChart(s.ShapeID(), s.Name(), rID, x, y, cx, cy)
	if err := s.replacePlaceholderWith(frame.Element); err != nil {
		return nil, err
	}
	return &GraphicFrame{baseShape: baseShape{
		element: &oxml.BaseShapeElement{Element: frame.Element}, part: s.part,
	}}, nil
}
