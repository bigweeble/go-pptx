package pptx

import (
	"strings"

	"fmt"
	"strconv"

	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/opc"
	"github.com/bigweeble/go-pptx/oxml"
	"github.com/bigweeble/go-pptx/util"
)

// Ported from pptx/shapes/connector.py and pptx/action.py.

// AddConnector appends a connector running between two points.
//
// Position is stored as a bounding box plus flip flags, because the schema
// forbids a negative extent: an end point above or left of the start flips the
// box rather than inverting it.
func (s *baseGroupShapes) AddConnector(connectorType enum.MSO_CONNECTOR, beginX, beginY, endX, endY util.Length) (*Connector, error) {
	prst, err := connectorType.ToXML()
	if err != nil {
		return nil, err
	}

	x, cx, flipH := spanOf(beginX, endX)
	y, cy, flipV := spanOf(beginY, endY)

	id := s.nextShapeID()
	cxnSp := s.spTree.AddCxnSp(id, nextName("Connector", id), prst,
		x, y, cx, cy, flipH, flipV)
	s.spTree.RecalculateExtents()

	return &Connector{baseShape: baseShape{
		element: &oxml.BaseShapeElement{Element: cxnSp.Element}, part: s.part,
	}}, nil
}

// spanOf converts a begin/end pair into an origin, extent and flip flag.
func spanOf(begin, end util.Length) (origin, extent util.Length, flip bool) {
	if end < begin {
		return end, begin - end, true
	}
	return begin, end - begin, false
}

// BeginX is the connector's starting x coordinate.
func (c *Connector) BeginX() util.Length {
	left, width := c.spanX()
	if c.flipH() {
		return left + width
	}
	return left
}

// BeginY is the connector's starting y coordinate.
func (c *Connector) BeginY() util.Length {
	top, height := c.spanY()
	if c.flipV() {
		return top + height
	}
	return top
}

// EndX is the connector's ending x coordinate.
func (c *Connector) EndX() util.Length {
	left, width := c.spanX()
	if c.flipH() {
		return left
	}
	return left + width
}

// EndY is the connector's ending y coordinate.
func (c *Connector) EndY() util.Length {
	top, height := c.spanY()
	if c.flipV() {
		return top
	}
	return top + height
}

func (c *Connector) spanX() (util.Length, util.Length) {
	left, width := util.Length(0), util.Length(0)
	if v := c.element.X(); v != nil {
		left = *v
	}
	if v := c.element.CX(); v != nil {
		width = *v
	}
	return left, width
}

func (c *Connector) spanY() (util.Length, util.Length) {
	top, height := util.Length(0), util.Length(0)
	if v := c.element.Y(); v != nil {
		top = *v
	}
	if v := c.element.CY(); v != nil {
		height = *v
	}
	return top, height
}

func (c *Connector) flipH() bool { return c.element.FlipH() }
func (c *Connector) flipV() bool { return c.element.FlipV() }

// Line returns the connector's line format, which is how its colour and width
// are set.
func (c *Connector) Line() *LineFormat {
	return &LineFormat{spPr: &oxml.CT_ShapeProperties{
		Element: c.element.MustFind("p:spPr"),
	}}
}

// Hyperlink provides access to a shape's or run's click action.
type Hyperlink struct {
	// hlinkClick is the a:hlinkClick element, created on demand.
	getOrAdd func() *oxml.Element
	find     func() *oxml.Element
	remove   func()
	part     *SlidePart
}

// Address returns the hyperlink's target URL, "" when there is none.
func (h *Hyperlink) Address() string {
	el := h.find()
	if el == nil || h.part == nil {
		return ""
	}
	rID := oxml.AsHyperlink(el).RID()
	if rID == "" {
		return ""
	}
	ref, err := h.part.part.TargetRef(rID)
	if err != nil {
		return ""
	}
	return ref
}

// SetAddress points the hyperlink at a URL. An empty string removes it.
func (h *Hyperlink) SetAddress(url string) error {
	if h.part == nil {
		return &exc.ValueError{Msg: "hyperlinks can only be set on a slide"}
	}
	if url == "" {
		h.clear()
		return nil
	}
	h.release()
	// An external hyperlink is a relationship, not an attribute value: the URL
	// lives in the slide's .rels and the element carries only the rId.
	rID := h.part.part.RelateToExternal(url, opc.RT_HYPERLINK)
	el := oxml.AsHyperlink(h.getOrAdd())
	el.SetRID(rID)
	el.DelAttr("action") // it would still be a slide jump, or whatever it was
	return nil
}

// rID is the relationship the click action uses, "" when there is none.
func (h *Hyperlink) rID() string {
	if el := h.find(); el != nil {
		return oxml.AsHyperlink(el).RID()
	}
	return ""
}

// clear removes the click action, whatever kind it is.
func (h *Hyperlink) clear() {
	h.release()
	h.remove()
}

// release detaches the click action from its target, keeping the element.
func (h *Hyperlink) release() {
	old := h.rID()
	if old == "" {
		return
	}
	oxml.AsHyperlink(h.find()).DelAttr("r:id")
	h.dropUnused(old)
}

// dropUnused removes a relationship nothing on the slide refers to any longer,
// so a removed link's address does not stay in the file.
func (h *Hyperlink) dropUnused(rID string) {
	for _, attr := range []string{"//@r:id", "//@r:embed", "//@r:link"} {
		for _, used := range h.part.part.Element.XPathStrings(attr) {
			if used == rID {
				return
			}
		}
	}
	h.part.part.Rels.Pop(rID)
}

// Hyperlink returns the shape's click hyperlink.
func (s *Shape_) Hyperlink() *Hyperlink { return shapeHyperlink(s.element.CNvPr(), s.part) }

// Hyperlink returns the shape's click hyperlink.
func (s *baseShape) Hyperlink() *Hyperlink { return shapeHyperlink(s.element.CNvPr(), s.part) }

func shapeHyperlink(cNvPr *oxml.CT_NonVisualDrawingProps, part *SlidePart) *Hyperlink {
	return &Hyperlink{
		getOrAdd: func() *oxml.Element { return cNvPr.GetOrAddHlinkClick() },
		find:     func() *oxml.Element { return cNvPr.HlinkClick() },
		remove:   func() { cNvPr.RemoveAll("a:hlinkClick") },
		part:     part,
	}
}

// Hyperlink returns the run's click hyperlink.
func (r *Run) Hyperlink() *Hyperlink {
	rPr := r.element.GetOrAddRPr()
	return &Hyperlink{
		getOrAdd: func() *oxml.Element { return rPr.GetOrAddHlinkClick() },
		find:     func() *oxml.Element { return rPr.HlinkClick() },
		remove:   func() { rPr.RemoveHlinkClick() },
		part:     r.part,
	}
}

// ClickAction describes what happens when a shape is clicked during a show.
type ClickAction struct{ h *Hyperlink }

// ClickAction returns the shape's click action.
func (s *Shape_) ClickAction() *ClickAction { return &ClickAction{h: s.Hyperlink()} }

// ClickAction returns the shape's click action. Setting one on a movie replaces
// the action that plays it when clicked.
//
// A group has none, as in python-pptx; set it on the shapes inside.
func (s *baseShape) ClickAction() *ClickAction { return &ClickAction{h: s.Hyperlink()} }

// Hyperlink gives the address the click opens, when it is a web or file link.
func (a *ClickAction) Hyperlink() *Hyperlink { return a.h }

// ActionType reports the kind of click action configured.
//
// Ported from ActionSetting.action, which reads the ppaction:// URL scheme in
// the element's action attribute; a plain hyperlink has no action attribute.
func (a *ClickAction) ActionType() enum.PP_ACTION {
	el := a.h.find()
	if el == nil {
		return enum.PP_ACTION_TYPE_NONE
	}
	link := oxml.AsHyperlink(el)
	action := link.Action()

	if action == "" {
		if link.RID() != "" {
			return enum.PP_ACTION_TYPE_HYPERLINK
		}
		return enum.PP_ACTION_TYPE_NONE
	}

	// The scheme is "ppaction://<verb>?<query>".
	verb, query, _ := strings.Cut(strings.TrimPrefix(action, "ppaction://"), "?")
	switch verb {
	case "hlinksldjump":
		return enum.PP_ACTION_TYPE_NAMED_SLIDE
	case "hlinkshowjump":
		return showJump(query)
	case "hlinkfile":
		return enum.PP_ACTION_TYPE_OPEN_FILE
	case "hlinkpres":
		return enum.PP_ACTION_TYPE_PLAY
	case "macro":
		return enum.PP_ACTION_TYPE_RUN_MACRO
	case "program":
		return enum.PP_ACTION_TYPE_RUN_PROGRAM
	case "customshow":
		return enum.PP_ACTION_TYPE_NAMED_SLIDE_SHOW
	case "ole":
		return enum.PP_ACTION_TYPE_OLE_VERB
	}
	return enum.PP_ACTION_TYPE_NONE // such as "media", which plays a movie
}

// showJump distinguishes the show-jump variants, which differ only by their
// query string.
func showJump(query string) enum.PP_ACTION {
	for _, field := range strings.Split(query, "&") {
		switch field {
		case "jump=firstslide":
			return enum.PP_ACTION_TYPE_FIRST_SLIDE
		case "jump=lastslide":
			return enum.PP_ACTION_TYPE_LAST_SLIDE
		case "jump=lastslideviewed":
			return enum.PP_ACTION_TYPE_LAST_SLIDE_VIEWED
		case "jump=nextslide":
			return enum.PP_ACTION_TYPE_NEXT_SLIDE
		case "jump=previousslide":
			return enum.PP_ACTION_TYPE_PREVIOUS_SLIDE
		case "jump=endshow":
			return enum.PP_ACTION_TYPE_END_SHOW
		}
	}
	return enum.PP_ACTION_TYPE_NONE
}

// TargetSlide returns the slide a click jumps to, or nil when it does not jump
// to one.
//
// It covers a particular slide and the first, last, next and previous slide,
// and is an error when there is no next or previous one. The last slide viewed
// depends on the show, so for that it is nil.
func (a *ClickAction) TargetSlide() (*Slide, error) {
	action := a.ActionType()
	switch action {
	case enum.PP_ACTION_TYPE_NAMED_SLIDE, enum.PP_ACTION_TYPE_FIRST_SLIDE, enum.PP_ACTION_TYPE_LAST_SLIDE,
		enum.PP_ACTION_TYPE_NEXT_SLIDE, enum.PP_ACTION_TYPE_PREVIOUS_SLIDE:
	default:
		return nil, nil
	}
	if a.h.part == nil {
		return nil, &exc.ValueError{Msg: "shape is not on a slide"}
	}
	if action == enum.PP_ACTION_TYPE_NAMED_SLIDE {
		part, err := a.h.part.part.RelatedPart(a.h.rID())
		if err != nil {
			return nil, err
		}
		if part.Element == nil || part.Element.Tag != "p:sld" {
			return nil, &exc.ValueError{Msg: "the click action's target is not a slide"}
		}
		return (&SlidePart{part: part, pkg: a.h.part.pkg}).Slide(), nil
	}

	slides := a.h.part.pkg.PresentationPart().Presentation().Slides()
	i, err := slides.Index(a.h.part.Slide())
	if err != nil {
		return nil, err
	}
	switch action {
	case enum.PP_ACTION_TYPE_FIRST_SLIDE:
		i = 0
	case enum.PP_ACTION_TYPE_LAST_SLIDE:
		i = slides.Len() - 1
	case enum.PP_ACTION_TYPE_NEXT_SLIDE:
		i++
	case enum.PP_ACTION_TYPE_PREVIOUS_SLIDE:
		i--
	}
	if i < 0 || i >= slides.Len() {
		return nil, &exc.ValueError{Msg: "there is no slide in that direction"}
	}
	return slides.At(i), nil
}

// SetTargetSlide makes clicking the shape jump to a slide in this presentation.
// A nil target removes the click action, whatever kind it is.
func (a *ClickAction) SetTargetSlide(target *Slide) error {
	if a.h.part == nil {
		return &exc.ValueError{Msg: "click actions can only be set on a slide"}
	}
	if target == nil {
		a.h.clear()
		return nil
	}
	if target.part.pkg != a.h.part.pkg {
		return &exc.ValueError{Msg: "target slide is in another presentation"}
	}
	a.h.release()
	rID := a.h.part.part.RelateTo(target.part.part, opc.RT_SLIDE)
	el := oxml.AsHyperlink(a.h.getOrAdd())
	el.SetRID(rID)
	el.SetAction("ppaction://hlinksldjump")
	return nil
}

// SetHyperlink makes clicking the shape open a URL.
func (a *ClickAction) SetHyperlink(url string) error { return a.h.SetAddress(url) }

// Moving a connector's endpoints, ported from the begin_x/begin_y/end_x/end_y
// setters in pptx/shapes/connector.py.
//
// A connector has no endpoint coordinates of its own. It has a bounding box and
// two flip flags, and its line runs between two opposite corners of that box:
// from (x, y) to (x+cx, y+cy) normally, and from the other pair of corners when
// flipped. Moving one endpoint therefore means adjusting the box and possibly
// flipping it, keeping cx and cy non-negative — a negative extent is invalid and
// PowerPoint rejects the file.
//
// The four setters in the reference are two mirror-image pairs. Which corner is
// being moved is what actually varies, so that is the parameter here rather
// than writing the same arithmetic out four times.

// moveEndpoint moves one endpoint of a connector along one axis.
//
// pos and size are the box's origin and extent on that axis, flip its flag for
// that axis, and movingStart says whether the endpoint being moved is the
// connector's begin point. It returns the new origin, extent and flag.
func moveEndpoint(pos, size util.Length, flip bool, newVal util.Length, movingStart bool) (util.Length, util.Length, bool) {
	// The endpoint being moved sits at pos+size when the flip flag puts it
	// there; otherwise it sits at pos and the far corner is anchored.
	atFar := movingStart == flip

	if atFar {
		old := pos + size
		d := absLength(newVal - old)
		switch {
		case newVal >= old:
			return pos, size + d, flip
		case d <= size:
			return pos, size - d, flip
		default:
			// The endpoint has crossed the anchored one, so the box turns
			// inside out and the flag records the new direction.
			return newVal, d - size, !flip
		}
	}

	d := absLength(newVal - pos)
	switch {
	case newVal <= pos:
		return newVal, size + d, flip
	case d <= size:
		return newVal, size - d, flip
	default:
		return pos + size, d - size, !flip
	}
}

// absLength returns the absolute value of a length.
func absLength(v util.Length) util.Length {
	if v < 0 {
		return -v
	}
	return v
}

// boxX returns the connector's horizontal origin and extent.
func (c *Connector) boxX() (util.Length, util.Length) {
	x, cx := c.spanX()
	return x, cx
}

// boxY returns the connector's vertical origin and extent.
func (c *Connector) boxY() (util.Length, util.Length) {
	y, cy := c.spanY()
	return y, cy
}

// setBoxX writes the horizontal origin, extent and flip.
func (c *Connector) setBoxX(x, cx util.Length, flip bool) {
	c.element.SetX(x)
	c.element.SetCX(cx)
	c.element.SetFlipH(flip)
}

// setBoxY writes the vertical origin, extent and flip.
func (c *Connector) setBoxY(y, cy util.Length, flip bool) {
	c.element.SetY(y)
	c.element.SetCY(cy)
	c.element.SetFlipV(flip)
}

// SetBeginX moves the connector's begin point horizontally.
func (c *Connector) SetBeginX(v util.Length) {
	x, cx := c.boxX()
	c.setBoxX(moveEndpoint(x, cx, c.flipH(), v, true))
}

// SetBeginY moves the connector's begin point vertically.
func (c *Connector) SetBeginY(v util.Length) {
	y, cy := c.boxY()
	c.setBoxY(moveEndpoint(y, cy, c.flipV(), v, true))
}

// SetEndX moves the connector's end point horizontally.
func (c *Connector) SetEndX(v util.Length) {
	x, cx := c.boxX()
	c.setBoxX(moveEndpoint(x, cx, c.flipH(), v, false))
}

// SetEndY moves the connector's end point vertically.
func (c *Connector) SetEndY(v util.Length) {
	y, cy := c.boxY()
	c.setBoxY(moveEndpoint(y, cy, c.flipV(), v, false))
}

// connectionPoint returns the coordinates of one of a shape's connection
// points.
//
// Point 0 is top centre and numbering proceeds counter-clockwise, which is the
// convention for built-in shapes. An index outside 0..3 is an error rather than
// a guess: writing one PowerPoint cannot resolve makes the file fail to load.
func connectionPoint(shape Shape, idx int) (x, y util.Length, err error) {
	l, t, w, h := shape.Left(), shape.Top(), shape.Width(), shape.Height()
	if l == nil || t == nil || w == nil || h == nil {
		return 0, 0, &exc.ValueError{
			Msg: "cannot connect to a shape with no resolvable position and size"}
	}

	switch idx {
	case 0:
		return *l + *w/2, *t, nil
	case 1:
		return *l, *t + *h/2, nil
	case 2:
		return *l + *w/2, *t + *h, nil
	case 3:
		return *l + *w, *t + *h/2, nil
	}
	return 0, 0, &exc.ValueError{Msg: fmt.Sprintf(
		"connection point index %d out of range; the four sides are 0..3", idx)}
}

// setCxn writes a `a:stCxn` or `a:endCxn` naming the shape and point connected
// to.
func (c *Connector) setCxn(tag string, shapeID, cxnPtIdx int) {
	cNvCxnSpPr := oxml.AsConnector(c.element.Element).NvCxnSpPr().GetOrAdd("p:cNvCxnSpPr")
	// stCxn precedes endCxn, and both precede any extension list.
	successors := []string{"a:endCxn", "a:extLst"}
	if tag == "a:endCxn" {
		successors = []string{"a:extLst"}
	}
	cxn := cNvCxnSpPr.GetOrAdd(tag, successors...)
	cxn.SetAttr("id", strconv.Itoa(shapeID))
	cxn.SetAttr("idx", strconv.Itoa(cxnPtIdx))
}

// BeginConnect attaches the connector's begin point to a shape.
//
// cxnPtIdx selects which of the shape's connection points to attach to: 0 is
// top centre, then counter-clockwise. The connector is both recorded as
// attached and moved to the point, so the file looks right whether or not the
// reader honours the attachment.
//
// As in python-pptx, this is reliable for rectangular shapes; other geometries
// may put the visual endpoint somewhere other than where the index suggests.
func (c *Connector) BeginConnect(shape Shape, cxnPtIdx int) error {
	x, y, err := connectionPoint(shape, cxnPtIdx)
	if err != nil {
		return err
	}
	c.setCxn("a:stCxn", shape.ShapeID(), cxnPtIdx)
	c.SetBeginX(x)
	c.SetBeginY(y)
	return nil
}

// EndConnect attaches the connector's end point to a shape.
func (c *Connector) EndConnect(shape Shape, cxnPtIdx int) error {
	x, y, err := connectionPoint(shape, cxnPtIdx)
	if err != nil {
		return err
	}
	c.setCxn("a:endCxn", shape.ShapeID(), cxnPtIdx)
	c.SetEndX(x)
	c.SetEndY(y)
	return nil
}
