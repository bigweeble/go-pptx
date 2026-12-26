package oxml

import (
	"fmt"
	"regexp"
	"strings"

	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/util"
)

// Ported from pptx/oxml/text.py.

// ctrlCharRe matches the control characters that must be escaped in run text.
//
// Horizontal tab (x09) and line feed (x0A) are legal in XML and are left alone;
// everything else below x20 is replaced with a plain-text escape such as
// "_x0007_", which is what PowerPoint itself writes.
var ctrlCharRe = regexp.MustCompile("[\x00-\x08\x0B-\x1F]")

// escapeCtrlChars replaces each illegal control character with its _xXXXX_ form.
func escapeCtrlChars(s string) string {
	return ctrlCharRe.ReplaceAllStringFunc(s, func(m string) string {
		return fmt.Sprintf("_x%04X_", m[0])
	})
}

// CT_RegularTextRun is an `a:r` element — a run of text with uniform formatting.
type CT_RegularTextRun struct{ *Element }

// RPr returns the `a:rPr` child, or nil.
func (e *CT_RegularTextRun) RPr() *CT_TextCharacterProperties {
	if n := e.Find("a:rPr"); n != nil {
		return &CT_TextCharacterProperties{n}
	}
	return nil
}

// GetOrAddRPr returns the `a:rPr` child, adding it if absent.
func (e *CT_RegularTextRun) GetOrAddRPr() *CT_TextCharacterProperties {
	return &CT_TextCharacterProperties{e.GetOrAdd("a:rPr", "a:t")}
}

// T returns the required `a:t` child.
func (e *CT_RegularTextRun) T() *Element { return e.MustFind("a:t") }

// Text returns the run's text.
func (e *CT_RegularTextRun) Text() string { return e.T().Text }

// SetText sets the run's text, escaping control characters XML cannot carry.
func (e *CT_RegularTextRun) SetText(v string) { e.T().Text = escapeCtrlChars(v) }

// CT_TextLineBreak is an `a:br` element — a soft line break within a paragraph.
type CT_TextLineBreak struct{ *Element }

// RPr returns the `a:rPr` child, or nil.
func (e *CT_TextLineBreak) RPr() *CT_TextCharacterProperties {
	if n := e.Find("a:rPr"); n != nil {
		return &CT_TextCharacterProperties{n}
	}
	return nil
}

// GetOrAddRPr returns the `a:rPr` child, adding it if absent.
func (e *CT_TextLineBreak) GetOrAddRPr() *CT_TextCharacterProperties {
	return &CT_TextCharacterProperties{e.GetOrAdd("a:rPr")}
}

// Text is always a newline for a line break, matching python-pptx, so that
// joining a paragraph's content children reproduces its visible text.
func (e *CT_TextLineBreak) Text() string { return "\n" }

// CT_TextField is an `a:fld` element — an auto-updating field such as a slide
// number.
type CT_TextField struct{ *Element }

// RPr returns the `a:rPr` child, or nil.
func (e *CT_TextField) RPr() *CT_TextCharacterProperties {
	if n := e.Find("a:rPr"); n != nil {
		return &CT_TextCharacterProperties{n}
	}
	return nil
}

// T returns the `a:t` child, or nil.
func (e *CT_TextField) T() *Element { return e.Find("a:t") }

// Text returns the field's cached text, or "" when it has none.
func (e *CT_TextField) Text() string {
	if t := e.T(); t != nil {
		return t.Text
	}
	return ""
}

// CT_TextBody is a `p:txBody` element. It also backs `a:txBody` in table cells
// and `c:txPr` in charts.
type CT_TextBody struct{ *Element }

// BodyPr returns the required `a:bodyPr` child.
func (e *CT_TextBody) BodyPr() *CT_TextBodyProperties {
	return &CT_TextBodyProperties{e.MustFind("a:bodyPr")}
}

// PLst returns the `a:p` children in document order.
func (e *CT_TextBody) PLst() []*CT_TextParagraph {
	nodes := e.FindAll("a:p")
	out := make([]*CT_TextParagraph, 0, len(nodes))
	for _, n := range nodes {
		out = append(out, &CT_TextParagraph{n})
	}
	return out
}

// AddP appends a new `a:p` child and returns it.
func (e *CT_TextBody) AddP() *CT_TextParagraph {
	return &CT_TextParagraph{e.AddChild("a:p")}
}

// ClearContent removes every `a:p` child, leaving other children in place.
//
// Deliberately not the DOM's clear(): `a:bodyPr` and `a:lstStyle` must survive.
func (e *CT_TextBody) ClearContent() { e.RemoveAll("a:p") }

// UnclearContent restores the minimum conformant content — a single empty
// paragraph — when there are no paragraphs left.
func (e *CT_TextBody) UnclearContent() {
	if len(e.FindAll("a:p")) == 0 {
		e.AddP()
	}
}

// IsEmpty reports whether the body holds exactly one empty paragraph.
//
// Panics with *exc.InvalidXmlError when there are no paragraphs, since the
// schema requires at least one.
func (e *CT_TextBody) IsEmpty() bool {
	ps := e.PLst()
	switch {
	case len(ps) > 1:
		return false
	case len(ps) == 0:
		panic(&exc.InvalidXmlError{Msg: "p:txBody must have at least one a:p"})
	}
	return ps[0].Text() == ""
}

// DefRPr returns the `a:defRPr` of the first paragraph, adding the ancestors it
// needs. Used where a text body carries formatting only, as in a chart's
// `c:txPr`.
func (e *CT_TextBody) DefRPr() *CT_TextCharacterProperties {
	p := e.PLst()[0]
	return p.GetOrAddPPr().GetOrAddDefRPr()
}

// NewTxBody returns a new `p:txBody` element tree with a body-properties child,
// an empty list style, and one empty paragraph.
func NewTxBody() *CT_TextBody {
	el := NewElement("p:txBody", "a", "p")
	el.Append(NewElement("a:bodyPr"))
	el.Append(NewElement("a:lstStyle"))
	el.Append(NewElement("a:p"))
	return &CT_TextBody{el}
}

// NewPTxBody returns a new `p:txBody` suitable for a `p:sp` element: body
// properties and one empty paragraph, with no list style.
func NewPTxBody() *CT_TextBody {
	el := NewElement("p:txBody", "p", "a")
	el.Append(NewElement("a:bodyPr"))
	el.Append(NewElement("a:p"))
	return &CT_TextBody{el}
}

// NewATxBody returns a new `a:txBody`, suitable for a table cell.
func NewATxBody() *CT_TextBody {
	el := NewElement("a:txBody", "a")
	el.Append(NewElement("a:bodyPr"))
	el.Append(NewElement("a:p"))
	return &CT_TextBody{el}
}

// textAutoFitTags are the members of the EG_TextAutofit group.
var textAutoFitTags = []string{"a:noAutofit", "a:normAutofit", "a:spAutoFit"}

// textAutoFitSuccessors follow the autofit group inside `a:bodyPr`.
var textAutoFitSuccessors = []string{"a:scene3d", "a:sp3d", "a:flatTx", "a:extLst"}

// Default insets for `a:bodyPr`, in EMU. Assigning one of these removes the
// attribute, as python-pptx's OptionalAttribute defaults do.
const (
	defaultLIns = util.Length(91440)
	defaultTIns = util.Length(45720)
	defaultRIns = util.Length(91440)
	defaultBIns = util.Length(45720)
)

// CT_TextBodyProperties is an `a:bodyPr` element.
type CT_TextBodyProperties struct{ *Element }

func (e *CT_TextBodyProperties) insetAttr(name string, def util.Length) util.Length {
	if v, ok := e.Get(name); ok {
		return ST_Coordinate32.FromXML(v)
	}
	return def
}

func (e *CT_TextBodyProperties) setInsetAttr(name string, v, def util.Length) {
	if v == def {
		e.DelAttr(name)
		return
	}
	e.SetAttr(name, ST_Coordinate32.ToXML(v))
}

// LIns is the left inset, defaulting to 0.1 inch.
func (e *CT_TextBodyProperties) LIns() util.Length { return e.insetAttr("lIns", defaultLIns) }

// SetLIns sets the left inset.
func (e *CT_TextBodyProperties) SetLIns(v util.Length) { e.setInsetAttr("lIns", v, defaultLIns) }

// TIns is the top inset, defaulting to 0.05 inch.
func (e *CT_TextBodyProperties) TIns() util.Length { return e.insetAttr("tIns", defaultTIns) }

// SetTIns sets the top inset.
func (e *CT_TextBodyProperties) SetTIns(v util.Length) { e.setInsetAttr("tIns", v, defaultTIns) }

// RIns is the right inset, defaulting to 0.1 inch.
func (e *CT_TextBodyProperties) RIns() util.Length { return e.insetAttr("rIns", defaultRIns) }

// SetRIns sets the right inset.
func (e *CT_TextBodyProperties) SetRIns(v util.Length) { e.setInsetAttr("rIns", v, defaultRIns) }

// BIns is the bottom inset, defaulting to 0.05 inch.
func (e *CT_TextBodyProperties) BIns() util.Length { return e.insetAttr("bIns", defaultBIns) }

// SetBIns sets the bottom inset.
func (e *CT_TextBodyProperties) SetBIns(v util.Length) { e.setInsetAttr("bIns", v, defaultBIns) }

// Anchor is the `anchor` attribute, or nil when not present (inherited).
func (e *CT_TextBodyProperties) Anchor() *enum.MSO_VERTICAL_ANCHOR {
	v, ok := e.Get("anchor")
	if !ok {
		return nil
	}
	a, err := enum.MSO_VERTICAL_ANCHOR_FromXML(v)
	if err != nil {
		return nil
	}
	return &a
}

// SetAnchor sets the `anchor` attribute.
func (e *CT_TextBodyProperties) SetAnchor(v enum.MSO_VERTICAL_ANCHOR) error {
	s, err := v.ToXML()
	if err != nil {
		return err
	}
	e.SetAttr("anchor", s)
	return nil
}

// ClearAnchor removes the `anchor` attribute, restoring inheritance.
func (e *CT_TextBodyProperties) ClearAnchor() { e.DelAttr("anchor") }

// Wrap is the `wrap` attribute, or "" when not present.
func (e *CT_TextBodyProperties) Wrap() (string, bool) { return e.Get("wrap") }

// SetWrap sets the `wrap` attribute.
func (e *CT_TextBodyProperties) SetWrap(v string) { e.SetAttr("wrap", v) }

// ClearWrap removes the `wrap` attribute.
func (e *CT_TextBodyProperties) ClearWrap() { e.DelAttr("wrap") }

// Autofit reports the autofit setting, or nil when none is specified.
func (e *CT_TextBodyProperties) Autofit() *enum.MSO_AUTO_SIZE {
	var v enum.MSO_AUTO_SIZE
	switch {
	case e.Find("a:noAutofit") != nil:
		v = enum.MSO_AUTO_SIZE_NONE
	case e.Find("a:normAutofit") != nil:
		v = enum.MSO_AUTO_SIZE_TEXT_TO_FIT_SHAPE
	case e.Find("a:spAutoFit") != nil:
		v = enum.MSO_AUTO_SIZE_SHAPE_TO_FIT_TEXT
	default:
		return nil
	}
	return &v
}

// SetAutofit replaces the autofit group member with the one for v.
func (e *CT_TextBodyProperties) SetAutofit(v enum.MSO_AUTO_SIZE) error {
	if err := v.Validate(); err != nil {
		return err
	}
	e.RemoveAll(textAutoFitTags...)
	var tag string
	switch v {
	case enum.MSO_AUTO_SIZE_NONE:
		tag = "a:noAutofit"
	case enum.MSO_AUTO_SIZE_TEXT_TO_FIT_SHAPE:
		tag = "a:normAutofit"
	case enum.MSO_AUTO_SIZE_SHAPE_TO_FIT_TEXT:
		tag = "a:spAutoFit"
	default:
		return &exc.ValueError{Msg: fmt.Sprintf(
			"only a member of MSO_AUTO_SIZE can be assigned to autofit, got %v", v)}
	}
	e.InsertElementBefore(NewElement(tag), textAutoFitSuccessors...)
	return nil
}

// ClearAutofit removes any autofit group member, restoring inheritance.
func (e *CT_TextBodyProperties) ClearAutofit() { e.RemoveAll(textAutoFitTags...) }

// paragraphSuccessors are the elements that follow `a:pPr` inside `a:p`.
var paragraphPPrSuccessors = []string{"a:r", "a:br", "a:fld", "a:endParaRPr"}

// runSplitRe splits paragraph text at the characters that become line breaks.
//
// Vertical tab appears in text copied from PowerPoint at a "soft" line break —
// a new line within the same paragraph.
var runSplitRe = regexp.MustCompile("[\n\v]")

// CT_TextParagraph is an `a:p` element.
type CT_TextParagraph struct{ *Element }

// PPr returns the `a:pPr` child, or nil.
func (e *CT_TextParagraph) PPr() *CT_TextParagraphProperties {
	if n := e.Find("a:pPr"); n != nil {
		return &CT_TextParagraphProperties{n}
	}
	return nil
}

// GetOrAddPPr returns the `a:pPr` child, adding it if absent.
func (e *CT_TextParagraph) GetOrAddPPr() *CT_TextParagraphProperties {
	return &CT_TextParagraphProperties{e.GetOrAdd("a:pPr", paragraphPPrSuccessors...)}
}

// RLst returns the `a:r` children in document order.
func (e *CT_TextParagraph) RLst() []*CT_RegularTextRun {
	nodes := e.FindAll("a:r")
	out := make([]*CT_RegularTextRun, 0, len(nodes))
	for _, n := range nodes {
		out = append(out, &CT_RegularTextRun{n})
	}
	return out
}

// AddR appends a new `a:r` with the given text and returns it.
func (e *CT_TextParagraph) AddR(text string) *CT_RegularTextRun {
	el := NewElement("a:r")
	el.Append(NewElement("a:t"))
	e.InsertElementBefore(el, "a:endParaRPr")
	r := &CT_RegularTextRun{el}
	if text != "" {
		r.SetText(text)
	}
	return r
}

// AddBr appends a new `a:br` and returns it.
func (e *CT_TextParagraph) AddBr() *CT_TextLineBreak {
	return &CT_TextLineBreak{e.AddChild("a:br", "a:endParaRPr")}
}

// AppendText appends runs and line breaks for text.
//
// Newline and vertical-tab delimit runs and become `a:br` elements. Breaks are
// added only BETWEEN items, never leading, and a run that would be empty is
// skipped — so "a\n\nb" yields run, br, br, run rather than empty runs.
func (e *CT_TextParagraph) AppendText(text string) {
	for i, part := range runSplitRe.Split(text, -1) {
		if i > 0 {
			e.AddBr()
		}
		if part != "" {
			e.AddR(part)
		}
	}
}

// EndParaRPr returns the `a:endParaRPr` child, or nil.
func (e *CT_TextParagraph) EndParaRPr() *CT_TextCharacterProperties {
	if n := e.Find("a:endParaRPr"); n != nil {
		return &CT_TextCharacterProperties{n}
	}
	return nil
}

// GetOrAddEndParaRPr returns the `a:endParaRPr` child, adding it if absent.
func (e *CT_TextParagraph) GetOrAddEndParaRPr() *CT_TextCharacterProperties {
	return &CT_TextCharacterProperties{e.GetOrAdd("a:endParaRPr")}
}

// ContentChildren returns the text-bearing children — `a:r`, `a:br` and `a:fld`
// — in document order.
func (e *CT_TextParagraph) ContentChildren() []*Element {
	var out []*Element
	for _, c := range e.Children {
		if c.Kind != NodeElement {
			continue
		}
		switch c.Tag {
		case "a:r", "a:br", "a:fld":
			out = append(out, c)
		}
	}
	return out
}

// Text is the paragraph's visible text, with line breaks rendered as newlines.
func (e *CT_TextParagraph) Text() string {
	var b strings.Builder
	for _, c := range e.ContentChildren() {
		switch c.Tag {
		case "a:r":
			b.WriteString((&CT_RegularTextRun{c}).Text())
		case "a:br":
			b.WriteString("\n")
		case "a:fld":
			b.WriteString((&CT_TextField{c}).Text())
		}
	}
	return b.String()
}

// paragraphPropsSeq is CT_TextParagraphProperties' child sequence.
var paragraphPropsSeq = []string{
	"a:lnSpc", "a:spcBef", "a:spcAft",
	"a:buClrTx", "a:buClr", "a:buSzTx", "a:buSzPct", "a:buSzPts",
	"a:buFontTx", "a:buFont", "a:buNone", "a:buAutoNum", "a:buChar", "a:buBlip",
	"a:tabLst", "a:defRPr", "a:extLst",
}

// CT_TextParagraphProperties is an `a:pPr` element.
type CT_TextParagraphProperties struct{ *Element }

// LnSpc returns the `a:lnSpc` child, or nil.
func (e *CT_TextParagraphProperties) LnSpc() *CT_TextSpacing {
	if n := e.Find("a:lnSpc"); n != nil {
		return &CT_TextSpacing{n}
	}
	return nil
}

// GetOrAddLnSpc returns the `a:lnSpc` child, adding it if absent.
func (e *CT_TextParagraphProperties) GetOrAddLnSpc() *CT_TextSpacing {
	return &CT_TextSpacing{e.GetOrAdd("a:lnSpc", paragraphPropsSeq[1:]...)}
}

// RemoveLnSpc removes any `a:lnSpc` child.
func (e *CT_TextParagraphProperties) RemoveLnSpc() { e.RemoveAll("a:lnSpc") }

// SpcBef returns the `a:spcBef` child, or nil.
func (e *CT_TextParagraphProperties) SpcBef() *CT_TextSpacing {
	if n := e.Find("a:spcBef"); n != nil {
		return &CT_TextSpacing{n}
	}
	return nil
}

// GetOrAddSpcBef returns the `a:spcBef` child, adding it if absent.
func (e *CT_TextParagraphProperties) GetOrAddSpcBef() *CT_TextSpacing {
	return &CT_TextSpacing{e.GetOrAdd("a:spcBef", paragraphPropsSeq[2:]...)}
}

// RemoveSpcBef removes any `a:spcBef` child.
func (e *CT_TextParagraphProperties) RemoveSpcBef() { e.RemoveAll("a:spcBef") }

// SpcAft returns the `a:spcAft` child, or nil.
func (e *CT_TextParagraphProperties) SpcAft() *CT_TextSpacing {
	if n := e.Find("a:spcAft"); n != nil {
		return &CT_TextSpacing{n}
	}
	return nil
}

// GetOrAddSpcAft returns the `a:spcAft` child, adding it if absent.
func (e *CT_TextParagraphProperties) GetOrAddSpcAft() *CT_TextSpacing {
	return &CT_TextSpacing{e.GetOrAdd("a:spcAft", paragraphPropsSeq[3:]...)}
}

// RemoveSpcAft removes any `a:spcAft` child.
func (e *CT_TextParagraphProperties) RemoveSpcAft() { e.RemoveAll("a:spcAft") }

// DefRPr returns the `a:defRPr` child, or nil.
func (e *CT_TextParagraphProperties) DefRPr() *CT_TextCharacterProperties {
	if n := e.Find("a:defRPr"); n != nil {
		return &CT_TextCharacterProperties{n}
	}
	return nil
}

// GetOrAddDefRPr returns the `a:defRPr` child, adding it if absent.
func (e *CT_TextParagraphProperties) GetOrAddDefRPr() *CT_TextCharacterProperties {
	return &CT_TextCharacterProperties{e.GetOrAdd("a:defRPr", paragraphPropsSeq[16:]...)}
}

// Lvl is the outline level, defaulting to 0.
func (e *CT_TextParagraphProperties) Lvl() int {
	if v, ok := e.Get("lvl"); ok {
		return ST_TextIndentLevelType.FromXML(v)
	}
	return 0
}

// SetLvl sets the outline level, removing the attribute at the 0 default.
func (e *CT_TextParagraphProperties) SetLvl(v int) {
	if v == 0 {
		e.DelAttr("lvl")
		return
	}
	e.SetAttr("lvl", ST_TextIndentLevelType.ToXML(v))
}

// Algn is the paragraph alignment, or nil when not present (inherited).
func (e *CT_TextParagraphProperties) Algn() *enum.PP_PARAGRAPH_ALIGNMENT {
	v, ok := e.Get("algn")
	if !ok {
		return nil
	}
	a, err := enum.PP_PARAGRAPH_ALIGNMENT_FromXML(v)
	if err != nil {
		return nil
	}
	return &a
}

// SetAlgn sets the paragraph alignment.
func (e *CT_TextParagraphProperties) SetAlgn(v enum.PP_PARAGRAPH_ALIGNMENT) error {
	s, err := v.ToXML()
	if err != nil {
		return err
	}
	e.SetAttr("algn", s)
	return nil
}

// ClearAlgn removes the `algn` attribute, restoring inheritance.
func (e *CT_TextParagraphProperties) ClearAlgn() { e.DelAttr("algn") }

// CT_TextSpacing is an `a:lnSpc`, `a:spcBef` or `a:spcAft` element.
type CT_TextSpacing struct{ *Element }

// SpcPct returns the `a:spcPct` child, or nil.
func (e *CT_TextSpacing) SpcPct() *Element { return e.Find("a:spcPct") }

// SpcPts returns the `a:spcPts` child, or nil.
func (e *CT_TextSpacing) SpcPts() *Element { return e.Find("a:spcPts") }

// Percent is the spacing in lines, or nil when e is nil or holds a distance.
func (e *CT_TextSpacing) Percent() *float64 {
	if e == nil || e.SpcPct() == nil {
		return nil
	}
	v := ST_TextSpacingPercentOrPercentString.FromXML(e.SpcPct().MustGet("val"))
	return &v
}

// Points is the spacing distance, or nil when e is nil or holds a percentage.
func (e *CT_TextSpacing) Points() *util.Length {
	if e == nil || e.SpcPts() == nil {
		return nil
	}
	v := ST_TextSpacingPoint.FromXML(e.SpcPts().MustGet("val"))
	return &v
}

// SetSpcPercent replaces any child with an `a:spcPct` carrying value.
func (e *CT_TextSpacing) SetSpcPercent(value float64) {
	e.RemoveAll("a:spcPct", "a:spcPts")
	el := e.AddChild("a:spcPct")
	el.SetAttr("val", ST_TextSpacingPercentOrPercentString.ToXML(value))
}

// SetSpcPoints replaces any child with an `a:spcPts` carrying value.
func (e *CT_TextSpacing) SetSpcPoints(value util.Length) {
	e.RemoveAll("a:spcPct", "a:spcPts")
	el := e.AddChild("a:spcPts")
	el.SetAttr("val", ST_TextSpacingPoint.ToXML(value))
}

// charPropsFillSuccessors follow the fill group inside `a:rPr`.
var charPropsFillSuccessors = []string{
	"a:effectLst", "a:effectDag", "a:highlight", "a:uLnTx", "a:uLn",
	"a:uFillTx", "a:uFill", "a:latin", "a:ea", "a:cs", "a:sym",
	"a:hlinkClick", "a:hlinkMouseOver", "a:rtl", "a:extLst",
}

// charPropsLatinSuccessors follow `a:latin` inside `a:rPr`.
var charPropsLatinSuccessors = []string{
	"a:ea", "a:cs", "a:sym", "a:hlinkClick", "a:hlinkMouseOver", "a:rtl", "a:extLst",
}

// CT_TextCharacterProperties backs `a:rPr`, `a:defRPr` and `a:endParaRPr`, and
// corresponds to the Font proxy in the domain layer.
type CT_TextCharacterProperties struct{ *Element }

// B is the bold attribute, or nil when not present (inherited).
func (e *CT_TextCharacterProperties) B() *bool { return e.boolAttr("b") }

// SetB sets the bold attribute.
func (e *CT_TextCharacterProperties) SetB(v bool) { e.SetAttr("b", XsdBoolean.ToXML(v)) }

// ClearB removes the bold attribute, restoring inheritance.
func (e *CT_TextCharacterProperties) ClearB() { e.DelAttr("b") }

// I is the italic attribute, or nil when not present (inherited).
func (e *CT_TextCharacterProperties) I() *bool { return e.boolAttr("i") }

// SetI sets the italic attribute.
func (e *CT_TextCharacterProperties) SetI(v bool) { e.SetAttr("i", XsdBoolean.ToXML(v)) }

// ClearI removes the italic attribute, restoring inheritance.
func (e *CT_TextCharacterProperties) ClearI() { e.DelAttr("i") }

func (e *CT_TextCharacterProperties) boolAttr(name string) *bool {
	v, ok := e.Get(name)
	if !ok {
		return nil
	}
	b := XsdBoolean.FromXML(v)
	return &b
}

// Sz is the font size in centipoints, or nil when not present (inherited).
func (e *CT_TextCharacterProperties) Sz() *int {
	v, ok := e.Get("sz")
	if !ok {
		return nil
	}
	n := ST_TextFontSize.FromXML(v)
	return &n
}

// SetSz sets the font size in centipoints.
func (e *CT_TextCharacterProperties) SetSz(v int) { e.SetAttr("sz", ST_TextFontSize.ToXML(v)) }

// ClearSz removes the size attribute, restoring inheritance.
func (e *CT_TextCharacterProperties) ClearSz() { e.DelAttr("sz") }

// U is the underline attribute, or nil when not present (inherited).
func (e *CT_TextCharacterProperties) U() *enum.MSO_TEXT_UNDERLINE_TYPE {
	v, ok := e.Get("u")
	if !ok {
		return nil
	}
	u, err := enum.MSO_TEXT_UNDERLINE_TYPE_FromXML(v)
	if err != nil {
		return nil
	}
	return &u
}

// SetU sets the underline attribute.
func (e *CT_TextCharacterProperties) SetU(v enum.MSO_TEXT_UNDERLINE_TYPE) error {
	s, err := v.ToXML()
	if err != nil {
		return err
	}
	e.SetAttr("u", s)
	return nil
}

// ClearU removes the underline attribute, restoring inheritance.
func (e *CT_TextCharacterProperties) ClearU() { e.DelAttr("u") }

// Lang is the language attribute, or nil when not present.
func (e *CT_TextCharacterProperties) Lang() *enum.MSO_LANGUAGE_ID {
	v, ok := e.Get("lang")
	if !ok {
		return nil
	}
	l, err := enum.MSO_LANGUAGE_ID_FromXML(v)
	if err != nil {
		return nil
	}
	return &l
}

// SetLang sets the language attribute.
func (e *CT_TextCharacterProperties) SetLang(v enum.MSO_LANGUAGE_ID) error {
	s, err := v.ToXML()
	if err != nil {
		return err
	}
	e.SetAttr("lang", s)
	return nil
}

// ClearLang removes the language attribute.
func (e *CT_TextCharacterProperties) ClearLang() { e.DelAttr("lang") }

// Latin returns the `a:latin` child, or nil.
func (e *CT_TextCharacterProperties) Latin() *CT_TextFont {
	if n := e.Find("a:latin"); n != nil {
		return &CT_TextFont{n}
	}
	return nil
}

// GetOrAddLatin returns the `a:latin` child, adding it if absent.
func (e *CT_TextCharacterProperties) GetOrAddLatin() *CT_TextFont {
	return &CT_TextFont{e.GetOrAdd("a:latin", charPropsLatinSuccessors...)}
}

// RemoveLatin removes any `a:latin` child.
func (e *CT_TextCharacterProperties) RemoveLatin() { e.RemoveAll("a:latin") }

// HlinkClick returns the `a:hlinkClick` child, or nil.
func (e *CT_TextCharacterProperties) HlinkClick() *Element { return e.Find("a:hlinkClick") }

// GetOrAddHlinkClick returns the `a:hlinkClick` child, adding it if absent.
func (e *CT_TextCharacterProperties) GetOrAddHlinkClick() *Element {
	return e.GetOrAdd("a:hlinkClick", "a:hlinkMouseOver", "a:rtl", "a:extLst")
}

// RemoveHlinkClick removes any `a:hlinkClick` child.
func (e *CT_TextCharacterProperties) RemoveHlinkClick() { e.RemoveAll("a:hlinkClick") }

// EgFillProperties returns whichever fill-group member is present, or nil.
func (e *CT_TextCharacterProperties) EgFillProperties() *Element {
	return e.FirstChildFoundIn(fillPropertyTags...)
}

// RemoveEgFillProperties removes whichever fill-group member is present.
func (e *CT_TextCharacterProperties) RemoveEgFillProperties() { e.RemoveAll(fillPropertyTags...) }

// GetOrChangeToFill replaces any current fill-group member with one having tag.
func (e *CT_TextCharacterProperties) GetOrChangeToFill(tag string) *Element {
	if existing := existingFill(e.Element, tag, fillPropertyTags); existing != nil {
		return existing
	}
	e.RemoveEgFillProperties()
	return e.InsertElementBefore(NewElement(tag), charPropsFillSuccessors...)
}

// CT_TextFont is an `a:latin` (or `a:ea`, `a:cs`) element naming a typeface.
type CT_TextFont struct{ *Element }

// Typeface is the required `typeface` attribute.
func (e *CT_TextFont) Typeface() string { return e.MustGet("typeface") }

// SetTypeface sets the `typeface` attribute.
func (e *CT_TextFont) SetTypeface(v string) { e.SetAttr("typeface", v) }

// CT_TextNormalAutofit is an `a:normAutofit` element.
type CT_TextNormalAutofit struct{ *Element }

// FontScale is the `fontScale` attribute as a percentage, defaulting to 100.
func (e *CT_TextNormalAutofit) FontScale() float64 {
	if v, ok := e.Get("fontScale"); ok {
		return ST_TextFontScalePercentOrPercentString.FromXML(v)
	}
	return 100.0
}

// SetFontScale sets the `fontScale` attribute.
func (e *CT_TextNormalAutofit) SetFontScale(v float64) {
	e.SetAttr("fontScale", ST_TextFontScalePercentOrPercentString.ToXML(v))
}
