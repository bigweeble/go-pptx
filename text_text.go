package pptx

import (
	"fmt"
	"iter"
	"strings"

	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/oxml"
	"github.com/bigweeble/go-pptx/util"
)

// Ported from pptx/text/text.py.

// TextFrame is the text-bearing region of a shape or table cell.
type TextFrame struct {
	txBody *oxml.CT_TextBody
	part   *SlidePart
}

// Text is the frame's full text, with paragraphs separated by newlines.
//
// Ported from TextFrame.text. Note the asymmetry with line breaks: an `a:br`
// inside a paragraph also renders as "\n", so Text is not round-trip
// reversible through SetText — python-pptx has the same property.
func (f *TextFrame) Text() string {
	paras := f.txBody.PLst()
	parts := make([]string, 0, len(paras))
	for _, p := range paras {
		parts = append(parts, p.Text())
	}
	return strings.Join(parts, "\n")
}

// SetText replaces all text in the frame.
//
// Newlines start new paragraphs; vertical tabs become line breaks within a
// paragraph. This mirrors python-pptx, where "\n" is a paragraph boundary and
// "\v" a soft break.
func (f *TextFrame) SetText(text string) {
	f.txBody.ClearContent()
	for i, paraText := range strings.Split(text, "\n") {
		var p *oxml.CT_TextParagraph
		if i == 0 {
			p = f.txBody.AddP()
		} else {
			p = f.txBody.AddP()
		}
		p.AppendText(paraText)
	}
	f.txBody.UnclearContent()
}

// Paragraphs returns the frame's paragraphs.
func (f *TextFrame) Paragraphs() *Paragraphs {
	return &Paragraphs{txBody: f.txBody, part: f.part}
}

// AddParagraph appends a new empty paragraph and returns it.
func (f *TextFrame) AddParagraph() *Paragraph {
	return &Paragraph{element: f.txBody.AddP(), part: f.part}
}

// Clear removes all paragraphs but the first, and empties that one.
//
// Ported from TextFrame.clear, which leaves a single empty paragraph rather
// than no paragraphs, because the schema requires at least one.
func (f *TextFrame) Clear() {
	f.txBody.ClearContent()
	f.txBody.UnclearContent()
}

// WordWrap reports the frame's word-wrap setting: true, false, or nil when
// inherited.
//
// Ported from TextFrame.word_wrap, where the tri-state maps to the `wrap`
// attribute being "square", "none", or absent.
func (f *TextFrame) WordWrap() *bool {
	v, ok := f.txBody.BodyPr().Wrap()
	if !ok {
		return nil
	}
	b := v == "square"
	return &b
}

// SetWordWrap sets word wrap on or off.
func (f *TextFrame) SetWordWrap(v bool) {
	if v {
		f.txBody.BodyPr().SetWrap("square")
		return
	}
	f.txBody.BodyPr().SetWrap("none")
}

// ClearWordWrap removes the word-wrap setting, restoring inheritance.
func (f *TextFrame) ClearWordWrap() { f.txBody.BodyPr().ClearWrap() }

// AutoSize reports the frame's autofit setting, or nil when unset.
func (f *TextFrame) AutoSize() *enum.MSO_AUTO_SIZE { return f.txBody.BodyPr().Autofit() }

// SetAutoSize sets the frame's autofit behavior.
func (f *TextFrame) SetAutoSize(v enum.MSO_AUTO_SIZE) error {
	return f.txBody.BodyPr().SetAutofit(v)
}

// VerticalAnchor reports how text is anchored vertically, or nil when inherited.
func (f *TextFrame) VerticalAnchor() *enum.MSO_VERTICAL_ANCHOR {
	return f.txBody.BodyPr().Anchor()
}

// SetVerticalAnchor sets the vertical anchor.
func (f *TextFrame) SetVerticalAnchor(v enum.MSO_VERTICAL_ANCHOR) error {
	return f.txBody.BodyPr().SetAnchor(v)
}

// MarginLeft is the left inset.
func (f *TextFrame) MarginLeft() util.Length { return f.txBody.BodyPr().LIns() }

// SetMarginLeft sets the left inset.
func (f *TextFrame) SetMarginLeft(v util.Length) { f.txBody.BodyPr().SetLIns(v) }

// MarginTop is the top inset.
func (f *TextFrame) MarginTop() util.Length { return f.txBody.BodyPr().TIns() }

// SetMarginTop sets the top inset.
func (f *TextFrame) SetMarginTop(v util.Length) { f.txBody.BodyPr().SetTIns(v) }

// MarginRight is the right inset.
func (f *TextFrame) MarginRight() util.Length { return f.txBody.BodyPr().RIns() }

// SetMarginRight sets the right inset.
func (f *TextFrame) SetMarginRight(v util.Length) { f.txBody.BodyPr().SetRIns(v) }

// MarginBottom is the bottom inset.
func (f *TextFrame) MarginBottom() util.Length { return f.txBody.BodyPr().BIns() }

// SetMarginBottom sets the bottom inset.
func (f *TextFrame) SetMarginBottom(v util.Length) { f.txBody.BodyPr().SetBIns(v) }

// Paragraphs is a text frame's paragraph collection.
type Paragraphs struct {
	txBody *oxml.CT_TextBody
	part   *SlidePart
}

// Len returns the number of paragraphs.
func (p *Paragraphs) Len() int { return len(p.txBody.PLst()) }

// At returns the paragraph at index i.
func (p *Paragraphs) At(i int) *Paragraph {
	paras := p.txBody.PLst()
	if i < 0 || i >= len(paras) {
		panic(fmt.Sprintf("pptx: paragraph index %d out of range [0, %d)", i, len(paras)))
	}
	return &Paragraph{element: paras[i], part: p.part}
}

// All iterates the paragraphs in order.
func (p *Paragraphs) All() iter.Seq[*Paragraph] {
	return func(yield func(*Paragraph) bool) {
		for _, el := range p.txBody.PLst() {
			if !yield(&Paragraph{element: el, part: p.part}) {
				return
			}
		}
	}
}

// Paragraph is one paragraph within a text frame.
type Paragraph struct {
	element *oxml.CT_TextParagraph
	part    *SlidePart
}

// Text is the paragraph's text, with line breaks as newlines.
func (p *Paragraph) Text() string { return p.element.Text() }

// SetText replaces the paragraph's text, translating newlines and vertical tabs
// into line breaks.
func (p *Paragraph) SetText(v string) {
	p.element.RemoveAll("a:r", "a:br", "a:fld")
	p.element.AppendText(v)
}

// Runs returns the paragraph's runs.
func (p *Paragraph) Runs() *Runs { return &Runs{para: p.element, part: p.part} }

// AddRun appends an empty run and returns it.
func (p *Paragraph) AddRun() *Run {
	return &Run{element: p.element.AddR(""), part: p.part}
}

// AddLineBreak appends a line break.
func (p *Paragraph) AddLineBreak() { p.element.AddBr() }

// Level is the paragraph's outline level, 0 for top level.
func (p *Paragraph) Level() int {
	pPr := p.element.PPr()
	if pPr == nil {
		return 0
	}
	return pPr.Lvl()
}

// SetLevel sets the paragraph's outline level.
func (p *Paragraph) SetLevel(v int) { p.element.GetOrAddPPr().SetLvl(v) }

// Alignment reports the paragraph alignment, or nil when inherited.
func (p *Paragraph) Alignment() *enum.PP_PARAGRAPH_ALIGNMENT {
	pPr := p.element.PPr()
	if pPr == nil {
		return nil
	}
	return pPr.Algn()
}

// SetAlignment sets the paragraph alignment.
func (p *Paragraph) SetAlignment(v enum.PP_PARAGRAPH_ALIGNMENT) error {
	return p.element.GetOrAddPPr().SetAlgn(v)
}

// LineSpacing is the paragraph's line spacing in lines, such as 1.5, or nil
// when it is inherited or is an exact distance; see LineSpacingExact.
func (p *Paragraph) LineSpacing() *float64 {
	if pPr := p.element.PPr(); pPr != nil {
		return pPr.LnSpc().Percent()
	}
	return nil
}

// SetLineSpacing sets the line spacing in lines, from 0 to 132, replacing any
// exact distance.
func (p *Paragraph) SetLineSpacing(lines float64) error {
	if err := oxml.ST_TextSpacingPercentOrPercentString.Validate(lines); err != nil {
		return err
	}
	p.element.GetOrAddPPr().GetOrAddLnSpc().SetSpcPercent(lines)
	return nil
}

// LineSpacingExact is the distance between the paragraph's lines, or nil when
// it is inherited or is a number of lines; see LineSpacing.
//
// python-pptx has one line_spacing property for both, told apart by type.
func (p *Paragraph) LineSpacingExact() *util.Length {
	if pPr := p.element.PPr(); pPr != nil {
		return pPr.LnSpc().Points()
	}
	return nil
}

// SetLineSpacingExact sets a fixed distance between lines, from 0 to 1584
// points, replacing any number of lines.
func (p *Paragraph) SetLineSpacingExact(v util.Length) error {
	if err := oxml.ST_TextSpacingPoint.Validate(v); err != nil {
		return err
	}
	p.element.GetOrAddPPr().GetOrAddLnSpc().SetSpcPoints(v)
	return nil
}

// ClearLineSpacing removes the line spacing, so it is inherited.
func (p *Paragraph) ClearLineSpacing() {
	if pPr := p.element.PPr(); pPr != nil {
		pPr.RemoveLnSpc()
	}
}

// SpaceBefore is the space above the paragraph, or nil when it is inherited or
// is stored as a percentage of the line height.
func (p *Paragraph) SpaceBefore() *util.Length {
	if pPr := p.element.PPr(); pPr != nil {
		return pPr.SpcBef().Points()
	}
	return nil
}

// SetSpaceBefore sets the space above the paragraph, from 0 to 1584 points.
func (p *Paragraph) SetSpaceBefore(v util.Length) error {
	if err := oxml.ST_TextSpacingPoint.Validate(v); err != nil {
		return err
	}
	p.element.GetOrAddPPr().GetOrAddSpcBef().SetSpcPoints(v)
	return nil
}

// ClearSpaceBefore removes the space above, so it is inherited.
func (p *Paragraph) ClearSpaceBefore() {
	if pPr := p.element.PPr(); pPr != nil {
		pPr.RemoveSpcBef()
	}
}

// SpaceAfter is the space below the paragraph, or nil when it is inherited or
// is stored as a percentage of the line height.
func (p *Paragraph) SpaceAfter() *util.Length {
	if pPr := p.element.PPr(); pPr != nil {
		return pPr.SpcAft().Points()
	}
	return nil
}

// SetSpaceAfter sets the space below the paragraph, from 0 to 1584 points.
func (p *Paragraph) SetSpaceAfter(v util.Length) error {
	if err := oxml.ST_TextSpacingPoint.Validate(v); err != nil {
		return err
	}
	p.element.GetOrAddPPr().GetOrAddSpcAft().SetSpcPoints(v)
	return nil
}

// ClearSpaceAfter removes the space below, so it is inherited.
func (p *Paragraph) ClearSpaceAfter() {
	if pPr := p.element.PPr(); pPr != nil {
		pPr.RemoveSpcAft()
	}
}

// Font returns the paragraph-level font, which supplies defaults for runs that
// do not override them.
func (p *Paragraph) Font() *Font {
	return &Font{rPr: p.element.GetOrAddPPr().GetOrAddDefRPr()}
}

// Runs is a paragraph's run collection.
type Runs struct {
	para *oxml.CT_TextParagraph
	part *SlidePart
}

// Len returns the number of runs.
func (r *Runs) Len() int { return len(r.para.RLst()) }

// At returns the run at index i.
func (r *Runs) At(i int) *Run {
	runs := r.para.RLst()
	if i < 0 || i >= len(runs) {
		panic(fmt.Sprintf("pptx: run index %d out of range [0, %d)", i, len(runs)))
	}
	return &Run{element: runs[i], part: r.part}
}

// All iterates the runs in order.
func (r *Runs) All() iter.Seq[*Run] {
	return func(yield func(*Run) bool) {
		for _, el := range r.para.RLst() {
			if !yield(&Run{element: el, part: r.part}) {
				return
			}
		}
	}
}

// Run is a run of text with uniform formatting.
type Run struct {
	element *oxml.CT_RegularTextRun
	part    *SlidePart
}

// Text is the run's text.
func (r *Run) Text() string { return r.element.Text() }

// SetText sets the run's text.
func (r *Run) SetText(v string) { r.element.SetText(v) }

// Font returns the run's font.
func (r *Run) Font() *Font { return &Font{rPr: r.element.GetOrAddRPr()} }

// Font is the character formatting of a run, paragraph default, or similar.
type Font struct {
	rPr *oxml.CT_TextCharacterProperties
}

// Bold reports the bold setting, or nil when inherited.
func (f *Font) Bold() *bool { return f.rPr.B() }

// SetBold sets bold on or off.
func (f *Font) SetBold(v bool) { f.rPr.SetB(v) }

// ClearBold removes the bold setting, restoring inheritance.
func (f *Font) ClearBold() { f.rPr.ClearB() }

// Italic reports the italic setting, or nil when inherited.
func (f *Font) Italic() *bool { return f.rPr.I() }

// SetItalic sets italic on or off.
func (f *Font) SetItalic(v bool) { f.rPr.SetI(v) }

// ClearItalic removes the italic setting, restoring inheritance.
func (f *Font) ClearItalic() { f.rPr.ClearI() }

// Size is the font size, or nil when inherited.
//
// PowerPoint stores size in centipoints; this returns a Length so callers work
// in the same units as everything else.
func (f *Font) Size() *util.Length {
	sz := f.rPr.Sz()
	if sz == nil {
		return nil
	}
	l := util.Centipoints(int64(*sz))
	return &l
}

// SetSize sets the font size.
func (f *Font) SetSize(v util.Length) { f.rPr.SetSz(int(v.Centipoints())) }

// ClearSize removes the size setting, restoring inheritance.
func (f *Font) ClearSize() { f.rPr.ClearSz() }

// Underline reports the underline setting, or nil when inherited.
func (f *Font) Underline() *enum.MSO_TEXT_UNDERLINE_TYPE { return f.rPr.U() }

// SetUnderline sets the underline style.
func (f *Font) SetUnderline(v enum.MSO_TEXT_UNDERLINE_TYPE) error { return f.rPr.SetU(v) }

// ClearUnderline removes the underline setting.
func (f *Font) ClearUnderline() { f.rPr.ClearU() }

// Name is the latin typeface name, or "" when inherited.
func (f *Font) Name() string {
	latin := f.rPr.Latin()
	if latin == nil {
		return ""
	}
	return latin.Typeface()
}

// SetName sets the latin typeface name.
func (f *Font) SetName(v string) { f.rPr.GetOrAddLatin().SetTypeface(v) }

// ClearName removes the typeface setting, restoring inheritance.
func (f *Font) ClearName() { f.rPr.RemoveLatin() }

// Language reports the language, or nil when unset.
func (f *Font) Language() *enum.MSO_LANGUAGE_ID { return f.rPr.Lang() }

// SetLanguage sets the language.
func (f *Font) SetLanguage(v enum.MSO_LANGUAGE_ID) error { return f.rPr.SetLang(v) }
