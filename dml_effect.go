package pptx

import (
	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/oxml"
)

// Ported from pptx/dml/effect.py.

// effectHost is an element that can carry an `a:effectLst`.
//
// Both `p:spPr` and `p:grpSpPr` can, which is why this is an interface rather
// than a concrete type.
type effectHost interface {
	EffectLst() *oxml.Element
	GetOrAddEffectLst() *oxml.Element
	RemoveAll(tags ...string)
}

// ShadowFormat provides access to a shape's shadow.
type ShadowFormat struct{ host effectHost }

// Inherit reports whether the shape takes its shadow from the style hierarchy.
//
// A shape with any explicitly-defined effect returns false. Note that this is
// about the whole effect list, not the shadow alone: the XML has no way to
// define one effect explicitly and inherit the rest, and python-pptx exposes it
// the same way.
func (s *ShadowFormat) Inherit() bool { return s.host.EffectLst() == nil }

// SetInherit restores or breaks the inheritance of shadow settings.
//
// Setting true removes ALL explicitly-defined effects — glow and reflection
// included, not just the shadow — and restores inheritance for every one of
// them. Setting false breaks the link and leaves the shape with NO effects at
// all, which is how a shape is given no shadow when the style would give it
// one. Both side effects are the reference's, and are the reason this reads as
// a single inherit flag rather than a shadow on/off switch.
func (s *ShadowFormat) SetInherit(v bool) {
	if v {
		s.host.RemoveAll("a:effectLst")
		return
	}
	s.host.GetOrAddEffectLst()
}

// Shadow returns the shape's shadow.
//
// Where the effects live depends on the shape, so this dispatches on the
// element rather than being overridden per type — an override would be picked
// up only by direct calls, not by anything reaching it through the base.
//
// A graphic frame returns an error: its effects belong to the content it holds,
// which differs between a chart, a table and an OLE object. python-pptx raises
// NotImplementedError in the same place.
func (s *baseShape) Shadow() (*ShadowFormat, error) {
	switch s.element.Tag {
	case "p:grpSp", "p:spTree":
		return &ShadowFormat{host: oxml.AsGroupShape(s.element.Element).GrpSpPr()}, nil
	case "p:graphicFrame":
		return nil, &exc.NotImplementedError{
			Msg: "shadow on a graphic frame is content-specific and not supported"}
	}
	return &ShadowFormat{host: s.element.SpPr()}, nil
}

// Shadow returns the group's shadow.
//
// A group keeps its effects on `p:grpSpPr`, and always has one, so unlike the
// shape version this cannot fail.
func (g *GroupShape) Shadow() *ShadowFormat {
	return &ShadowFormat{host: g.element.GrpSpPr()}
}

// Shadow returns the shape's shadow.
//
// A `p:sp` always has a `p:spPr`, so unlike the version on baseShape — which
// serves group shapes and graphic frames too — this needs no dispatch and
// cannot fail.
func (s *Shape_) Shadow() *ShadowFormat {
	return &ShadowFormat{host: s.element.SpPr()}
}
