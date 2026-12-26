package pptx

import (
	"iter"

	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/opc"
	"github.com/bigweeble/go-pptx/oxml"
	"github.com/bigweeble/go-pptx/templates"
)

// Ported from the notes-slide portions of pptx/slide.py and pptx/parts/slide.py.

// NotesSlide is the notes page attached to a slide.
type NotesSlide struct {
	part    *NotesSlidePart
	element *oxml.CT_NotesSlide
}

// NotesSlidePart is a /ppt/notesSlides/notesSlideN.xml part.
type NotesSlidePart struct {
	part *opc.Part
	pkg  *Package
}

// Part returns the underlying package part.
func (p *NotesSlidePart) Part() *opc.Part { return p.part }

// NotesSlide returns the notes slide for this part.
func (p *NotesSlidePart) NotesSlide() *NotesSlide {
	return &NotesSlide{part: p, element: oxml.AsNotesSlide(p.part.Element)}
}

// Shapes returns the notes slide's shapes.
func (n *NotesSlide) Shapes() *NotesSlideShapes {
	return &NotesSlideShapes{spTree: n.element.SpTree()}
}

// Placeholders returns the notes slide's placeholders.
func (n *NotesSlide) Placeholders() iter.Seq[Shape] {
	spTree := n.element.SpTree()
	return func(yield func(Shape) bool) {
		for _, elm := range spTree.IterPhElms() {
			if !yield(shapeFactory(elm, nil)) {
				return
			}
		}
	}
}

// NotesPlaceholder returns the placeholder holding the notes text, or nil.
//
// Ported from NotesSlide.notes_placeholder: it is the BODY placeholder. Absent
// when the notes master has no body placeholder, or the placeholder was deleted
// from this notes slide.
func (n *NotesSlide) NotesPlaceholder() Shape {
	for ph := range n.Placeholders() {
		sp, ok := ph.(*Shape_)
		if !ok {
			continue
		}
		pf := sp.PlaceholderFormat()
		if pf != nil && pf.Type() == enum.PP_PLACEHOLDER_TYPE_BODY {
			return sp
		}
	}
	return nil
}

// NotesTextFrame returns the text frame holding the notes text, or nil.
func (n *NotesSlide) NotesTextFrame() *TextFrame {
	ph := n.NotesPlaceholder()
	if ph == nil {
		return nil
	}
	sp, ok := ph.(*Shape_)
	if !ok {
		return nil
	}
	return sp.TextFrame()
}

// NotesSlideShapes is the shape collection of a notes slide.
type NotesSlideShapes struct{ spTree *oxml.CT_GroupShape }

// Len returns the number of shapes.
func (s *NotesSlideShapes) Len() int { return len(s.spTree.IterShapeElms()) }

// All iterates the shapes in document order.
func (s *NotesSlideShapes) All() iter.Seq[Shape] {
	return func(yield func(Shape) bool) {
		for _, elm := range s.spTree.IterShapeElms() {
			if !yield(shapeFactory(elm, nil)) {
				return
			}
		}
	}
}

// NotesSlide returns the slide's notes page, creating it if absent.
//
// Ported from Slide.notes_slide, which likewise creates on first access — the
// common case is adding notes to a slide that has none.
func (s *Slide) NotesSlide() (*NotesSlide, error) {
	if part, err := s.part.part.PartRelatedBy(opc.RT_NOTES_SLIDE); err == nil {
		return (&NotesSlidePart{part: part, pkg: s.part.pkg}).NotesSlide(), nil
	}
	return s.addNotesSlide()
}

// addNotesSlide creates a notes slide for this slide, based on the notes
// master.
func (s *Slide) addNotesSlide() (*NotesSlide, error) {
	pkg := s.part.pkg

	masterPart, err := pkg.notesMasterPart()
	if err != nil {
		return nil, err
	}

	root := oxml.NewNotesSlide()
	partname := pkg.pkg.NextPartname("/ppt/notesSlides/notesSlide%d.xml")
	part := opc.NewXmlPart(partname, opc.CT_PML_NOTES_SLIDE, root.Element, pkg.pkg)
	pkg.pkg.AddPart(part)

	part.RelateTo(masterPart, opc.RT_NOTES_MASTER)
	part.RelateTo(s.part.part, opc.RT_SLIDE)
	s.part.part.RelateTo(part, opc.RT_NOTES_SLIDE)

	notesSlide := (&NotesSlidePart{part: part, pkg: pkg}).NotesSlide()
	if err := notesSlide.cloneMasterPlaceholders(masterPart); err != nil {
		return nil, err
	}
	return notesSlide, nil
}

// notesMasterCloneable are the placeholder types copied from the notes master
// onto a new notes slide.
//
// Ported from NotesSlide.clone_master_placeholders. Header, date and footer are
// excluded: PowerPoint fills those itself, and copying them produces duplicates.
var notesMasterCloneable = map[string]bool{
	"sldImg": true, // PP_PLACEHOLDER.SLIDE_IMAGE
	"body":   true, // PP_PLACEHOLDER.BODY
	"sldNum": true, // PP_PLACEHOLDER.SLIDE_NUMBER
}

// cloneMasterPlaceholders copies the notes master's cloneable placeholders,
// preserving their z-order.
func (n *NotesSlide) cloneMasterPlaceholders(masterPart *opc.Part) error {
	master := oxml.AsNotesMaster(masterPart.Element)
	spTree := n.element.SpTree()

	for _, elm := range master.SpTree().IterPhElms() {
		sp := oxml.AsShape(elm)
		ph := sp.Ph()
		if ph == nil {
			continue
		}
		phType, err := ph.Type().ToXML()
		if err != nil {
			continue
		}
		if !notesMasterCloneable[phType] {
			continue
		}
		id := spTree.NextShapeID()
		clone := oxml.NewPlaceholderSp(id, sp.ShapeName(), phType, ph.Idx(),
			ph.Orient(), ph.Sz())
		spTree.InsertElementBefore(clone.Element, "p:extLst")
	}
	return nil
}

// notesMasterPart returns the package's notes master, creating it from the
// bundled template when the presentation has none.
//
// A presentation created from the default template has no notes master until
// notes are first added, which is why this creates rather than erroring.
func (p *Package) notesMasterPart() (*opc.Part, error) {
	prsPart := p.PresentationPart()
	if part, err := prsPart.part.PartRelatedBy(opc.RT_NOTES_MASTER); err == nil {
		return part, nil
	}

	root, err := oxml.ParseXML(templates.NotesMasterXML)
	if err != nil {
		return nil, err
	}
	partname := opc.MustPackURI("/ppt/notesMasters/notesMaster1.xml")
	part := opc.NewXmlPart(partname, opc.CT_PML_NOTES_MASTER, root, p.pkg)
	p.pkg.AddPart(part)

	// The notes master needs its own theme part, or PowerPoint reports the file
	// as needing repair.
	themeRoot, err := oxml.ParseXML(templates.ThemeXML)
	if err != nil {
		return nil, err
	}
	themePartname := p.pkg.NextPartname("/ppt/theme/theme%d.xml")
	themePart := opc.NewXmlPart(themePartname, opc.CT_OFC_THEME, themeRoot, p.pkg)
	p.pkg.AddPart(themePart)
	part.RelateTo(themePart, opc.RT_THEME)

	// presentation.xml must list the notes master too. python-pptx writes only
	// the relationship, and Keynote then loses the speaker notes.
	rID := prsPart.part.RelateTo(part, opc.RT_NOTES_MASTER)
	(&oxml.CT_Presentation{Element: prsPart.part.Element}).SetNotesMasterID(rID)
	return part, nil
}

// HasNotesSlideStrict reports whether the slide already has a notes page,
// without creating one.
//
// NotesSlide creates on access, so this is the way to ask the question without
// changing the answer.
func (s *Slide) HasNotesSlideStrict() bool {
	_, err := s.part.part.PartRelatedBy(opc.RT_NOTES_SLIDE)
	return err == nil
}

// NotesMaster is the notes master, which defines the layout every notes page
// inherits.
type NotesMaster struct {
	part    *opc.Part
	element *oxml.Element
}

// Element returns the underlying `p:notesMaster` element.
func (m *NotesMaster) Element() *oxml.Element { return m.element }

// Part returns the notes master part.
func (m *NotesMaster) Part() *opc.Part { return m.part }

// Shapes returns the notes master's shapes.
func (m *NotesMaster) Shapes() *MasterShapes {
	return &MasterShapes{spTree: oxml.AsNotesMaster(m.element).SpTree()}
}

// NotesMaster returns the presentation's notes master, creating it from the
// default template when the presentation has none.
//
// The part is created on first use, as it is in python-pptx: a presentation
// with no speaker notes has no notes master, and adding one unconditionally
// would put a part into every file this library touches.
func (p *Presentation) NotesMaster() (*NotesMaster, error) {
	part, err := p.part.pkg.notesMasterPart()
	if err != nil {
		return nil, err
	}
	return &NotesMaster{part: part, element: part.Element}, nil
}
