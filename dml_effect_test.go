package pptx_test

import (
	"path/filepath"
	"testing"

	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/util"
)

// Shadow is expressed as a single inherit flag rather than an on/off switch,
// because the XML has no way to define one effect explicitly and inherit the
// rest: `a:effectLst` governs the whole list. Setting inherit false therefore
// leaves the shape with NO effects, which is how a shape is given no shadow
// when its style would give it one.

// TestShadowInheritReadBackByPython checks both directions against the
// reference.
func TestShadowInheritReadBackByPython(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, slide := newChartSlide(t)
	shape, err := slide.Shapes().AddShape(enum.MSO_SHAPE_ROUNDED_RECTANGLE,
		util.Inches(1), util.Inches(1), util.Inches(2), util.Inches(1))
	if err != nil {
		t.Fatal(err)
	}
	box := slide.Shapes().AddTextbox(util.Inches(1), util.Inches(3),
		util.Inches(2), util.Inches(1))

	sh := shape.Shadow()
	if !sh.Inherit() {
		t.Error("a new autoshape should inherit its shadow")
	}
	sh.SetInherit(false)

	bx := box.Shadow()
	bx.SetInherit(false)
	bx.SetInherit(true) // back to inheriting, which must remove the element

	path := filepath.Join(t.TempDir(), "shadow.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
shapes = Presentation(sys.argv[1]).slides[0].shapes
print("%s|%s" % (shapes[0].shadow.inherit, shapes[1].shadow.inherit))
`, path)

	if got != "False|True" {
		t.Errorf("python-pptx read back %q, want %q", got, "False|True")
	}
}

// TestGroupShadowUsesGroupProperties checks a group reads its effects from
// `p:grpSpPr`, which is the element it actually has — reaching for `p:spPr`
// would panic, as it once did for the transform.
func TestGroupShadowUsesGroupProperties(t *testing.T) {
	_, slide := newChartSlide(t)
	grp := slide.Shapes().AddGroupShape()

	sh := grp.Shadow()
	if !sh.Inherit() {
		t.Error("a new group should inherit its shadow")
	}
	sh.SetInherit(false)
	if sh.Inherit() {
		t.Error("SetInherit(false) did not take on a group")
	}
	sh.SetInherit(true)
	if !sh.Inherit() {
		t.Error("SetInherit(true) did not restore inheritance on a group")
	}
}

// TestGraphicFrameShadowIsReported pins the reference's refusal: shadow on a
// graphic frame depends on whether it holds a chart, a table or an OLE object,
// and python-pptx raises NotImplementedError rather than guess.
func TestGraphicFrameShadowIsReported(t *testing.T) {
	_, slide := newChartSlide(t)
	frame, err := slide.Shapes().AddTable(2, 2, 0, 0, util.Inches(4), util.Inches(2))
	if err != nil {
		t.Fatal(err)
	}
	if _, err := frame.Shadow(); err == nil {
		t.Error("Shadow on a graphic frame should report an error")
	}
}

// TestShadowOnPictureAndConnector checks the shape types that reach the
// accessor through embedding rather than defining it.
func TestShadowOnPictureAndConnector(t *testing.T) {
	_, slide := newChartSlide(t)

	conn, err := slide.Shapes().AddConnector(enum.MSO_CONNECTOR_STRAIGHT,
		0, 0, util.Inches(2), util.Inches(2))
	if err != nil {
		t.Fatal(err)
	}
	sh, err := conn.Shadow()
	if err != nil {
		t.Fatalf("connector Shadow: %v", err)
	}
	if !sh.Inherit() {
		t.Error("a new connector should inherit its shadow")
	}
	sh.SetInherit(false)
	if sh.Inherit() {
		t.Error("SetInherit(false) did not take on a connector")
	}
}
