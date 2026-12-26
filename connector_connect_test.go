package pptx_test

import (
	"path/filepath"
	"testing"

	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/util"
)

// A connector has no endpoint coordinates of its own: it has a bounding box and
// two flip flags, and its line runs between opposite corners. Moving an endpoint
// past the anchored one turns the box inside out, and the extent must stay
// non-negative or PowerPoint rejects the file. These tests pin that arithmetic
// against the reference rather than against my reading of it.

// TestConnectorEndpointMovesMatchPythonPptx drives the endpoints through the
// cases that flip the box and compares every intermediate state.
func TestConnectorEndpointMovesMatchPythonPptx(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	// Each step is (which endpoint, axis, new value in EMU).
	steps := []struct {
		endpoint string // "begin" or "end"
		axis     string // "x" or "y"
		value    int64
	}{
		{"begin", "x", 2 * 914400},
		{"begin", "x", 5 * 914400}, // past the end point: flips
		{"end", "x", 1 * 914400},   // back past the begin point: flips again
		{"begin", "y", 4 * 914400},
		{"end", "y", 0},
		{"end", "x", 6 * 914400},
		{"begin", "x", 0},
	}

	_, slide := newChartSlide(t)
	conn, err := slide.Shapes().AddConnector(enum.MSO_CONNECTOR_STRAIGHT,
		util.Inches(1), util.Inches(1), util.Inches(3), util.Inches(2))
	if err != nil {
		t.Fatal(err)
	}

	var got []string
	for _, s := range steps {
		switch s.endpoint + s.axis {
		case "beginx":
			conn.SetBeginX(util.Length(s.value))
		case "beginy":
			conn.SetBeginY(util.Length(s.value))
		case "endx":
			conn.SetEndX(util.Length(s.value))
		case "endy":
			conn.SetEndY(util.Length(s.value))
		}
		got = append(got, joinPy(
			int(conn.BeginX()), int(conn.BeginY()), int(conn.EndX()), int(conn.EndY())))
	}

	want := pyexec.Run(t, `
from pptx import Presentation
from pptx.enum.shapes import MSO_CONNECTOR
from pptx.util import Inches, Emu

prs = Presentation()
slide = prs.slides.add_slide(prs.slide_layouts[6])
conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                                  Inches(1), Inches(1), Inches(3), Inches(2))
steps = [("begin","x",2*914400), ("begin","x",5*914400), ("end","x",1*914400),
         ("begin","y",4*914400), ("end","y",0), ("end","x",6*914400),
         ("begin","x",0)]
out = []
for endpoint, axis, value in steps:
    setattr(conn, "%s_%s" % (endpoint, axis), Emu(value))
    out.append("|".join(str(int(v)) for v in
               (conn.begin_x, conn.begin_y, conn.end_x, conn.end_y)))
print("\n".join(out))
`)

	gotJoined := ""
	for i, line := range got {
		if i > 0 {
			gotJoined += "\n"
		}
		gotJoined += line
	}
	if gotJoined != want {
		t.Errorf("connector endpoints differ from python-pptx:\n--- go ---\n%s\n--- python ---\n%s",
			gotJoined, want)
	}
}

// TestConnectorAttachesToShape checks the attachment is recorded in the XML and
// the endpoint lands on the named connection point.
func TestConnectorAttachesToShape(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	prs, slide := newChartSlide(t)
	box1, err := slide.Shapes().AddShape(enum.MSO_SHAPE_RECTANGLE,
		util.Inches(1), util.Inches(1), util.Inches(2), util.Inches(1))
	if err != nil {
		t.Fatal(err)
	}
	box2, err := slide.Shapes().AddShape(enum.MSO_SHAPE_RECTANGLE,
		util.Inches(5), util.Inches(4), util.Inches(2), util.Inches(1))
	if err != nil {
		t.Fatal(err)
	}
	conn, err := slide.Shapes().AddConnector(enum.MSO_CONNECTOR_STRAIGHT,
		0, 0, util.Inches(1), util.Inches(1))
	if err != nil {
		t.Fatal(err)
	}

	// Point 3 is the right edge of box1; point 1 is the left edge of box2.
	if err := conn.BeginConnect(box1, 3); err != nil {
		t.Fatalf("BeginConnect: %v", err)
	}
	if err := conn.EndConnect(box2, 1); err != nil {
		t.Fatalf("EndConnect: %v", err)
	}

	path := filepath.Join(t.TempDir(), "connect.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatal(err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
shapes = Presentation(sys.argv[1]).slides[0].shapes
box1, box2, conn = shapes[0], shapes[1], shapes[2]
ns = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
cNv = conn._element.nvCxnSpPr.cNvCxnSpPr
st, end = cNv.find(ns+"stCxn"), cNv.find(ns+"endCxn")
print("%s,%s|%s,%s|%d,%d|%d,%d|%s|%s" % (
    st.get("id"), st.get("idx"), end.get("id"), end.get("idx"),
    conn.begin_x, conn.begin_y, conn.end_x, conn.end_y,
    box1.shape_id, box2.shape_id))
`, path)

	// begin lands on box1's right edge midpoint (3in, 1.5in);
	// end lands on box2's left edge midpoint (5in, 4.5in).
	want := "2,3|3,1|2743200,1371600|4572000,4114800|2|3"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestConnectorRejectsBadConnectionPoint checks the guard: an index PowerPoint
// cannot resolve makes the file fail to load, so it must not be written.
func TestConnectorRejectsBadConnectionPoint(t *testing.T) {
	_, slide := newChartSlide(t)
	box, err := slide.Shapes().AddShape(enum.MSO_SHAPE_RECTANGLE,
		0, 0, util.Inches(2), util.Inches(1))
	if err != nil {
		t.Fatal(err)
	}
	conn, err := slide.Shapes().AddConnector(enum.MSO_CONNECTOR_STRAIGHT,
		0, 0, util.Inches(1), util.Inches(1))
	if err != nil {
		t.Fatal(err)
	}

	if err := conn.BeginConnect(box, 4); err == nil {
		t.Error("connection point 4 should be rejected; the four sides are 0..3")
	}
	if err := conn.EndConnect(box, -1); err == nil {
		t.Error("connection point -1 should be rejected")
	}
}
