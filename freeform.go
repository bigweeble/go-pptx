package pptx

import (
	"math"

	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/util"
)

// Ported from pptx/shapes/freeform.py.

// drawingOpKind distinguishes the pen operations a freeform path can hold.
type drawingOpKind uint8

const (
	opMoveTo drawingOpKind = iota
	opLineTo
	opClose
)

// drawingOp is one pen operation in local coordinates.
type drawingOp struct {
	kind drawingOpKind
	x, y float64
}

// FreeformBuilder accumulates pen operations and turns them into a freeform
// shape.
//
// Coordinates are in a local system of the caller's choosing; the scale
// arguments convert them to EMU. That indirection is the point of the builder:
// it lets a caller draw in pixels, points or arbitrary units and place the
// result anywhere on the slide, as many times as they like.
type FreeformBuilder struct {
	shapes         *baseGroupShapes
	startX, startY float64
	xScale, yScale float64
	ops            []drawingOp
}

// BuildFreeform starts a freeform shape at the given local start point.
//
// scaleX and scaleY convert local units to EMU. Passing util.Inches(1) as both
// means one local unit is one inch.
func (s *baseGroupShapes) BuildFreeform(startX, startY float64, scaleX, scaleY util.Length) *FreeformBuilder {
	return &FreeformBuilder{
		shapes: s,
		startX: startX,
		startY: startY,
		xScale: float64(scaleX),
		yScale: float64(scaleY),
	}
}

// MoveTo lifts the pen and repositions it, starting a new outline.
func (b *FreeformBuilder) MoveTo(x, y float64) *FreeformBuilder {
	b.ops = append(b.ops, drawingOp{kind: opMoveTo, x: x, y: y})
	return b
}

// LineTo draws a straight line to the given point.
func (b *FreeformBuilder) LineTo(x, y float64) *FreeformBuilder {
	b.ops = append(b.ops, drawingOp{kind: opLineTo, x: x, y: y})
	return b
}

// AddLineSegments draws a line through each vertex in turn, optionally closing
// the figure back to the start point.
func (b *FreeformBuilder) AddLineSegments(vertices [][2]float64, closeShape bool) *FreeformBuilder {
	for _, v := range vertices {
		b.LineTo(v[0], v[1])
	}
	if closeShape {
		b.ops = append(b.ops, drawingOp{kind: opClose})
	}
	return b
}

// ShapeOffsetX is the leftmost extent of the drawing in local coordinates.
//
// The bounding box need not start at the local origin, so this is what the
// shape's own coordinate system is offset by.
func (b *FreeformBuilder) ShapeOffsetX() float64 {
	minX := b.startX
	for _, op := range b.ops {
		if op.kind == opClose {
			continue
		}
		minX = math.Min(minX, op.x)
	}
	return minX
}

// ShapeOffsetY is the topmost extent of the drawing in local coordinates.
func (b *FreeformBuilder) ShapeOffsetY() float64 {
	minY := b.startY
	for _, op := range b.ops {
		if op.kind == opClose {
			continue
		}
		minY = math.Min(minY, op.y)
	}
	return minY
}

// dx and dy are the drawing's extents in local coordinates.
func (b *FreeformBuilder) dx() float64 {
	minX, maxX := b.startX, b.startX
	for _, op := range b.ops {
		if op.kind == opClose {
			continue
		}
		minX = math.Min(minX, op.x)
		maxX = math.Max(maxX, op.x)
	}
	return maxX - minX
}

func (b *FreeformBuilder) dy() float64 {
	minY, maxY := b.startY, b.startY
	for _, op := range b.ops {
		if op.kind == opClose {
			continue
		}
		minY = math.Min(minY, op.y)
		maxY = math.Max(maxY, op.y)
	}
	return maxY - minY
}

// ConvertToShape adds the accumulated drawing as a freeform shape to the slide
// or group the builder came from, positioned with the local origin at
// (originX, originY).
//
// May be called more than once to place the same geometry in several locations.
func (b *FreeformBuilder) ConvertToShape(originX, originY util.Length) (*Shape_, error) {
	if len(b.ops) == 0 {
		return nil, &exc.ValueError{Msg: "freeform has no drawing operations"}
	}

	// Local extents scale to EMU; the shape's position is the drawing's own
	// offset plus the caller's origin.
	width := util.Length(roundHalfEvenF(b.dx() * b.xScale))
	height := util.Length(roundHalfEvenF(b.dy() * b.yScale))
	left := util.Length(roundHalfEvenF(b.ShapeOffsetX()*b.xScale)) + originX
	top := util.Length(roundHalfEvenF(b.ShapeOffsetY()*b.yScale)) + originY

	id := b.shapes.nextShapeID()
	sp := b.shapes.spTree.AddFreeformSp(id, nextName("Freeform", id),
		left, top, width, height)
	b.shapes.spTree.RecalculateExtents()

	// Path coordinates are relative to the shape's bounding box, not the local
	// origin, so every point is translated by the shape offset.
	path := sp.AddPath(width, height)
	sx, sy := b.localToShape(b.startX, b.startY)
	path.AddMoveTo(sx, sy)

	for _, op := range b.ops {
		switch op.kind {
		case opMoveTo:
			x, y := b.localToShape(op.x, op.y)
			path.AddMoveTo(x, y)
		case opLineTo:
			x, y := b.localToShape(op.x, op.y)
			path.AddLnTo(x, y)
		case opClose:
			path.AddClose()
		}
	}

	return &Shape_{element: sp, part: b.shapes.part}, nil
}

// localToShape converts a local point to shape coordinates, scaled to EMU.
func (b *FreeformBuilder) localToShape(x, y float64) (util.Length, util.Length) {
	sx := util.Length(roundHalfEvenF((x - b.ShapeOffsetX()) * b.xScale))
	sy := util.Length(roundHalfEvenF((y - b.ShapeOffsetY()) * b.yScale))
	return sx, sy
}

// roundHalfEvenF rounds to the nearest integer with ties to even, matching
// Python's round() as python-pptx uses it throughout the freeform maths.
func roundHalfEvenF(f float64) int64 { return int64(math.RoundToEven(f)) }

// FreeformShape reports whether the shape was built from custom geometry.
func (s *Shape_) IsFreeform() bool { return s.element.HasCustomGeometry() }
