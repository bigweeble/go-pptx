package pptx

import (
	"fmt"
	"strconv"
	"strings"

	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/oxml"
)

// Ported from the Adjustment and AdjustmentCollection classes in
// pptx/shapes/autoshape.py.

// An adjustment corresponds to one of the small yellow diamond handles on an
// auto shape — the handle that sets a rounded rectangle's corner radius, or an
// arrow's head size. A shape type has a fixed number of them, each with a name
// and a default, and a shape carries an `a:gd` guide only for the ones that
// have been moved.

// adjustmentDenominator is the unit basis adjustment values are expressed on.
//
// Raw values are integers nominally spanning 0..100000, which the API presents
// as 0.0..1.0. Values outside that range are legal and meaningful for extreme
// shape proportions, so nothing is clamped.
const adjustmentDenominator = 100000.0

// guidesForPrst returns the default adjustment values for a preset geometry.
//
// The lookup is by prst rather than by MSO_SHAPE because a shape read back from
// a file carries only the preset name.
func guidesForPrst(prst string) []AdjustmentValue {
	for _, spec := range autoshapeTypes {
		if spec.PrstGeom == prst {
			return spec.Guides
		}
	}
	return nil
}

// adjustment is one adjustment handle's name, default and current value.
type adjustment struct {
	name   string
	defVal int
	// actual is the value from the shape's own `a:gd`, and -1 marks its
	// absence, since zero is a legitimate adjustment value.
	actual    int
	hasActual bool
}

// val returns the raw value to write, the actual one where the shape has it.
func (a *adjustment) val() int {
	if a.hasActual {
		return a.actual
	}
	return a.defVal
}

// AdjustmentCollection is an auto shape's adjustment handles.
type AdjustmentCollection struct {
	prstGeom    *oxml.CT_PresetGeometry2D
	adjustments []*adjustment
}

// Adjustments returns the shape's adjustment handles.
//
// A shape with no preset geometry — a text box, or a shape using custom
// geometry — has none, and the collection is empty rather than an error.
func (s *Shape_) Adjustments() *AdjustmentCollection {
	prstGeom := s.element.PrstGeom()
	if prstGeom == nil {
		return &AdjustmentCollection{}
	}

	prst, _ := prstGeom.Prst()
	defaults := guidesForPrst(prst)

	adjustments := make([]*adjustment, 0, len(defaults))
	byName := make(map[string]*adjustment, len(defaults))
	for _, d := range defaults {
		a := &adjustment{name: d.Name, defVal: d.Val}
		adjustments = append(adjustments, a)
		byName[d.Name] = a
	}

	// A guide whose name matches no adjustment is skipped rather than added:
	// the shape type defines which handles exist, and the XML may carry guides
	// for computed geometry that are not adjustments at all.
	for _, gd := range prstGeom.GdLst() {
		a, ok := byName[gd.Name()]
		if !ok {
			continue
		}
		if v, ok := parseGuideValue(gd.Fmla()); ok {
			a.actual, a.hasActual = v, true
		}
	}

	return &AdjustmentCollection{prstGeom: prstGeom, adjustments: adjustments}
}

// parseGuideValue reads the integer out of a guide formula such as "val 16200".
//
// Only the literal `val` form is an adjustment; a formula computing a value
// from others is geometry the shape type defines, not a handle a user moves.
func parseGuideValue(fmla string) (int, bool) {
	rest, ok := strings.CutPrefix(fmla, "val ")
	if !ok {
		return 0, false
	}
	v, err := strconv.Atoi(strings.TrimSpace(rest))
	if err != nil {
		return 0, false
	}
	return v, true
}

// Len returns the number of adjustment handles the shape has.
func (c *AdjustmentCollection) Len() int { return len(c.adjustments) }

// Name returns the name of the adjustment at idx, e.g. "adj1".
func (c *AdjustmentCollection) Name(idx int) (string, error) {
	if idx < 0 || idx >= len(c.adjustments) {
		return "", c.rangeError(idx)
	}
	return c.adjustments[idx].name, nil
}

// At returns the normalized value of the adjustment at idx.
//
// The value is the shape's own where it has one, and the shape type's default
// otherwise, so a shape that has never been adjusted still reports where its
// handles sit.
func (c *AdjustmentCollection) At(idx int) (float64, error) {
	if idx < 0 || idx >= len(c.adjustments) {
		return 0, c.rangeError(idx)
	}
	return float64(c.adjustments[idx].val()) / adjustmentDenominator, nil
}

// Set writes the normalized value of the adjustment at idx.
//
// Setting one value rewrites ALL of them into the XML. python-pptx does the
// same, and it is necessary: PowerPoint reads the guides positionally as well
// as by name, and a partial list leaves the unmentioned handles at whatever the
// renderer decides rather than at their defaults.
func (c *AdjustmentCollection) Set(idx int, value float64) error {
	if idx < 0 || idx >= len(c.adjustments) {
		return c.rangeError(idx)
	}
	c.adjustments[idx].actual = int(value * adjustmentDenominator)
	c.adjustments[idx].hasActual = true
	c.rewriteGuides()
	return nil
}

// rewriteGuides replaces the `a:gd` elements with one per adjustment.
func (c *AdjustmentCollection) rewriteGuides() {
	guides := make([]oxml.GuideValue, len(c.adjustments))
	for i, a := range c.adjustments {
		guides[i] = oxml.GuideValue{Name: a.name, Val: a.val()}
	}
	c.prstGeom.RewriteGuides(guides)
}

// rangeError reports an out-of-range index, naming the valid range.
func (c *AdjustmentCollection) rangeError(idx int) error {
	return &exc.ValueError{Msg: fmt.Sprintf(
		"adjustment index %d out of range; this shape has %d adjustments",
		idx, len(c.adjustments))}
}
