package oxml

import (
	"sort"

	"github.com/bigweeble/go-pptx/util"
)

// Ported from pptx/oxml/presentation.py.
//
// Element classes are zero-cost wrappers over *Element (spec §4.2). Each
// `_tag_seq` from the Python becomes a package-level slice, and each
// `successors=_tag_seq[n:]` becomes the same slice expression, so schema
// sequence order stays reviewable against the original.

// presentationSeq is CT_Presentation's child sequence, from the ECMA-376 schema.
var presentationSeq = []string{
	"p:sldMasterIdLst",
	"p:notesMasterIdLst",
	"p:handoutMasterIdLst",
	"p:sldIdLst",
	"p:sldSz",
	"p:notesSz",
}

// CT_Presentation is the `p:presentation` element, root of /ppt/presentation.xml.
type CT_Presentation struct{ *Element }

// SldMasterIdLst returns the `p:sldMasterIdLst` child, or nil.
func (e *CT_Presentation) SldMasterIdLst() *CT_SlideMasterIdList {
	if n := e.Find("p:sldMasterIdLst"); n != nil {
		return &CT_SlideMasterIdList{n}
	}
	return nil
}

// GetOrAddSldMasterIdLst returns the `p:sldMasterIdLst` child, adding it if absent.
func (e *CT_Presentation) GetOrAddSldMasterIdLst() *CT_SlideMasterIdList {
	return &CT_SlideMasterIdList{e.GetOrAdd("p:sldMasterIdLst", presentationSeq[1:]...)}
}

// SetNotesMasterID makes rID the presentation's one `p:notesMasterId`, adding
// the `p:notesMasterIdLst` around it if absent.
func (e *CT_Presentation) SetNotesMasterID(rID string) {
	lst := e.GetOrAdd("p:notesMasterIdLst", presentationSeq[2:]...)
	lst.RemoveAll("p:notesMasterId")
	lst.AddChild("p:notesMasterId").SetAttr("r:id", rID)
}

// SldIdLst returns the `p:sldIdLst` child, or nil.
func (e *CT_Presentation) SldIdLst() *CT_SlideIdList {
	if n := e.Find("p:sldIdLst"); n != nil {
		return &CT_SlideIdList{n}
	}
	return nil
}

// GetOrAddSldIdLst returns the `p:sldIdLst` child, adding it if absent.
func (e *CT_Presentation) GetOrAddSldIdLst() *CT_SlideIdList {
	return &CT_SlideIdList{e.GetOrAdd("p:sldIdLst", presentationSeq[4:]...)}
}

// SldSz returns the `p:sldSz` child, or nil.
func (e *CT_Presentation) SldSz() *CT_SlideSize {
	if n := e.Find("p:sldSz"); n != nil {
		return &CT_SlideSize{n}
	}
	return nil
}

// GetOrAddSldSz returns the `p:sldSz` child, adding it if absent.
func (e *CT_Presentation) GetOrAddSldSz() *CT_SlideSize {
	return &CT_SlideSize{e.GetOrAdd("p:sldSz", presentationSeq[5:]...)}
}

// CT_SlideId is a `p:sldId` element referencing a slide part.
type CT_SlideId struct{ *Element }

// ID is the required `id` attribute.
func (e *CT_SlideId) ID() int { return ST_SlideId.FromXML(e.MustGet("id")) }

// SetID sets the `id` attribute.
func (e *CT_SlideId) SetID(v int) { e.SetAttr("id", ST_SlideId.ToXML(v)) }

// RID is the required `r:id` attribute.
func (e *CT_SlideId) RID() string { return e.MustGet("r:id") }

// SetRID sets the `r:id` attribute.
func (e *CT_SlideId) SetRID(v string) { e.SetAttr("r:id", v) }

// CT_SlideIdList is a `p:sldIdLst` element listing the presentation's slides.
type CT_SlideIdList struct{ *Element }

// SldIdLst returns the `p:sldId` children in document order.
func (e *CT_SlideIdList) SldIdLst() []*CT_SlideId {
	nodes := e.FindAll("p:sldId")
	out := make([]*CT_SlideId, 0, len(nodes))
	for _, n := range nodes {
		out = append(out, &CT_SlideId{n})
	}
	return out
}

// AddSldId appends a `p:sldId` referencing rID, assigning the next slide ID.
func (e *CT_SlideIdList) AddSldId(rID string) *CT_SlideId {
	sldID := &CT_SlideId{e.AddChild("p:sldId")}
	sldID.SetID(e.nextID())
	sldID.SetRID(rID)
	return sldID
}

// Slide IDs are constrained by the schema to this range.
const (
	minSlideID = 256
	maxSlideID = 2147483647
)

// nextID returns the next available slide ID.
//
// Ported from CT_SlideIdList._next_id: one past the highest in use, which
// minimizes the chance of reusing a deleted slide's id. If that would overflow
// the schema maximum, it falls back to the lowest unused id at or above 256.
func (e *CT_SlideIdList) nextID() int {
	var used []int
	for _, s := range e.XPathStrings("./p:sldId/@id") {
		used = append(used, mustAtoi(s))
	}

	max := minSlideID - 1
	for _, id := range used {
		if id > max {
			max = id
		}
	}
	if simpleNext := max + 1; simpleNext <= maxSlideID {
		return simpleNext
	}

	valid := used[:0:0]
	for _, id := range used {
		if id >= minSlideID && id <= maxSlideID {
			valid = append(valid, id)
		}
	}
	sort.Ints(valid)
	if len(valid) == 0 {
		return minSlideID
	}
	for i, usedID := range valid {
		if candidate := minSlideID + i; candidate != usedID {
			return candidate
		}
	}
	return minSlideID + len(valid)
}

// CT_SlideMasterIdList is a `p:sldMasterIdLst` element.
type CT_SlideMasterIdList struct{ *Element }

// SldMasterIdLst returns the `p:sldMasterId` children in document order.
func (e *CT_SlideMasterIdList) SldMasterIdLst() []*CT_SlideMasterIdListEntry {
	nodes := e.FindAll("p:sldMasterId")
	out := make([]*CT_SlideMasterIdListEntry, 0, len(nodes))
	for _, n := range nodes {
		out = append(out, &CT_SlideMasterIdListEntry{n})
	}
	return out
}

// CT_SlideMasterIdListEntry is a `p:sldMasterId` element.
type CT_SlideMasterIdListEntry struct{ *Element }

// RID is the required `r:id` attribute.
func (e *CT_SlideMasterIdListEntry) RID() string { return e.MustGet("r:id") }

// SetRID sets the `r:id` attribute.
func (e *CT_SlideMasterIdListEntry) SetRID(v string) { e.SetAttr("r:id", v) }

// CT_SlideSize is a `p:sldSz` element carrying the presentation's slide size.
type CT_SlideSize struct{ *Element }

// CX is the required `cx` (width) attribute.
func (e *CT_SlideSize) CX() util.Length { return ST_SlideSizeCoordinate.FromXML(e.MustGet("cx")) }

// SetCX sets the `cx` attribute.
func (e *CT_SlideSize) SetCX(v util.Length) { e.SetAttr("cx", ST_SlideSizeCoordinate.ToXML(v)) }

// CY is the required `cy` (height) attribute.
func (e *CT_SlideSize) CY() util.Length { return ST_SlideSizeCoordinate.FromXML(e.MustGet("cy")) }

// SetCY sets the `cy` attribute.
func (e *CT_SlideSize) SetCY(v util.Length) { e.SetAttr("cy", ST_SlideSizeCoordinate.ToXML(v)) }
