package oxml

import (
	"fmt"

	"github.com/bigweeble/go-pptx/util"
)

// Ported from pptx/oxml/shapes/picture.py.

// CT_Picture is a `p:pic` element.
type CT_Picture struct{ BaseShapeElement }

// AsPicture wraps a `p:pic` element.
func AsPicture(e *Element) *CT_Picture { return &CT_Picture{BaseShapeElement{e}} }

// NvPicPr returns the required `p:nvPicPr` child.
func (e *CT_Picture) NvPicPr() *Element { return e.MustFind("p:nvPicPr") }

// BlipFill returns the required `p:blipFill` child.
func (e *CT_Picture) BlipFill() *CT_BlipFillProperties {
	return AsBlipFill(e.MustFind("p:blipFill"))
}

// Blip returns the `a:blip` referencing the image part, or nil.
func (e *CT_Picture) Blip() *CT_Blip { return e.BlipFill().Blip() }

// SrcRect returns the crop rectangle, or nil when the picture is uncropped.
func (e *CT_Picture) SrcRect() *CT_RelativeRect { return e.BlipFill().SrcRect() }

// Crop sets the picture's crop insets as fractions of the original size.
func (e *CT_Picture) Crop(left, top, right, bottom float64) {
	e.BlipFill().Crop(left, top, right, bottom)
}

// Desc is the `descr` attribute — the picture's alt text.
func (e *CT_Picture) Desc() string {
	return e.NvPicPr().MustFind("p:cNvPr").GetDefault("descr", "")
}

// SetDesc sets the `descr` attribute.
func (e *CT_Picture) SetDesc(v string) {
	e.NvPicPr().MustFind("p:cNvPr").SetAttr("descr", v)
}

// NewPic returns a new `p:pic` element referencing an image by relationship id.
func NewPic(shapeID int, name, desc, rID string, x, y, cx, cy util.Length) *CT_Picture {
	xml := fmt.Sprintf(`<p:pic %s>
  <p:nvPicPr>
    <p:cNvPr id="%d" name="%s" descr="%s"/>
    <p:cNvPicPr>
      <a:picLocks noChangeAspect="1"/>
    </p:cNvPicPr>
    <p:nvPr/>
  </p:nvPicPr>
  <p:blipFill>
    <a:blip r:embed="%s"/>
    <a:stretch>
      <a:fillRect/>
    </a:stretch>
  </p:blipFill>
  <p:spPr>
    <a:xfrm>
      <a:off x="%d" y="%d"/>
      <a:ext cx="%d" cy="%d"/>
    </a:xfrm>
    <a:prstGeom prst="rect">
      <a:avLst/>
    </a:prstGeom>
  </p:spPr>
</p:pic>`, NSDecls("a", "p", "r"), shapeID, escapeAttr(name), escapeAttr(desc),
		escapeAttr(rID), int64(x), int64(y), int64(cx), int64(cy))

	return AsPicture(mustParseFragment(xml))
}

// AddPic appends a new `p:pic` to a shape tree and returns it.
func (e *CT_GroupShape) AddPic(shapeID int, name, desc, rID string, x, y, cx, cy util.Length) *CT_Picture {
	pic := NewPic(shapeID, name, desc, rID, x, y, cx, cy)
	e.InsertElementBefore(pic.Element, "p:extLst")
	return pic
}

// NewVideoPic returns a new `p:pic` displaying a video.
//
// Three relationships are involved and they are not interchangeable: videoRID
// links the video for playback, mediaRID embeds it via the p14 extension that
// PowerPoint 2010 and later require, and posterFrameRID is the still image
// shown before play. The hlinkClick with action "ppaction://media" is what makes
// PowerPoint treat the picture as playable rather than as a plain image.
func NewVideoPic(shapeID int, name, videoRID, mediaRID, posterFrameRID string,
	x, y, cx, cy util.Length) *CT_Picture {

	xml := fmt.Sprintf(`<p:pic %s>
  <p:nvPicPr>
    <p:cNvPr id="%d" name="%s">
      <a:hlinkClick r:id="" action="ppaction://media"/>
    </p:cNvPr>
    <p:cNvPicPr>
      <a:picLocks noChangeAspect="1"/>
    </p:cNvPicPr>
    <p:nvPr>
      <a:videoFile r:link="%s"/>
      <p:extLst>
        <p:ext uri="{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}">
          <p14:media xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" r:embed="%s"/>
        </p:ext>
      </p:extLst>
    </p:nvPr>
  </p:nvPicPr>
  <p:blipFill>
    <a:blip r:embed="%s"/>
    <a:stretch>
      <a:fillRect/>
    </a:stretch>
  </p:blipFill>
  <p:spPr>
    <a:xfrm>
      <a:off x="%d" y="%d"/>
      <a:ext cx="%d" cy="%d"/>
    </a:xfrm>
    <a:prstGeom prst="rect">
      <a:avLst/>
    </a:prstGeom>
  </p:spPr>
</p:pic>`, NSDecls("a", "p", "r"), shapeID, escapeAttr(name),
		escapeAttr(videoRID), escapeAttr(mediaRID), escapeAttr(posterFrameRID),
		int64(x), int64(y), int64(cx), int64(cy))

	return AsPicture(mustParseFragment(xml))
}

// AddVideoPic appends a video picture to a shape tree.
func (e *CT_GroupShape) AddVideoPic(shapeID int, name, videoRID, mediaRID, posterFrameRID string,
	x, y, cx, cy util.Length) *CT_Picture {
	pic := NewVideoPic(shapeID, name, videoRID, mediaRID, posterFrameRID, x, y, cx, cy)
	e.InsertElementBefore(pic.Element, "p:extLst")
	return pic
}

// HasVideo reports whether this picture displays a video rather than a still.
func (e *CT_Picture) HasVideo() bool {
	return len(e.XPath("./p:nvPicPr/p:nvPr/a:videoFile")) > 0
}

// NewPlaceholderPic returns a `p:pic` suitable for replacing a picture
// placeholder.
//
// Ported from CT_Picture.new_ph_pic. The distinguishing feature is what it does
// NOT have: no `a:xfrm`, so the picture keeps inheriting its position and size
// from the layout placeholder instead of freezing them at whatever they resolve
// to at insertion time. The `p:ph` is moved across separately by the caller.
func NewPlaceholderPic(shapeID int, name, desc, rID string) *CT_Picture {
	xml := fmt.Sprintf(`<p:pic %s>
  <p:nvPicPr>
    <p:cNvPr id="%d" name="%s" descr="%s"/>
    <p:cNvPicPr>
      <a:picLocks noGrp="1" noChangeAspect="1"/>
    </p:cNvPicPr>
    <p:nvPr/>
  </p:nvPicPr>
  <p:blipFill>
    <a:blip r:embed="%s"/>
    <a:stretch>
      <a:fillRect/>
    </a:stretch>
  </p:blipFill>
  <p:spPr/>
</p:pic>`, NSDecls("p", "a", "r"), shapeID, escapeAttr(name), escapeAttr(desc), rID)
	return AsPicture(mustParseFragment(xml))
}
