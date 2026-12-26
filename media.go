package pptx

import (
	"crypto/sha1"
	"encoding/hex"
	"fmt"
	"os"
	"path/filepath"

	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/opc"
	"github.com/bigweeble/go-pptx/oxml"
	"github.com/bigweeble/go-pptx/templates"
	"github.com/bigweeble/go-pptx/util"
)

// Ported from pptx/media.py and the movie portions of pptx/shapes/shapetree.py.

// defaultVideoMIMEType is used when the caller names none.
//
// python-pptx does not interrogate the file for its type, and notes that this
// generic value works in practice.
const defaultVideoMIMEType = "video/unknown"

// Video is a video file to be embedded in a presentation.
type Video struct {
	blob     []byte
	mimeType string
	filename string
}

// VideoFromFile loads a video from disk.
//
// mimeType may be empty, in which case a generic value is used. The file is not
// inspected: python-pptx does not either, and stating the real type (e.g.
// "video/mp4") gives PowerPoint the best chance of playing it.
func VideoFromFile(path, mimeType string) (*Video, error) {
	blob, err := os.ReadFile(path)
	if err != nil {
		return nil, fmt.Errorf("pptx: reading video %q: %w", path, err)
	}
	return VideoFromBlob(blob, filepath.Base(path), mimeType), nil
}

// VideoFromBlob wraps in-memory video bytes.
func VideoFromBlob(blob []byte, filename, mimeType string) *Video {
	if mimeType == "" {
		mimeType = defaultVideoMIMEType
	}
	return &Video{blob: blob, mimeType: mimeType, filename: filename}
}

// Blob returns the video bytes.
func (v *Video) Blob() []byte { return v.blob }

// ContentType returns the video's MIME type.
func (v *Video) ContentType() string { return v.mimeType }

// Ext returns the video's filename extension, "vid" when it has none.
//
// Ported from Video.ext, which falls back to a generic extension so the part
// still gets a sensible name.
func (v *Video) Ext() string {
	ext := filepath.Ext(v.filename)
	if ext == "" {
		return "vid"
	}
	return ext[1:]
}

// SHA1 returns the hex digest of the video bytes, used to reuse a media part
// for a video already in the package.
func (v *Video) SHA1() string {
	sum := sha1.Sum(v.blob)
	return hex.EncodeToString(sum[:])
}

// getOrAddMediaPart returns the package's part for this video, adding one only
// when an identical video is not already present.
func (p *Package) getOrAddMediaPart(video *Video) *opc.Part {
	sha := video.SHA1()
	for _, part := range p.pkg.IterParts() {
		if part.ContentType != video.ContentType() || part.Element != nil {
			continue
		}
		sum := sha1.Sum(part.Blob_)
		if hex.EncodeToString(sum[:]) == sha {
			return part
		}
	}

	partname := p.pkg.NextPartname("/ppt/media/media%d." + video.Ext())
	part := opc.NewPart(partname, video.ContentType(), video.blob, p.pkg)
	p.pkg.AddPart(part)
	return part
}

// MovieOptions carries the optional arguments to AddMovie.
type MovieOptions struct {
	// PosterFrame is an image shown before the video plays. When absent, the
	// default loudspeaker image is used — a poster frame cannot be extracted
	// from the video itself.
	PosterFrame string
	// PosterFrameBlob is PosterFrame's in-memory equivalent.
	PosterFrameBlob []byte
	// MIMEType names the video's type, e.g. "video/mp4".
	MIMEType string
}

// AddMovie adds a video to the slide, displayed as a poster frame with play
// controls.
//
// Unlike AddPicture, the size must be given: no dimension can be derived from a
// video file without decoding it.
func (s *SlideShapes) AddMovie(moviePath string, left, top, width, height util.Length, opts *MovieOptions) (*Movie, error) {
	if opts == nil {
		opts = &MovieOptions{}
	}
	video, err := VideoFromFile(moviePath, opts.MIMEType)
	if err != nil {
		return nil, err
	}
	return s.addMovie(video, left, top, width, height, opts)
}

// AddMovieFromBytes adds an in-memory video to the slide.
func (s *SlideShapes) AddMovieFromBytes(blob []byte, filename string, left, top, width, height util.Length, opts *MovieOptions) (*Movie, error) {
	if opts == nil {
		opts = &MovieOptions{}
	}
	video := VideoFromBlob(blob, filename, opts.MIMEType)
	return s.addMovie(video, left, top, width, height, opts)
}

func (s *SlideShapes) addMovie(video *Video, left, top, width, height util.Length, opts *MovieOptions) (*Movie, error) {
	if s.part == nil {
		return nil, &exc.ValueError{Msg: "movies can only be added to a slide"}
	}
	pkg := s.part.pkg

	mediaPart := pkg.getOrAddMediaPart(video)
	// The same media part is referenced twice, by two different relationship
	// types: RT_VIDEO for playback and RT_MEDIA for the p14 embed extension.
	// PowerPoint needs both.
	videoRID := s.part.part.RelateTo(mediaPart, opc.RT_VIDEO)
	mediaRID := s.part.part.RelateTo(mediaPart, opc.RT_MEDIA)

	posterImage, err := moviePosterFrame(opts)
	if err != nil {
		return nil, err
	}
	posterPart, err := pkg.getOrAddImagePart(posterImage)
	if err != nil {
		return nil, err
	}
	posterRID := s.part.part.RelateTo(posterPart.Part(), opc.RT_IMAGE)

	id := s.nextShapeID()
	pic := s.spTree.AddVideoPic(id, nextName("Movie", id),
		videoRID, mediaRID, posterRID, left, top, width, height)

	// Without a p:video timing entry the video appears but has no play
	// controls, which looks like a broken shape rather than a video.
	s.part.Slide().element.AddVideoTiming(id)

	return &Movie{baseShape: baseShape{
		element: &oxml.BaseShapeElement{Element: pic.Element}, part: s.part,
	}}, nil
}

// moviePosterFrame returns the still image shown before the video plays.
func moviePosterFrame(opts *MovieOptions) (*Image, error) {
	switch {
	case len(opts.PosterFrameBlob) > 0:
		return ImageFromBlob(opts.PosterFrameBlob, "poster.png")
	case opts.PosterFrame != "":
		return ImageFromFile(opts.PosterFrame)
	}
	return ImageFromBlob(templates.SpeakerPNG, "speaker.png")
}

// Movie is a video shape on a slide.
//
// A movie is a `p:pic` like a picture, distinguished by carrying a video file
// reference; Picture and Movie are separate types because their APIs diverge.
type Movie struct{ baseShape }

// ShapeType reports a media shape.
func (m *Movie) ShapeType() enum.MSO_SHAPE_TYPE { return enum.MSO_SHAPE_TYPE_MEDIA }

// MediaType reports the kind of media, always MOVIE for a Movie.
//
// python-pptx returns a PP_MEDIA_TYPE member here rather than a string, and
// callers switch on it, so the port does the same.
func (m *Movie) MediaType() enum.PP_MEDIA_TYPE { return enum.PP_MEDIA_TYPE_MOVIE }

// PosterFrameRID returns the relationship id of the poster-frame image.
func (m *Movie) PosterFrameRID() string {
	blip := oxml.AsPicture(m.element.Element).Blip()
	if blip == nil {
		return ""
	}
	return blip.REmbed()
}

// VideoRID returns the relationship id linking the video for playback.
func (m *Movie) VideoRID() string {
	nodes := m.element.XPathStrings("./p:nvPicPr/p:nvPr/a:videoFile/@r:link")
	if len(nodes) == 0 {
		return ""
	}
	return nodes[0]
}

// PosterFrame returns the still image shown before the video plays, or nil when
// the movie has none, which is uncommon.
func (m *Movie) PosterFrame() (*Image, error) {
	rID := m.PosterFrameRID()
	if rID == "" {
		return nil, nil
	}
	return relatedImage(m.part, rID)
}

// Line returns the movie's outline, which is how it is given a border.
func (m *Movie) Line() *LineFormat { return &LineFormat{spPr: m.element.SpPr()} }

// Crop returns the movie's crop insets as fractions of the original frame.
func (m *Movie) Crop() (left, top, right, bottom float64) { return cropOf(m.element.Element) }

// SetCrop sets the movie's crop insets as fractions of the original frame.
func (m *Movie) SetCrop(left, top, right, bottom float64) {
	oxml.AsPicture(m.element.Element).Crop(left, top, right, bottom)
}
