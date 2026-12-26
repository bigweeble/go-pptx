package pptx_test

import (
	"path/filepath"
	"testing"

	pptx "github.com/bigweeble/go-pptx"
	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/internal/fontmetrics"
	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/util"
)

// TestAddOleObject embeds an xlsx file and has python-pptx read it back.
func TestAddOleObject(t *testing.T) {
	prs, slide := newChartSlide(t)

	// Any bytes will do as the embedded payload; PowerPoint stores it opaquely.
	payload := []byte("PK\x03\x04 fake workbook bytes")

	frame, err := slide.Shapes().AddOleObjectFromBytes(payload,
		pptx.ProgIDOf(enum.PROG_ID_XLSX), util.Inches(1), util.Inches(1), nil)
	if err != nil {
		t.Fatalf("AddOleObjectFromBytes: %v", err)
	}
	if !frame.HasOleObject() {
		t.Fatal("frame does not report an OLE object")
	}
	of := frame.OleFormat()
	if of == nil {
		t.Fatal("frame has no OLE format")
	}
	if got := of.ProgID(); got != "Excel.Sheet.12" {
		t.Errorf("progId = %q, want %q", got, "Excel.Sheet.12")
	}
	if !of.ShowAsIcon() {
		t.Error("OLE object should be shown as an icon")
	}
	// The PROG_ID member supplies the default icon size.
	if w := frame.Width(); w == nil || *w != util.Length(965200) {
		t.Errorf("frame width = %v, want 965200 EMU (the PROG_ID default)", w)
	}

	path := filepath.Join(t.TempDir(), "ole.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys, zipfile
from pptx import Presentation
prs = Presentation(sys.argv[1])
sh = prs.slides[0].shapes[0]
names = sorted(n for n in zipfile.ZipFile(sys.argv[1]).namelist() if "embeddings" in n)
print("%s|%s|%s" % (str(sh.shape_type), sh.ole_format.prog_id, ";".join(names)))
`, path)

	want := "EMBEDDED_OLE_OBJECT (7)|Excel.Sheet.12|ppt/embeddings/Microsoft_Excel_Sheet1.xlsx"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestAddOleObjectGenericProgID checks a non-PROG_ID prog id gets the generic
// icon and a .bin part.
func TestAddOleObjectGenericProgID(t *testing.T) {
	prs, slide := newChartSlide(t)

	_, err := slide.Shapes().AddOleObjectFromBytes([]byte("payload"),
		"Adobe.Exchange.7", util.Inches(1), util.Inches(1), nil)
	if err != nil {
		t.Fatalf("AddOleObjectFromBytes: %v", err)
	}

	path := filepath.Join(t.TempDir(), "ole-generic.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys, zipfile
from pptx import Presentation
sh = Presentation(sys.argv[1]).slides[0].shapes[0]
names = sorted(n for n in zipfile.ZipFile(sys.argv[1]).namelist() if "embeddings" in n)
print("%s|%s" % (sh.ole_format.prog_id, ";".join(names)))
`, path)

	want := "Adobe.Exchange.7|ppt/embeddings/oleObject1.bin"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestAddMovie adds a video and checks python-pptx sees a media shape with play
// controls wired up.
func TestAddMovie(t *testing.T) {
	prs, slide := newChartSlide(t)

	movie, err := slide.Shapes().AddMovieFromBytes(
		[]byte("fake mp4 bytes"), "clip.mp4",
		util.Inches(1), util.Inches(1), util.Inches(4), util.Inches(3),
		&pptx.MovieOptions{MIMEType: "video/mp4"})
	if err != nil {
		t.Fatalf("AddMovieFromBytes: %v", err)
	}
	if movie.ShapeType() != enum.MSO_SHAPE_TYPE_MEDIA {
		t.Errorf("shape type = %v, want MEDIA", movie.ShapeType())
	}
	if movie.MediaType() != enum.PP_MEDIA_TYPE_MOVIE {
		t.Errorf("media type = %v, want MOVIE", movie.MediaType())
	}
	if movie.VideoRID() == "" {
		t.Error("movie has no video relationship")
	}
	if movie.PosterFrameRID() == "" {
		t.Error("movie has no poster frame")
	}

	path := filepath.Join(t.TempDir(), "movie.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys, zipfile
from pptx import Presentation
prs = Presentation(sys.argv[1])
sh = prs.slides[0].shapes[0]
z = zipfile.ZipFile(sys.argv[1])
media = sorted(n for n in z.namelist() if n.startswith("ppt/media/media"))
slide_xml = z.read("ppt/slides/slide1.xml").decode()
print("%s|%s|%s|%s" % (
    str(sh.shape_type), sh.media_type, ";".join(media),
    "has-timing" if "<p:video" in slide_xml else "no-timing"))
`, path)

	want := "MEDIA (16)|MOVIE (3)|ppt/media/media1.mp4|has-timing"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestMovieShapeFactory checks a movie read back from a file is recognized as a
// Movie rather than a Picture, since both are p:pic elements.
func TestMovieShapeFactory(t *testing.T) {
	prs, slide := newChartSlide(t)

	if _, err := slide.Shapes().AddMovieFromBytes([]byte("v"), "a.mp4",
		0, 0, util.Inches(2), util.Inches(2), nil); err != nil {
		t.Fatalf("AddMovieFromBytes: %v", err)
	}

	path := filepath.Join(t.TempDir(), "movie2.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	reopened, err := pptx.Open(path)
	if err != nil {
		t.Fatalf("Open: %v", err)
	}
	shape := reopened.Slides().At(0).Shapes().At(0)
	if _, ok := shape.(*pptx.Movie); !ok {
		t.Errorf("reopened shape is %T, want *pptx.Movie", shape)
	}
}

// TestFontMetricsAgainstSystemFont checks the TTF parser reads a real installed
// font and produces sane measurements.
func TestFontMetricsAgainstSystemFont(t *testing.T) {
	family := firstAvailableFont(t)

	font, err := fontmetrics.Load(family, false, false)
	if err != nil {
		t.Fatalf("Load(%s): %v", family, err)
	}

	// Width must grow with both string length and point size.
	w1 := font.TextWidth("M", 18)
	w2 := font.TextWidth("MM", 18)
	if w2 <= w1 {
		t.Errorf("two glyphs (%v) not wider than one (%v)", w2, w1)
	}
	if big := font.TextWidth("M", 36); big <= w1*1.9 {
		t.Errorf("doubling point size gave %v, expected about %v", big, w1*2)
	}
	if lh := font.LineHeight(18); lh <= 0 {
		t.Errorf("line height = %v, want positive", lh)
	}
	// A space is narrower than a capital M in every reasonable font.
	if font.TextWidth(" ", 18) >= w1 {
		t.Error("space measured at least as wide as 'M'")
	}
}

// firstAvailableFont returns a font family present on this machine.
func firstAvailableFont(t *testing.T) string {
	t.Helper()
	for _, family := range []string{
		"Calibri", "Helvetica", "Arial", "DejaVu Sans", "Liberation Sans",
		"Times New Roman", "Verdana",
	} {
		if pptx.FontIsInstalled(family, false, false) {
			return family
		}
	}
	t.Skip("no known font family installed on this machine")
	return ""
}

// TestFitTextShrinksToFit checks that longer text yields a smaller font size.
func TestFitTextShrinksToFit(t *testing.T) {
	family := firstAvailableFont(t)

	_, slide := newChartSlide(t)
	opts := &pptx.FitTextOptions{FontFamily: family, MaxSize: 48}

	short := slide.Shapes().AddTextbox(0, 0, util.Inches(4), util.Inches(2))
	if err := short.FitText("Hi", opts); err != nil {
		t.Fatalf("FitText (short): %v", err)
	}

	long := slide.Shapes().AddTextbox(0, util.Inches(3), util.Inches(4), util.Inches(2))
	longText := "This is a considerably longer passage of text that cannot " +
		"possibly be rendered at a large point size within a box of this " +
		"modest size without overflowing its bounds entirely."
	if err := long.FitText(longText, opts); err != nil {
		t.Fatalf("FitText (long): %v", err)
	}

	shortSize := short.TextFrame().Paragraphs().At(0).Runs().At(0).Font().Size()
	longSize := long.TextFrame().Paragraphs().At(0).Runs().At(0).Font().Size()
	if shortSize == nil || longSize == nil {
		t.Fatal("FitText did not set a font size")
	}
	if *longSize >= *shortSize {
		t.Errorf("long text sized %d, short text %d; long should be smaller",
			int64(*longSize), int64(*shortSize))
	}
	// The short text should reach the cap.
	if *shortSize != util.Pt(48) {
		t.Errorf("short text sized %d EMU, want the 48pt maximum (%d)",
			int64(*shortSize), int64(util.Pt(48)))
	}
}

// TestFitTextResultIsReadableByPython checks the fitted text and size survive a
// round trip.
func TestFitTextResultIsReadableByPython(t *testing.T) {
	family := firstAvailableFont(t)

	prs, slide := newChartSlide(t)
	box := slide.Shapes().AddTextbox(
		util.Inches(1), util.Inches(1), util.Inches(5), util.Inches(2))

	if err := box.FitText("Fitted heading text",
		&pptx.FitTextOptions{FontFamily: family, MaxSize: 40, Bold: true}); err != nil {
		t.Fatalf("FitText: %v", err)
	}

	path := filepath.Join(t.TempDir(), "fit.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
tf = Presentation(sys.argv[1]).slides[0].shapes[0].text_frame
run = tf.paragraphs[0].runs[0]
print("%s|%s|%s|%s" % (tf.text, run.font.size.pt, run.font.bold, str(tf.auto_size)))
`, path)

	// Autofit must be NONE or PowerPoint would recompute and undo the fitting.
	wantSuffix := "|True|NONE (0)"
	if len(got) < len(wantSuffix) || got[len(got)-len(wantSuffix):] != wantSuffix {
		t.Errorf("python-pptx read back %q, want it to end with %q", got, wantSuffix)
	}
	if got[:len("Fitted heading text")] != "Fitted heading text" {
		t.Errorf("python-pptx read text %q, want it to start with the fitted text", got)
	}
}

// TestFitTextRespectsMargins checks the frame insets reduce the usable area.
func TestFitTextRespectsMargins(t *testing.T) {
	family := firstAvailableFont(t)

	_, slide := newChartSlide(t)
	opts := &pptx.FitTextOptions{FontFamily: family, MaxSize: 60}
	text := "Some text that needs a few lines to lay out at a large size"

	wide := slide.Shapes().AddTextbox(0, 0, util.Inches(5), util.Inches(3))
	if err := wide.FitText(text, opts); err != nil {
		t.Fatalf("FitText (default margins): %v", err)
	}
	wideSize := wide.TextFrame().Paragraphs().At(0).Runs().At(0).Font().Size()

	narrow := slide.Shapes().AddTextbox(0, util.Inches(4), util.Inches(5), util.Inches(3))
	nf := narrow.TextFrame()
	nf.SetMarginLeft(util.Inches(1.5))
	nf.SetMarginRight(util.Inches(1.5))
	if err := narrow.FitText(text, opts); err != nil {
		t.Fatalf("FitText (wide margins): %v", err)
	}
	narrowSize := nf.Paragraphs().At(0).Runs().At(0).Font().Size()

	if wideSize == nil || narrowSize == nil {
		t.Fatal("FitText did not set a font size")
	}
	if *narrowSize >= *wideSize {
		t.Errorf("wide margins sized %d, default margins %d; margins should shrink it",
			int64(*narrowSize), int64(*wideSize))
	}
}

// TestFitTextUnknownFontErrors checks the guard for a font that is not
// installed.
func TestFitTextUnknownFontErrors(t *testing.T) {
	_, slide := newChartSlide(t)
	box := slide.Shapes().AddTextbox(0, 0, util.Inches(2), util.Inches(1))

	err := box.FitText("x", &pptx.FitTextOptions{FontFamily: "NoSuchFontFamily12345"})
	if err == nil {
		t.Error("FitText accepted an uninstalled font, want an error")
	}
}

// TestMoviePosterFrame checks the still image is reachable from the movie.
func TestMoviePosterFrame(t *testing.T) {
	_, slide := newChartSlide(t)

	movie, err := slide.Shapes().AddMovieFromBytes(
		[]byte("not really a video, but the bytes are never inspected"),
		"clip.mp4", 0, 0, util.Inches(4), util.Inches(3), nil)
	if err != nil {
		t.Fatalf("AddMovie: %v", err)
	}

	poster, err := movie.PosterFrame()
	if err != nil {
		t.Fatalf("PosterFrame: %v", err)
	}
	if poster == nil {
		t.Fatal("a movie added with the default poster frame should have one")
	}
	ct, err := poster.ContentType()
	if err != nil {
		t.Fatal(err)
	}
	if ct != "image/png" {
		t.Errorf("poster frame content type = %q, want image/png", ct)
	}
	if w, h := poster.Size(); w <= 0 || h <= 0 {
		t.Errorf("poster frame is %dx%d, want a real image", w, h)
	}
}
