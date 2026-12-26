package pptx_test

import (
	"archive/zip"
	"bytes"
	"io"
	"os"
	"path/filepath"
	"reflect"
	"regexp"
	"strconv"
	"strings"
	"testing"
	"time"
	"unicode/utf8"

	pptx "github.com/bigweeble/go-pptx"
	"github.com/bigweeble/go-pptx/enum"
	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/util"
)

// Regression tests for bugs found by reviewing python-pptx's open pull requests
// and issues against this port. Where a test cites a number, python-pptx 1.0.2
// has the same bug and the expected result deliberately differs from it.

const slide1XML = "ppt/slides/slide1.xml"

// savedParts saves prs and returns the file's path and its members.
func savedParts(t *testing.T, prs *pptx.Presentation) (string, map[string]string) {
	t.Helper()
	path := filepath.Join(t.TempDir(), "out.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}
	data, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	members := map[string]string{}
	for _, f := range zr.File {
		rc, err := f.Open()
		if err != nil {
			t.Fatal(err)
		}
		b, err := io.ReadAll(rc)
		rc.Close()
		if err != nil {
			t.Fatal(err)
		}
		members[f.Name] = string(b)
	}
	return path, members
}

// openMembers opens a package zipped from members.
func openMembers(t *testing.T, members map[string]string) *pptx.Presentation {
	t.Helper()
	var buf bytes.Buffer
	zw := zip.NewWriter(&buf)
	for name, body := range members {
		w, err := zw.Create(name)
		if err != nil {
			t.Fatal(err)
		}
		if _, err := io.WriteString(w, body); err != nil {
			t.Fatal(err)
		}
	}
	if err := zw.Close(); err != nil {
		t.Fatal(err)
	}
	prs, err := pptx.OpenBytes(buf.Bytes())
	if err != nil {
		t.Fatalf("OpenBytes: %v", err)
	}
	return prs
}

func floats(vs ...float64) []*float64 {
	out := make([]*float64, len(vs))
	for i := range vs {
		out[i] = &vs[i]
	}
	return out
}

// addChart adds a chart and returns it with the saved file and its chart XML.
func addChart(t *testing.T, ct enum.XL_CHART_TYPE, data *pptx.ChartData) (*pptx.Chart, string, string) {
	t.Helper()
	prs, slide := newChartSlide(t)
	frame, err := slide.Shapes().AddChart(ct, 0, 0, util.Inches(4), util.Inches(3), data)
	if err != nil {
		t.Fatalf("AddChart: %v", err)
	}
	chart, err := frame.Chart()
	if err != nil {
		t.Fatalf("Chart: %v", err)
	}
	path, members := savedParts(t, prs)
	for name, body := range members {
		if strings.HasPrefix(name, "ppt/charts/chart") {
			return chart, path, body
		}
	}
	t.Fatal("no chart part saved")
	return nil, "", ""
}

func TestCorePropertyTruncationKeepsWholeCharacters(t *testing.T) {
	prs, _ := newChartSlide(t)
	prs.CoreProperties().SetTitle(strings.Repeat("a", 254) + "éé")
	prs.CoreProperties().SetSubject(strings.Repeat("é", 200))

	path, _ := savedParts(t, prs)
	again, err := pptx.Open(path)
	if err != nil {
		t.Fatalf("reopen: %v", err)
	}
	title := again.CoreProperties().Title()
	if want := strings.Repeat("a", 254) + "é"; title != want {
		t.Errorf("title is %d characters ending %q, want 255 ending é",
			utf8.RuneCountInString(title), title[len(title)-2:])
	}
	if got := again.CoreProperties().Subject(); got != strings.Repeat("é", 200) {
		t.Errorf("a 200-character subject was cut to %d", utf8.RuneCountInString(got))
	}
}

// TestUnreachableMembersAreDropped covers members no relationship leads to:
// they must not stop the file opening, nor be written back.
func TestUnreachableMembersAreDropped(t *testing.T) {
	prs, _ := newChartSlide(t)
	_, members := savedParts(t, prs)
	want := len(members)
	members["[trash]/0000.dat"] = "x"
	members["../../evil.xml"] = "<a/>"
	members["ppt/slides/_rels/slide99.xml.rels"] = "not xml"

	_, again := savedParts(t, openMembers(t, members))
	if len(again) != want {
		t.Errorf("saved %d members, want the original %d", len(again), want)
	}
	for name := range again {
		if strings.Contains(name, "..") || strings.Contains(name, "trash") {
			t.Errorf("unreachable member %q was written back", name)
		}
	}
}

func TestDateCategoriesUseDateAxis(t *testing.T) {
	newYork := time.FixedZone("New York", -5*3600)
	tests := []struct {
		name     string
		ct       enum.XL_CHART_TYPE
		wantDate bool
	}{
		{"line", enum.XL_CHART_TYPE_LINE, true},
		{"column", enum.XL_CHART_TYPE_COLUMN_CLUSTERED, true},
		{"bar", enum.XL_CHART_TYPE_BAR_CLUSTERED, true},
		{"area", enum.XL_CHART_TYPE_AREA, true},
		{"radar", enum.XL_CHART_TYPE_RADAR, false},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			data := pptx.NewChartData()
			data.AddDateCategory(time.Date(2024, 1, 2, 0, 0, 0, 0, newYork))
			data.AddDateCategory(time.Date(2024, 1, 3, 18, 0, 0, 0, time.UTC))
			data.Categories().SetNumberFormat(`d "of" mmm`)
			data.AddSeries("S", floats(1, 2))
			_, path, xml := addChart(t, tt.ct, data)

			if got := strings.Contains(xml, "<c:dateAx>"); got != tt.wantDate {
				t.Errorf("has date axis = %v, want %v", got, tt.wantDate)
			}
			for _, v := range []string{"<c:v>45293</c:v>", "<c:v>45294.75</c:v>"} {
				if !strings.Contains(xml, v) {
					t.Errorf("chart cache lacks %s", v)
				}
			}
			got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
c = Presentation(sys.argv[1]).slides[0].shapes[0].chart
print(type(c.category_axis).__name__, c.category_axis.tick_labels.number_format)
`, path)
			want := `DateAxis d "of" mmm`
			if !tt.wantDate {
				want = "CategoryAxis General"
			}
			if got != want {
				t.Errorf("python-pptx sees %q, want %q", got, want)
			}
		})
	}
}

// TestMultiLevelCategoriesReadLeaves includes a blank leaf (#1159).
func TestMultiLevelCategoriesReadLeaves(t *testing.T) {
	data := pptx.NewChartData()
	west := data.AddCategory("West")
	west.AddSubCategory("SF")
	west.AddSubCategory("")
	data.AddCategory("East").AddSubCategory("NY")
	data.AddSeries("S", floats(1, 2, 3))
	chart, _, _ := addChart(t, enum.XL_CHART_TYPE_LINE, data)

	want := []string{"SF", "", "NY"}
	if got := chart.Categories(); !reflect.DeepEqual(got, want) {
		t.Errorf("Chart.Categories = %q, want %q", got, want)
	}
	if got := chart.Plots()[0].Categories(); !reflect.DeepEqual(got, want) {
		t.Errorf("Plot.Categories = %q, want %q", got, want)
	}
}

// TestCategoriesPlacedByIndex covers a cache that omits a blank point, and one
// whose declared count is absurd and must not size an allocation.
func TestCategoriesPlacedByIndex(t *testing.T) {
	data := pptx.NewChartData()
	for _, c := range []string{"A", "B", "C"} {
		data.AddCategory(c)
	}
	data.AddSeries("S", floats(1, 2, 3))
	chart, _, _ := addChart(t, enum.XL_CHART_TYPE_LINE, data)
	plot := chart.Plots()[0]

	cache := plot.Element().XPathFirst("./c:ser[1]/c:cat/c:strRef/c:strCache")
	cache.Remove(cache.FindAll("c:pt")[1])
	if got, want := plot.Categories(), []string{"A", "", "C"}; !reflect.DeepEqual(got, want) {
		t.Errorf("with a point omitted: %q, want %q", got, want)
	}
	cache.Find("c:ptCount").SetAttr("val", "4000000000")
	if got, want := plot.Categories(), []string{"A", "C"}; !reflect.DeepEqual(got, want) {
		t.Errorf("with an absurd count: %q, want %q", got, want)
	}
}

// TestReadingFontColorChangesNothing is #1164.
func TestReadingFontColorChangesNothing(t *testing.T) {
	prs, slide := newChartSlide(t)
	box := slide.Shapes().AddTextbox(0, 0, util.Inches(1), util.Inches(1))
	box.SetText("x")
	font := box.TextFrame().Paragraphs().At(0).Runs().At(0).Font()

	color, err := font.Color()
	if err != nil {
		t.Fatalf("Color: %v", err)
	}
	if color.Type() != nil || color.Brightness() != 0 {
		t.Error("an inherited color should have no type or brightness")
	}
	if _, err := color.RGB(); err == nil {
		t.Error("RGB of an inherited color should be an error")
	}
	if err := color.SetBrightness(0.5); err == nil {
		t.Error("SetBrightness with no color should be an error")
	}
	if err := color.SetThemeColor(enum.MSO_THEME_COLOR(-12345)); err == nil {
		t.Error("an invalid theme color should be an error")
	}
	if _, members := savedParts(t, prs); strings.Contains(members[slide1XML], "solidFill") {
		t.Error("reading the color added a solidFill")
	}

	// The same object must still set the color, and follow later changes.
	color.SetRGB(pptx.NewRGBColor(1, 2, 3))
	if got, err := color.RGB(); err != nil || got != pptx.NewRGBColor(1, 2, 3) {
		t.Errorf("RGB after SetRGB = %v, %v", got, err)
	}
	if err := color.SetThemeColor(enum.MSO_THEME_COLOR_ACCENT_1); err != nil {
		t.Fatalf("SetThemeColor: %v", err)
	}
	_, members := savedParts(t, prs)
	if n := strings.Count(members[slide1XML], "<a:solidFill"); n != 1 {
		t.Errorf("slide has %d solidFill elements, want 1", n)
	}
	if strings.Contains(members[slide1XML], "srgbClr") {
		t.Error("the theme color did not replace the RGB one")
	}
}

// TestNotesMasterIsListed is #1128.
func TestNotesMasterIsListed(t *testing.T) {
	prs, slide := newChartSlide(t)
	if _, err := slide.NotesSlide(); err != nil {
		t.Fatalf("NotesSlide: %v", err)
	}
	_, members := savedParts(t, prs)

	// The schema puts the list between the slide masters and the slides.
	m := regexp.MustCompile(`</p:sldMasterIdLst><p:notesMasterIdLst[^>]*><p:notesMasterId [^>]*r:id="(rId\d+)"/></p:notesMasterIdLst><p:sldIdLst`).
		FindStringSubmatch(members["ppt/presentation.xml"])
	if m == nil {
		t.Fatalf("notes master not listed in sequence:\n%s", members["ppt/presentation.xml"])
	}
	rel := regexp.MustCompile(`<Relationship [^>]*Id="` + m[1] + `"[^>]*>`).
		FindString(members["ppt/_rels/presentation.xml.rels"])
	if !strings.Contains(rel, "notesMaster") {
		t.Errorf("%s is not the notes master: %s", m[1], rel)
	}
}

// TestMovieTimingInsideAlternateContent is issue #954: a second p:timing beside
// the wrapped one makes PowerPoint report the file as corrupt.
func TestMovieTimingInsideAlternateContent(t *testing.T) {
	timing := func(id string) string {
		return `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">` +
			`<p:childTnLst><p:par><p:cTn id="` + id + `"/></p:par></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`
	}
	prs, _ := newChartSlide(t)
	_, members := savedParts(t, prs)
	members[slide1XML] = strings.Replace(members[slide1XML], "</p:sld>",
		`<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">`+
			`<mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14">`+timing("7")+
			`</mc:Choice><mc:Fallback>`+timing("4")+`</mc:Fallback></mc:AlternateContent></p:sld>`, 1)

	movie := filepath.Join(t.TempDir(), "v.mp4")
	if err := os.WriteFile(movie, []byte("video"), 0o600); err != nil {
		t.Fatal(err)
	}
	again := openMembers(t, members)
	if _, err := again.Slides().At(0).Shapes().AddMovie(movie, 0, 0, util.Inches(1), util.Inches(1), nil); err != nil {
		t.Fatalf("AddMovie: %v", err)
	}
	_, saved := savedParts(t, again)
	xml := saved[slide1XML]

	if n := strings.Count(xml, "<p:timing"); n != 2 {
		t.Errorf("slide has %d p:timing elements, want the original 2", n)
	}
	branches := strings.SplitN(xml, "</mc:Choice>", 2)
	if len(branches) != 2 {
		t.Fatalf("AlternateContent was not kept:\n%s", xml)
	}
	for i, want := range []string{`<p:cTn id="8" fill="hold"`, `<p:cTn id="5" fill="hold"`} {
		if strings.Count(branches[i], "<p:video") != 1 || !strings.Contains(branches[i], want) {
			t.Errorf("branch %d lacks one p:video with %s", i, want)
		}
	}
	for _, id := range []string{"7", "4"} {
		if !strings.Contains(xml, `<p:cTn id="`+id+`"/>`) {
			t.Errorf("the existing animation %s was lost", id)
		}
	}
}

// TestAxisIDsAreUnsigned is #1176: the schema types them xs:unsignedInt. They
// must also fit in 31 bits, or LibreOffice can drop the category labels.
func TestAxisIDsAreUnsigned(t *testing.T) {
	data := pptx.NewChartData()
	data.AddCategory("A")
	data.AddSeries("S", floats(1))
	_, _, xml := addChart(t, enum.XL_CHART_TYPE_COLUMN_CLUSTERED, data)

	ids := regexp.MustCompile(`<c:(?:axId|crossAx) val="([^"]*)"`).FindAllStringSubmatch(xml, -1)
	if len(ids) != 6 {
		t.Fatalf("found %d axis id references, want 6", len(ids))
	}
	for _, id := range ids {
		if _, err := strconv.ParseUint(id[1], 10, 31); err != nil {
			t.Errorf("axis id %s: %v", id[1], err)
		}
	}
}

// TestUpDownArrowAdjustments is #1179.
func TestUpDownArrowAdjustments(t *testing.T) {
	_, slide := newChartSlide(t)
	arrow, err := slide.Shapes().AddShape(enum.MSO_SHAPE_UP_DOWN_ARROW, 0, 0, util.Inches(1), util.Inches(2))
	if err != nil {
		t.Fatalf("AddShape: %v", err)
	}
	if got := arrow.Adjustments().Len(); got != 2 {
		t.Errorf("up-down arrow has %d adjustments, want 2", got)
	}
}

// TestReadingLineColorChangesNothing is the line's version of #1164.
func TestReadingLineColorChangesNothing(t *testing.T) {
	prs, shape := newSlideWithShape(t)
	_, before := savedParts(t, prs)

	line := shape.Line()
	color, err := line.Color()
	if err != nil {
		t.Fatalf("Color: %v", err)
	}
	if color.Type() != nil || line.Fill().Type() != nil {
		t.Error("an inherited line should have no color or fill type")
	}
	if _, after := savedParts(t, prs); after[slide1XML] != before[slide1XML] {
		t.Error("reading the line's color and fill changed the slide")
	}

	// Assigning replaces another kind of fill, as before.
	line.Fill().Background()
	color.SetRGB(pptx.NewRGBColor(1, 2, 3))
	if got, err := line.Color(); err != nil {
		t.Errorf("Color: %v", err)
	} else if rgb, err := got.RGB(); err != nil || rgb != pptx.NewRGBColor(1, 2, 3) {
		t.Errorf("RGB after SetRGB = %v, %v", rgb, err)
	}
	if _, members := savedParts(t, prs); strings.Contains(members[slide1XML], "noFill") {
		t.Error("the color did not replace the noFill")
	}
}

// TestAbsoluteRelationshipTargets covers decks whose .rels name parts by
// absolute path, which the format allows and some writers use.
func TestAbsoluteRelationshipTargets(t *testing.T) {
	prs, _ := newChartSlide(t)
	_, members := savedParts(t, prs)
	edit := func(name, from, to string) {
		t.Helper()
		if !strings.Contains(members[name], from) {
			t.Fatalf("%s has no %s", name, from)
		}
		members[name] = strings.ReplaceAll(members[name], from, to)
	}
	edit("_rels/.rels", `Target="ppt/`, `Target="/ppt/`)
	edit("ppt/_rels/presentation.xml.rels", `Target="slides/`, `Target="/ppt/slides/`)
	edit("ppt/slides/_rels/slide1.xml.rels", `Target="../`, `Target="/ppt/`)

	again := openMembers(t, members)
	if got := again.Slides().Len(); got != 1 {
		t.Errorf("deck has %d slides, want 1", got)
	}
	if _, saved := savedParts(t, again); len(saved) != len(members) {
		t.Errorf("saved %d members, want %d", len(saved), len(members))
	}
}

// TestSetColorWithConflictingFills covers a malformed file whose run or line
// holds two fills, which must not make setting a color panic.
func TestSetColorWithConflictingFills(t *testing.T) {
	setters := map[string]func(*pptx.ColorFormat) error{
		"rgb": func(c *pptx.ColorFormat) error {
			c.SetRGB(pptx.NewRGBColor(1, 2, 3))
			return nil
		},
		"theme": func(c *pptx.ColorFormat) error {
			return c.SetThemeColor(enum.MSO_THEME_COLOR_ACCENT_1)
		},
	}
	for name, set := range setters {
		t.Run(name, func(t *testing.T) {
			prs, shape := newSlideWithShape(t)
			shape.SetText("x")
			line := shape.Line()
			line.SetWidth(util.Pt(1))
			font := shape.TextFrame().Paragraphs().At(0).Runs().At(0).Font()
			font.SetBold(true)

			lineColor, err := line.Color()
			if err != nil {
				t.Fatal(err)
			}
			fontColor, err := font.Color()
			if err != nil {
				t.Fatal(err)
			}
			for path, color := range map[string]*pptx.ColorFormat{
				".//a:ln": lineColor, ".//a:rPr": fontColor,
			} {
				el := shape.Element().XPathFirst(path)
				if el == nil {
					t.Fatalf("no %s", path)
				}
				el.AddChild("a:noFill")
				el.AddChild("a:solidFill")
				if err := set(color); err != nil {
					t.Fatalf("%s: %v", path, err)
				}
				if color.Type() == nil {
					t.Errorf("%s: the color was not set", path)
				}
			}
			if _, members := savedParts(t, prs); strings.Contains(members[slide1XML], "noFill") {
				t.Error("the conflicting noFill was kept")
			}
		})
	}
}

// TestShapesInsideAlternateContent is #706.
func TestShapesInsideAlternateContent(t *testing.T) {
	sp := func(id, name, text string) string {
		return `<p:sp><p:nvSpPr><p:cNvPr id="` + id + `" name="` + name + `"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
			`<p:spPr><a:xfrm><a:off x="1" y="2"/><a:ext cx="3" cy="4"/></a:xfrm></p:spPr>` +
			`<p:txBody><a:bodyPr/><a:p><a:r><a:t>` + text + `</a:t></a:r></a:p></p:txBody></p:sp>`
	}
	alt := func(choice, fallback string) string {
		return `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">` +
			`<mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14">` + choice +
			`</mc:Choice><mc:Fallback>` + fallback + `</mc:Fallback></mc:AlternateContent>`
	}
	ink := `<p:contentPart xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId9"/>`
	group := `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="20" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>` +
		alt(sp("21", "Grouped equation", "g"), sp("21", "Grouped fallback", "")) + `</p:grpSp>`

	prs, _ := newChartSlide(t)
	_, members := savedParts(t, prs)
	members[slide1XML] = strings.Replace(members[slide1XML], "</p:spTree>",
		sp("10", "Before", "b")+
			alt(sp("11", "Equation", "e"), sp("11", "Equation fallback", ""))+
			alt(ink, sp("12", "Ink picture", ""))+
			alt("", "")+
			group+sp("30", "After", "a")+"</p:spTree>", 1)

	again := openMembers(t, members)
	shapes := again.Slides().At(0).Shapes()
	var names []string
	for shape := range shapes.All() {
		names = append(names, shape.Name())
		if g, ok := shape.(*pptx.GroupShape); ok {
			for inner := range g.Shapes().All() {
				names = append(names, inner.Name())
			}
		}
	}
	want := []string{"Before", "Equation", "Ink picture", "Group", "Grouped equation", "After"}
	if !reflect.DeepEqual(names, want) {
		t.Fatalf("shapes = %q, want %q", names, want)
	}
	if got := shapes.Len(); got != 5 {
		t.Errorf("Len = %d, want 5", got)
	}

	// An edit reaches the file and leaves the wrapper and fallback in place.
	shapes.At(1).(*pptx.Shape_).SetText("edited")
	_, saved := savedParts(t, again)
	choice, fallback, ok := strings.Cut(saved[slide1XML], "</mc:Choice>")
	if !ok || !strings.Contains(choice, "edited") || !strings.Contains(fallback, "Equation fallback") {
		t.Errorf("edit did not keep the alternate content:\n%s", saved[slide1XML])
	}
}

// TestNewPresentationNamesNoPerson is #1150.
func TestNewPresentationNamesNoPerson(t *testing.T) {
	prs, _ := newChartSlide(t)
	_, members := savedParts(t, prs)
	core := members["docProps/core.xml"]
	if strings.Contains(core, "Canny") || !strings.Contains(core, ">python-pptx</cp:lastModifiedBy>") {
		t.Errorf("core properties of a new deck:\n%s", core)
	}
}

// TestSetFollowMasterBackground is #1177.
func TestSetFollowMasterBackground(t *testing.T) {
	prs, slide := newChartSlide(t)
	_, before := savedParts(t, prs)

	slide.SetFollowMasterBackground(false)
	path, members := savedParts(t, prs)
	if slide.FollowMasterBackground() {
		t.Error("still follows the master after setting false")
	}
	if !regexp.MustCompile(`<p:cSld><p:bg[ >].*<a:noFill[^>]*/><a:effectLst[^>]*/></p:bgPr></p:bg><p:spTree>`).
		MatchString(members[slide1XML]) {
		t.Errorf("background is not as the schema requires:\n%s", members[slide1XML])
	}
	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
s = Presentation(sys.argv[1]).slides[0]
print(s.follow_master_background, s.background.fill.type)
`, path)
	if want := "False BACKGROUND (5)"; got != want {
		t.Errorf("python-pptx sees %q, want %q", got, want)
	}

	slide.SetFollowMasterBackground(false)
	if _, again := savedParts(t, prs); again[slide1XML] != members[slide1XML] {
		t.Error("setting false twice changed the slide's background")
	}
	slide.SetFollowMasterBackground(true)
	if _, after := savedParts(t, prs); after[slide1XML] != before[slide1XML] {
		t.Error("setting true did not restore the slide")
	}
}
