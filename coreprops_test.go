package pptx_test

import (
	"path/filepath"
	"testing"
	"time"

	pptx "github.com/bigweeble/go-pptx"
	"github.com/bigweeble/go-pptx/internal/pyexec"
	"github.com/bigweeble/go-pptx/templates"
)

// TestCorePropertiesRoundTrip sets every core property and has python-pptx read
// them back.
func TestCorePropertiesRoundTrip(t *testing.T) {
	prs, err := pptx.New()
	if err != nil {
		t.Fatalf("New: %v", err)
	}

	cp := prs.CoreProperties()
	cp.SetAuthor("Ada Lovelace")
	cp.SetTitle("Analytical Engine")
	cp.SetSubject("Computing")
	cp.SetKeywords("engine,punch cards")
	cp.SetComments("A description")
	cp.SetCategory("Research")
	cp.SetContentStatus("Draft")
	cp.SetLanguage("en-GB")
	cp.SetLastModifiedBy("Charles Babbage")
	cp.SetRevision(7)

	created := time.Date(1843, 7, 1, 9, 30, 0, 0, time.UTC)
	cp.SetCreated(created)
	modified := time.Date(2026, 8, 16, 12, 0, 0, 0, time.UTC)
	cp.SetModified(modified)

	path := filepath.Join(t.TempDir(), "props.pptx")
	if err := prs.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	got := pyexec.RunArgs(t, `
import sys
from pptx import Presentation
cp = Presentation(sys.argv[1]).core_properties
print("|".join([
    cp.author, cp.title, cp.subject, cp.keywords, cp.comments,
    cp.category, cp.content_status, cp.language, cp.last_modified_by,
    str(cp.revision),
    cp.created.isoformat() if cp.created else "",
    cp.modified.isoformat() if cp.modified else "",
]))
`, path)

	want := "Ada Lovelace|Analytical Engine|Computing|engine,punch cards|A description|" +
		"Research|Draft|en-GB|Charles Babbage|7|1843-07-01T09:30:00|2026-08-16T12:00:00"
	if got != want {
		t.Errorf("python-pptx read back:\n  got:  %s\n  want: %s", got, want)
	}
}

// TestCorePropertiesReadFromTemplate checks the values already in the default
// template are read correctly.
func TestCorePropertiesReadFromTemplate(t *testing.T) {
	// Not New, which replaces the template's last-modified-by.
	prs, err := pptx.OpenBytes(templates.DefaultPPTX)
	if err != nil {
		t.Fatalf("OpenBytes: %v", err)
	}
	cp := prs.CoreProperties()

	// The bundled template ships with these; reading them exercises the parse
	// path rather than the write path.
	want := pyexec.Run(t, `
from pptx import Presentation
cp = Presentation().core_properties
print("%s|%s|%d" % (cp.title, cp.last_modified_by, cp.revision))
`)

	got := cp.Title() + "|" + cp.LastModifiedBy() + "|" + itoaTest(cp.Revision())
	if got != want {
		t.Errorf("template core properties:\n  go:     %s\n  python: %s", got, want)
	}
}

// TestCorePropertyTruncation checks the 255-character limit the spec imposes.
func TestCorePropertyTruncation(t *testing.T) {
	prs, _ := pptx.New()
	cp := prs.CoreProperties()

	long := ""
	for i := 0; i < 300; i++ {
		long += "x"
	}
	cp.SetTitle(long)

	if got := len(cp.Title()); got != 255 {
		t.Errorf("title length = %d, want 255 (truncated)", got)
	}
}
