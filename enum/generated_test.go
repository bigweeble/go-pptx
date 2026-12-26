package enum_test

import (
	"os"
	"os/exec"
	"path/filepath"
	"testing"

	"github.com/bigweeble/go-pptx/internal/pyexec"
)

var generated = []string{"action.go", "chart.go", "dml.go", "lang.go", "shapes.go", "text.go"}

// TestGeneratedFilesAreUpToDate regenerates the enum sources into a temporary
// directory and compares them to what is committed, so that edits to the
// generated files — or drift in the pinned python-pptx — fail the build.
func TestGeneratedFilesAreUpToDate(t *testing.T) {
	pyexec.SkipIfUnavailable(t)

	tmp := t.TempDir()
	cmd := exec.Command(pyexec.Interpreter(), "internal/tools/enumgen/enumgen.py", tmp)
	cmd.Dir = ".."
	if out, err := cmd.CombinedOutput(); err != nil {
		t.Fatalf("enumgen failed: %v\n%s", err, out)
	}
	if out, err := exec.Command("gofmt", "-w", tmp).CombinedOutput(); err != nil {
		t.Fatalf("gofmt failed: %v\n%s", err, out)
	}

	for _, name := range generated {
		want, err := os.ReadFile(name)
		if err != nil {
			t.Errorf("reading committed %s: %v", name, err)
			continue
		}
		got, err := os.ReadFile(filepath.Join(tmp, name))
		if err != nil {
			t.Errorf("reading regenerated %s: %v", name, err)
			continue
		}
		if string(got) != string(want) {
			t.Errorf("%s is out of date; re-run:\n"+
				"  .reference/venv/bin/python internal/tools/enumgen/enumgen.py enum/ && gofmt -w enum/",
				name)
		}
	}
}
