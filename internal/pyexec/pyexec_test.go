package pyexec_test

import (
	"testing"

	"github.com/bigweeble/go-pptx/internal/pyexec"
)

func TestRunReturnsStdout(t *testing.T) {
	if got := pyexec.Run(t, "print(6 * 7)"); got != "42" {
		t.Errorf("Run = %q, want %q", got, "42")
	}
}

func TestReferenceInstallIsThePinnedVersion(t *testing.T) {
	got := pyexec.Run(t, "import pptx; print(pptx.__version__)")
	if got != "1.0.2" {
		t.Errorf("python-pptx version = %q, want %q; re-run `make venv`", got, "1.0.2")
	}
}
