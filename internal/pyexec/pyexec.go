// Package pyexec runs Python snippets against the pinned python-pptx reference
// install, for tests that compare go-pptx behavior to the original library.
//
// It is test-only infrastructure and is never imported by library code, so it
// does not affect the module's dependency allow-list (spec §2).
package pyexec

import (
	"bytes"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strings"
	"testing"
)

// Interpreter returns the absolute path to the reference venv's interpreter.
func Interpreter() string {
	_, thisFile, _, _ := runtime.Caller(0)
	root := filepath.Join(filepath.Dir(thisFile), "..", "..")
	return filepath.Join(root, ".reference", "venv", "bin", "python")
}

// Available reports whether the reference venv exists.
func Available() bool {
	_, err := os.Stat(Interpreter())
	return err == nil
}

// SkipIfUnavailable skips the calling test when the reference venv is absent, so
// `go test ./...` passes for contributors without Python.
func SkipIfUnavailable(t *testing.T) {
	t.Helper()
	if !Available() {
		t.Skip("reference venv not found; run `make venv` to enable parity tests")
	}
}

// Run executes script with the reference interpreter and returns its stdout
// with trailing line endings trimmed. It fails the test if the script exits
// non-zero.
//
// Only "\r\n" is trimmed, not spaces or tabs: callers often emit
// delimiter-separated output where a trailing tab or space is a significant
// empty final field (e.g. an enum member whose xml_value is ""), and that
// field must survive on the last printed line the same as on every other.
func Run(t *testing.T, script string) string {
	t.Helper()
	SkipIfUnavailable(t)

	cmd := exec.Command(Interpreter(), "-c", script)
	var stdout, stderr bytes.Buffer
	cmd.Stdout = &stdout
	cmd.Stderr = &stderr
	if err := cmd.Run(); err != nil {
		t.Fatalf("python failed: %v\nstderr:\n%s", err, stderr.String())
	}
	return strings.TrimRight(stdout.String(), "\r\n")
}

// RunArgs is Run with positional arguments appended, readable in the script as
// sys.argv[1:].
func RunArgs(t *testing.T, script string, args ...string) string {
	t.Helper()
	SkipIfUnavailable(t)

	argv := append([]string{"-c", script}, args...)
	cmd := exec.Command(Interpreter(), argv...)
	var stdout, stderr bytes.Buffer
	cmd.Stdout = &stdout
	cmd.Stderr = &stderr
	if err := cmd.Run(); err != nil {
		t.Fatalf("python failed: %v\nstderr:\n%s", err, stderr.String())
	}
	return strings.TrimRight(stdout.String(), "\r\n")
}

// RunStdin executes script with stdin bound to input and returns stdout with NO
// trimming at all.
//
// Untrimmed is the point: this is the path used to compare serialized XML byte
// for byte, where a trailing newline is part of the output under test rather
// than incidental shell noise.
func RunStdin(t *testing.T, script, input string) string {
	t.Helper()
	SkipIfUnavailable(t)

	cmd := exec.Command(Interpreter(), "-c", script)
	cmd.Stdin = strings.NewReader(input)
	var stdout, stderr bytes.Buffer
	cmd.Stdout = &stdout
	cmd.Stderr = &stderr
	if err := cmd.Run(); err != nil {
		t.Fatalf("python failed: %v\nstderr:\n%s", err, stderr.String())
	}
	return stdout.String()
}
