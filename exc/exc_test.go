package exc_test

import (
	"errors"
	"fmt"
	"io/fs"
	"testing"

	"github.com/bigweeble/go-pptx/exc"
)

func TestPackageNotFoundErrorWraps(t *testing.T) {
	// opc.Open will produce an *fs.PathError here; callers want to reach
	// through to fs.ErrNotExist without depending on the message text.
	cause := &fs.PathError{Op: "open", Path: "/nope.pptx", Err: fs.ErrNotExist}
	err := &exc.PackageNotFoundError{Path: "/nope.pptx", Err: cause}

	if !errors.Is(err, fs.ErrNotExist) {
		t.Error("errors.Is(err, fs.ErrNotExist) = false, want true")
	}
	if got := errors.Unwrap(err); got != error(cause) {
		t.Errorf("Unwrap() = %v, want the wrapped *fs.PathError", got)
	}
	want := fmt.Sprintf("package not found at %q: %v", "/nope.pptx", cause)
	if got := err.Error(); got != want {
		t.Errorf("Error() = %q, want %q", got, want)
	}
}

func TestPackageNotFoundErrorWithoutCause(t *testing.T) {
	// Err is optional; with it nil the message and Unwrap stay as they were.
	err := &exc.PackageNotFoundError{Path: "/nope.pptx"}
	if got, want := err.Error(), `package not found at "/nope.pptx"`; got != want {
		t.Errorf("Error() = %q, want %q", got, want)
	}
	if got := errors.Unwrap(err); got != nil {
		t.Errorf("Unwrap() = %v, want nil", got)
	}
	if errors.Is(err, fs.ErrNotExist) {
		t.Error("errors.Is(err, fs.ErrNotExist) = true for an unwrapped error, want false")
	}
}

func TestErrorsImplementTheBaseInterface(t *testing.T) {
	errs := []error{
		&exc.PythonPptxError{Msg: "generic"},
		&exc.PackageNotFoundError{Path: "/nope.pptx"},
		&exc.InvalidXmlError{Msg: "bad element"},
		&exc.ValueError{Msg: "not a member"},
	}
	for _, err := range errs {
		var target exc.Error
		if !errors.As(err, &target) {
			t.Errorf("%T does not satisfy exc.Error", err)
		}
	}
}

func TestErrorMessages(t *testing.T) {
	for _, tc := range []struct {
		err  error
		want string
	}{
		{&exc.PythonPptxError{Msg: "generic"}, "generic"},
		{&exc.PackageNotFoundError{Path: "/nope.pptx"}, `package not found at "/nope.pptx"`},
		{&exc.InvalidXmlError{Msg: "bad element"}, "bad element"},
		{&exc.ValueError{Msg: "not a member"}, "not a member"},
	} {
		if got := tc.err.Error(); got != tc.want {
			t.Errorf("%T.Error() = %q, want %q", tc.err, got, tc.want)
		}
	}
}

func TestErrorsAsDistinguishesTypes(t *testing.T) {
	var err error = &exc.InvalidXmlError{Msg: "bad"}

	var notFound *exc.PackageNotFoundError
	if errors.As(err, &notFound) {
		t.Error("InvalidXmlError matched *PackageNotFoundError")
	}

	var invalid *exc.InvalidXmlError
	if !errors.As(err, &invalid) {
		t.Fatal("InvalidXmlError did not match *InvalidXmlError")
	}
	if invalid.Msg != "bad" {
		t.Errorf("Msg = %q, want %q", invalid.Msg, "bad")
	}
}
