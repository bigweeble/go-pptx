// Package exc defines the error types used across go-pptx.
//
// Ported from pptx/exc.py. python-pptx defines PythonPptxError as the base of
// an exception hierarchy; Go has no exception hierarchy, so membership in that
// hierarchy is expressed as the Error interface, which every type here
// implements.
package exc

import "fmt"

// Error is satisfied by every error type this package defines. It is the Go
// equivalent of python-pptx's PythonPptxError base class: callers who want to
// catch "any go-pptx error" match against this interface.
type Error interface {
	error
	isPptxError()
}

// PythonPptxError is the generic error class.
//
// Ported from pptx.exc.PythonPptxError.
type PythonPptxError struct{ Msg string }

func (e *PythonPptxError) Error() string { return e.Msg }
func (e *PythonPptxError) isPptxError()  {}

// PackageNotFoundError is returned when a package cannot be found at the
// specified path.
//
// Ported from pptx.exc.PackageNotFoundError. Err optionally carries the
// underlying cause — typically the *fs.PathError from the failed open — so
// callers can test it with errors.Is, e.g.
// errors.Is(err, fs.ErrNotExist). It may be nil when there is no such cause.
type PackageNotFoundError struct {
	Path string
	Err  error
}

func (e *PackageNotFoundError) Error() string {
	if e.Err != nil {
		return fmt.Sprintf("package not found at %q: %v", e.Path, e.Err)
	}
	return fmt.Sprintf("package not found at %q", e.Path)
}

// Unwrap returns the underlying cause, or nil if there is none.
func (e *PackageNotFoundError) Unwrap() error { return e.Err }

func (e *PackageNotFoundError) isPptxError() {}

// InvalidXmlError reports a value in the XML that is not valid according to the
// schema.
//
// Ported from pptx.exc.InvalidXmlError. Per spec §9 this is normally raised by
// panicking rather than returning, since it indicates corrupt input or a
// programming error rather than a condition the caller can act on.
type InvalidXmlError struct{ Msg string }

func (e *InvalidXmlError) Error() string { return e.Msg }
func (e *InvalidXmlError) isPptxError()  {}

// ValueError reports a caller-supplied value that python-pptx rejects with a
// builtin ValueError. It has no class counterpart in python-pptx; it exists so
// those cases have a typed carrier when returned as a Go error (spec §9).
type ValueError struct{ Msg string }

func (e *ValueError) Error() string { return e.Msg }
func (e *ValueError) isPptxError()  {}

// TypeError reports a caller-supplied value of the wrong type.
//
// python-pptx raises the Python builtin TypeError at 15 sites, mostly where a
// setter rejects a value it cannot convert. Go's static typing removes most of
// those cases, but the ones that survive — a value outside a union type's
// accepted forms, for instance — need a carrier. See spec §9.1.
type TypeError struct{ Msg string }

func (e *TypeError) Error() string { return e.Msg }
func (e *TypeError) isPptxError()  {}

// KeyError reports a lookup that found nothing.
//
// python-pptx raises the Python builtin KeyError at 7 sites: a missing
// relationship, an absent package member, a placeholder index that is not
// present. See spec §9.1.
type KeyError struct{ Msg string }

func (e *KeyError) Error() string { return e.Msg }
func (e *KeyError) isPptxError()  {}

// NotImplementedError reports a feature python-pptx declines to support.
//
// python-pptx raises this at 23 sites, largely for abstract methods and for
// operations that are meaningful in the file format but unimplemented (a chart
// type without a writer, for instance). Preserving it keeps the port honest
// about what it does not do, rather than silently doing something else.
// See spec §9.1.
type NotImplementedError struct{ Msg string }

func (e *NotImplementedError) Error() string { return e.Msg }
func (e *NotImplementedError) isPptxError()  {}
