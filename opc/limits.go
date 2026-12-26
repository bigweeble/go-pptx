package opc

import (
	"archive/zip"
	"errors"
	"fmt"
	"strings"
	"sync/atomic"

	"github.com/bigweeble/go-pptx/oxml"
)

// Resource limits for reading a zip-format package from memory.
//
// They bound the memory one untrusted file can make the reader spend, and say
// nothing about what the deck means. Two amplifications are bounded separately:
//
//   - Inflation: a few KB of zip can declare gigabytes. Expanded caps the
//     whole package. Media barely compresses, so a real deck expands to little
//     more than its stored size.
//   - Parsing: XML costs far more once parsed than as bytes. A run of tiny
//     elements (<a:x/>, 6 bytes) costs 150-200 bytes each as a tree, so
//     12 MB of XML parsed to 1.3 GB of heap. XMLPart and XMLTotal cap the
//     bytes parsed as XML. Real template XML is KB-sized: the bundled deck's
//     largest part is 12.8 KB and a 200-slide deck holds a few MB in all.

// Limits are the package reader's resource limits, in bytes.
type Limits struct {
	// Expanded bounds the package's total expanded size.
	Expanded int64
	// XMLPart bounds any one part parsed as XML.
	XMLPart int64
	// XMLTotal bounds all the parts parsed as XML, summed.
	XMLTotal int64
	// XMLNodes bounds the nodes (elements, attributes, comments, processing
	// instructions) one package's parses may build. Real decks average about
	// 17 bytes of XML per node, so XMLTotal of real XML is about 2M nodes;
	// tiny elements reach it in 12 MB instead of 32.
	XMLNodes int64
}

// DefaultLimits are the limits in force until SetLimits changes them.
var DefaultLimits = Limits{
	Expanded: 256 << 20,
	XMLPart:  8 << 20,
	XMLTotal: 32 << 20,
	XMLNodes: 2_000_000,
}

var limits atomic.Pointer[Limits]

// SetLimits sets the package reader's limits. A field of 0 or less keeps its
// default.
func SetLimits(l Limits) {
	if l.Expanded <= 0 {
		l.Expanded = DefaultLimits.Expanded
	}
	if l.XMLPart <= 0 {
		l.XMLPart = DefaultLimits.XMLPart
	}
	if l.XMLTotal <= 0 {
		l.XMLTotal = DefaultLimits.XMLTotal
	}
	if l.XMLNodes <= 0 {
		l.XMLNodes = DefaultLimits.XMLNodes
	}
	limits.Store(&l)
}

// CurrentLimits returns the limits in force.
func CurrentLimits() Limits {
	if l := limits.Load(); l != nil {
		return *l
	}
	return DefaultLimits
}

// ErrPackageTooLarge marks a package refused because reading it would exceed
// a limit. Errors carrying it are *TooLargeError.
var ErrPackageTooLarge = errors.New("too large once unpacked")

// TooLargeError is a refusal with the limit it hit, phrased for the person who
// supplied the file.
type TooLargeError struct {
	Reason string
}

func (e *TooLargeError) Error() string {
	return ErrPackageTooLarge.Error() + ": " + e.Reason
}

// Is makes errors.Is(err, ErrPackageTooLarge) match.
func (e *TooLargeError) Is(target error) bool { return target == ErrPackageTooLarge }

func tooLarge(format string, args ...any) error {
	return &TooLargeError{Reason: fmt.Sprintf(format, args...)}
}

// megabytes renders a byte limit as whole megabytes for a refusal.
func megabytes(n int64) string {
	return fmt.Sprintf("%d MB", n>>20)
}

// IsXMLMemberName reports whether a member's name marks it as XML. The loader
// decides what it parses by content type, which a package can declare for any
// name, so it also charges every parse to an XMLBudget.
func IsXMLMemberName(name string) bool {
	lower := strings.ToLower(name)
	return strings.HasSuffix(lower, ".xml") || strings.HasSuffix(lower, ".rels")
}

// CheckExpandedSize refuses an archive from its declared sizes before anything
// is read: the members summed past Expanded, an XML-named member past XMLPart,
// or the XML-named members summed past XMLTotal. archive/zip rejects a member
// that inflates past its declared size, so the declared sizes bound what any
// reader of the archive can be made to inflate.
func CheckExpandedSize(zr *zip.Reader) error {
	l := CurrentLimits()
	var total, xmlTotal uint64
	for _, f := range zr.File {
		size := f.UncompressedSize64
		if size > uint64(l.Expanded) || total > uint64(l.Expanded)-size {
			return tooLarge("the package expands past %s", megabytes(l.Expanded))
		}
		total += size
		if !IsXMLMemberName(f.Name) {
			continue
		}
		if size > uint64(l.XMLPart) {
			return tooLarge("%s expands past %s", f.Name, megabytes(l.XMLPart))
		}
		if xmlTotal > uint64(l.XMLTotal)-size {
			return tooLarge("its XML expands past %s", megabytes(l.XMLTotal))
		}
		xmlTotal += size
	}
	return nil
}

// XMLBudget charges each part parsed as XML: its bytes against XMLPart and
// XMLTotal, and the nodes it builds against XMLNodes.
type XMLBudget struct {
	limits Limits
	used   int64
	nodes  oxml.NodeBudget
}

// NewXMLBudget starts a budget at the limits in force.
func NewXMLBudget() *XMLBudget {
	l := CurrentLimits()
	return &XMLBudget{limits: l, nodes: oxml.NodeBudget{Left: l.XMLNodes}}
}

// Parse charges and parses one part.
func (b *XMLBudget) Parse(name string, data []byte) (*oxml.Element, error) {
	if err := b.Take(name, len(data)); err != nil {
		return nil, err
	}
	root, err := oxml.ParseXMLBudget(data, &b.nodes)
	if errors.Is(err, oxml.ErrTooManyNodes) {
		return nil, tooLarge("its XML holds more than %d elements and attributes", b.limits.XMLNodes)
	}
	if errors.Is(err, oxml.ErrTooComplex) {
		return nil, tooLarge("%s is nested too deeply or has a very long namespace name", strings.TrimPrefix(name, "/"))
	}
	return root, err
}

// Take charges n bytes of the named part, refusing past either limit.
func (b *XMLBudget) Take(name string, n int) error {
	size := int64(n)
	if size > b.limits.XMLPart {
		return tooLarge("%s expands past %s", strings.TrimPrefix(name, "/"), megabytes(b.limits.XMLPart))
	}
	if b.used > b.limits.XMLTotal-size {
		return tooLarge("its XML expands past %s", megabytes(b.limits.XMLTotal))
	}
	b.used += size
	return nil
}
