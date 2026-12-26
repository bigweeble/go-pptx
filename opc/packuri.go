// Package opc implements the Open Packaging Conventions layer: pack URIs, the
// zip-backed physical package, parts, and relationships.
//
// Ported from pptx/opc/. This package depends only on oxml — verified against
// the reference, where no module under oxml/ imports opc.
package opc

import (
	"fmt"
	"path"
	"regexp"
	"strconv"
	"strings"

	"github.com/bigweeble/go-pptx/exc"
)

// PackURI is a pack URI (a partname), e.g. "/ppt/slides/slide1.xml".
//
// Ported from pptx.opc.packuri.PackURI, which subclasses str. Go cannot
// subclass, so this is a defined string type; every method below is a direct
// port of the corresponding property.
type PackURI string

// Well-known pack URIs.
const (
	// PackageURI is the package pseudo-partname.
	PackageURI PackURI = "/"
	// ContentTypesURI is the content-types stream.
	ContentTypesURI PackURI = "/[Content_Types].xml"
)

// filenameRe splits a partname stem into its alphabetic and numeric parts, so
// "slide21" yields ("slide", "21").
var filenameRe = regexp.MustCompile(`^([a-zA-Z]+)([0-9][0-9]*)?`)

// NewPackURI returns a PackURI, erroring when the string does not begin with a
// slash.
//
// python-pptx raises ValueError here; this is caller-supplied input, so spec §9
// puts it in the returned-error camp.
func NewPackURI(s string) (PackURI, error) {
	if !strings.HasPrefix(s, "/") {
		return "", &exc.ValueError{Msg: fmt.Sprintf("PackURI must begin with slash, got %q", s)}
	}
	return PackURI(s), nil
}

// MustPackURI is NewPackURI for compile-time constants, panicking on a bad
// value. Use it only where the input is a literal.
func MustPackURI(s string) PackURI {
	u, err := NewPackURI(s)
	if err != nil {
		panic(err)
	}
	return u
}

// PackURIFromRelRef builds an absolute pack URI by resolving relativeRef
// against baseURI.
//
// Ported from PackURI.from_rel_ref, which joins with posixpath and then
// normalizes with abspath. path.Join already cleans the result, which is the
// same normalization for these inputs.
func PackURIFromRelRef(baseURI, relativeRef string) (PackURI, error) {
	if strings.HasPrefix(relativeRef, "/") {
		// An absolute target ignores the base. posixpath.join does this by
		// itself; path.Join would append it.
		return NewPackURI(path.Clean(relativeRef))
	}
	joined := path.Join(baseURI, relativeRef)
	if !strings.HasPrefix(joined, "/") {
		joined = "/" + joined
	}
	return NewPackURI(joined)
}

// String returns the pack URI as a plain string.
func (u PackURI) String() string { return string(u) }

// BaseURI is the directory portion, e.g. "/ppt/slides" for
// "/ppt/slides/slide1.xml". For the package pseudo-partname "/" it is "/".
func (u PackURI) BaseURI() string {
	dir, _ := splitPath(string(u))
	return dir
}

// Ext is the extension without its leading period, e.g. "xml".
//
// It follows posixpath.splitext, NOT path.Ext: a basename made only of leading
// dots has no extension, so "/_rels/.rels" yields "" rather than "rels". Go's
// path.Ext would call that a ".rels" extension, which would put every .rels
// part under the wrong content-type default.
func (u PackURI) Ext() string {
	_, rawExt := pySplitExt(string(u))
	return strings.TrimPrefix(rawExt, ".")
}

// pySplitExt mirrors posixpath.splitext.
//
// The extension is the text from the last dot in the basename, except that
// leading dots are part of the name: ".rels" splits to (".rels", ""), while
// ".hidden.txt" splits to (".hidden", ".txt").
func pySplitExt(p string) (root, ext string) {
	dir, base := splitPath(p)
	_ = dir

	// Skip the run of leading dots; a dot within it never starts an extension.
	i := 0
	for i < len(base) && base[i] == '.' {
		i++
	}
	dot := strings.LastIndexByte(base[i:], '.')
	if dot < 0 {
		return p, ""
	}
	cut := len(p) - len(base) + i + dot
	return p[:cut], p[cut:]
}

// Filename is the last path segment, e.g. "slide1.xml". It is "" for "/".
func (u PackURI) Filename() string {
	_, file := splitPath(string(u))
	return file
}

// Idx is the numeric suffix of an "array" partname and whether one is present:
// 21 for "/ppt/slides/slide21.xml", absent for "/ppt/presentation.xml".
func (u PackURI) Idx() (int, bool) {
	filename := u.Filename()
	if filename == "" {
		return 0, false
	}
	stemFull, _ := pySplitExt(filename)
	stem := stemFull
	m := filenameRe.FindStringSubmatch(stem)
	if m == nil || m[2] == "" {
		return 0, false
	}
	n, err := strconv.Atoi(m[2])
	if err != nil {
		return 0, false
	}
	return n, true
}

// Membername is the pack URI without its leading slash, which is the form used
// as the zip member name. It is "" for the package pseudo-partname "/".
func (u PackURI) Membername() string { return strings.TrimPrefix(string(u), "/") }

// RelativeRef returns a reference to this item relative to baseURI, e.g.
// "../slideLayouts/slideLayout1.xml" from "/ppt/slides".
func (u PackURI) RelativeRef(baseURI string) string {
	// python-pptx special-cases a root baseURI to work around a posixpath bug.
	if baseURI == "/" {
		return strings.TrimPrefix(string(u), "/")
	}
	return relPath(baseURI, string(u))
}

// RelsURI is the pack URI of the .rels part for this item, e.g.
// "/ppt/slides/_rels/slide1.xml.rels".
func (u PackURI) RelsURI() PackURI {
	relsFilename := u.Filename() + ".rels"
	return PackURI(path.Join(u.BaseURI(), "_rels", relsFilename))
}

// splitPath mirrors posixpath.split: the directory keeps its trailing slash
// only when it is the root.
func splitPath(p string) (dir, file string) {
	i := strings.LastIndex(p, "/")
	if i < 0 {
		return "", p
	}
	if i == 0 {
		return "/", p[1:]
	}
	return p[:i], p[i+1:]
}

// relPath returns target expressed relative to base, both absolute POSIX paths.
//
// Ported from posixpath.relpath. Go's stdlib has filepath.Rel, but that is
// platform-specific and would use backslashes on Windows; pack URIs are always
// POSIX.
func relPath(base, target string) string {
	baseParts := splitNonEmpty(base)
	targetParts := splitNonEmpty(target)

	i := 0
	for i < len(baseParts) && i < len(targetParts) && baseParts[i] == targetParts[i] {
		i++
	}

	var out []string
	for range baseParts[i:] {
		out = append(out, "..")
	}
	out = append(out, targetParts[i:]...)
	if len(out) == 0 {
		return "."
	}
	return strings.Join(out, "/")
}

func splitNonEmpty(p string) []string {
	var out []string
	for _, s := range strings.Split(p, "/") {
		if s != "" {
			out = append(out, s)
		}
	}
	return out
}
