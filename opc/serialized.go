package opc

import (
	"archive/zip"
	"bytes"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"time"

	"github.com/bigweeble/go-pptx/exc"
	"github.com/bigweeble/go-pptx/oxml"
)

// PackageReader provides access to the parts of a serialized OPC package.
//
// Ported from pptx.opc.serialized.PackageReader. Both zip files and directories
// holding an expanded package are supported, as in python-pptx.
type PackageReader struct {
	blobs map[PackURI][]byte
	// order preserves the package's own member order, which callers use when
	// they need to iterate parts as the file stores them.
	order []PackURI
}

// OpenPackageReader reads the package at path, which may be a .pptx file or a
// directory containing an expanded package.
func OpenPackageReader(path string) (*PackageReader, error) {
	fi, err := os.Stat(path)
	if err != nil {
		return nil, &exc.PackageNotFoundError{Path: path, Err: err}
	}
	if fi.IsDir() {
		return openDirPackageReader(path)
	}
	data, err := os.ReadFile(path)
	if err != nil {
		return nil, &exc.PackageNotFoundError{Path: path, Err: err}
	}
	r, err := NewPackageReaderFromBytes(data)
	if err != nil {
		// python-pptx raises PackageNotFoundError when the file is neither a
		// directory nor a zip, rather than surfacing a zip-format error.
		return nil, &exc.PackageNotFoundError{Path: path, Err: err}
	}
	return r, nil
}

// NewPackageReaderFromBytes reads a zip-format package from memory.
func NewPackageReaderFromBytes(data []byte) (*PackageReader, error) {
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return nil, fmt.Errorf("opc: reading zip package: %w", err)
	}

	if err := CheckExpandedSize(zr); err != nil {
		return nil, err
	}

	pr := &PackageReader{blobs: map[PackURI][]byte{}}
	limit := CurrentLimits().Expanded
	left := limit
	for _, f := range zr.File {
		if f.FileInfo().IsDir() {
			continue
		}
		rc, err := f.Open()
		if err != nil {
			return nil, fmt.Errorf("opc: opening package member %q: %w", f.Name, err)
		}
		// The declared sizes were checked above and archive/zip refuses a
		// member that inflates past its declared size; the running budget
		// keeps the bound even if either ever changes.
		blob, err := io.ReadAll(io.LimitReader(rc, left+1))
		rc.Close()
		if err != nil {
			return nil, fmt.Errorf("opc: reading package member %q: %w", f.Name, err)
		}
		if int64(len(blob)) > left {
			return nil, tooLarge("the package expands past %s", megabytes(limit))
		}
		left -= int64(len(blob))
		uri := PackURI("/" + f.Name)
		if _, seen := pr.blobs[uri]; !seen {
			pr.order = append(pr.order, uri)
		}
		pr.blobs[uri] = blob
	}
	return pr, nil
}

// openDirPackageReader reads an expanded package. Only regular files are read:
// a symbolic link could point outside the directory.
func openDirPackageReader(dir string) (*PackageReader, error) {
	pr := &PackageReader{blobs: map[PackURI][]byte{}}
	limit := CurrentLimits().Expanded
	left := limit
	err := filepath.Walk(dir, func(p string, info os.FileInfo, err error) error {
		if err != nil {
			return err
		}
		if !info.Mode().IsRegular() {
			return nil
		}
		rel, err := filepath.Rel(dir, p)
		if err != nil {
			return err
		}
		f, err := os.Open(p)
		if err != nil {
			return err
		}
		blob, err := io.ReadAll(io.LimitReader(f, left+1))
		f.Close()
		if err != nil {
			return err
		}
		if int64(len(blob)) > left {
			return tooLarge("the package expands past %s", megabytes(limit))
		}
		left -= int64(len(blob))
		uri := PackURI("/" + filepath.ToSlash(rel))
		pr.order = append(pr.order, uri)
		pr.blobs[uri] = blob
		return nil
	})
	if err != nil {
		return nil, &exc.PackageNotFoundError{Path: dir, Err: err}
	}
	return pr, nil
}

// Contains reports whether the package holds a part with this pack URI.
func (r *PackageReader) Contains(uri PackURI) bool {
	_, ok := r.blobs[uri]
	return ok
}

// Blob returns the bytes of the named part.
func (r *PackageReader) Blob(uri PackURI) ([]byte, error) {
	b, ok := r.blobs[uri]
	if !ok {
		return nil, &exc.KeyError{Msg: fmt.Sprintf("no member '%s' in package", uri)}
	}
	return b, nil
}

// RelsXMLFor returns the .rels bytes for partname, or nil when the part has no
// relationships item.
func (r *PackageReader) RelsXMLFor(partname PackURI) []byte {
	if b, ok := r.blobs[partname.RelsURI()]; ok {
		return b
	}
	return nil
}

// Partnames returns the pack URIs in the package, in the order stored.
func (r *PackageReader) Partnames() []PackURI {
	out := make([]PackURI, len(r.order))
	copy(out, r.order)
	return out
}

// zipMemberModified is the timestamp written for every member.
//
// python-pptx calls ZipFile.writestr with a plain string name, which stamps
// members with the CURRENT time — so its output is not reproducible run to run
// (measured; see the spec's zip-determinism section). go-pptx writes a fixed
// timestamp instead, making its own output deterministic. The differential
// harness compares decompressed part content and therefore does not care, and a
// stable timestamp is strictly friendlier for build reproducibility.
var zipMemberModified = time.Date(1980, 1, 1, 0, 0, 0, 0, time.UTC)

// PackageWriter writes a zip-format OPC package.
//
// Ported from pptx.opc.serialized.PackageWriter.
type PackageWriter struct{}

// WritePackage writes a .pptx file containing pkgRels, parts, a content-types
// stream derived from the parts, and a .rels item for each part that has
// relationships.
func WritePackage(w io.Writer, pkgRels *Relationships, parts []*Part) error {
	zw := zip.NewWriter(w)

	write := func(uri PackURI, blob []byte) error {
		hdr := &zip.FileHeader{
			Name:     uri.Membername(),
			Method:   zip.Deflate,
			Modified: zipMemberModified,
		}
		// Match python-pptx's zipfile defaults: Unix creator, 0600 permissions.
		hdr.CreatorVersion = 3 << 8 // Unix
		hdr.ExternalAttrs = 0o600 << 16
		f, err := zw.CreateHeader(hdr)
		if err != nil {
			return fmt.Errorf("opc: creating package member %q: %w", uri, err)
		}
		if _, err := f.Write(blob); err != nil {
			return fmt.Errorf("opc: writing package member %q: %w", uri, err)
		}
		return nil
	}

	writeXML := func(uri PackURI, e *oxml.Element) error {
		blob, err := serializeChecked(uri, e)
		if err != nil {
			return err
		}
		return write(uri, blob)
	}

	// Member order matches python-pptx: content types, package rels, then each
	// part followed immediately by its own rels item.
	if err := writeXML(ContentTypesURI, contentTypesXMLFor(parts).Element); err != nil {
		return err
	}
	if err := writeXML(PackageURI.RelsURI(), pkgRels.element().Element); err != nil {
		return err
	}
	for _, part := range parts {
		blob, err := part.Blob()
		if err != nil {
			return err
		}
		if err := write(part.Partname, blob); err != nil {
			return err
		}
		if part.Rels.Len() > 0 {
			if err := writeXML(part.Partname.RelsURI(), part.Rels.element().Element); err != nil {
				return err
			}
		}
	}
	return zw.Close()
}

// WritePackageFile writes the package to a file at path. The package is built in
// memory first, so one that cannot be saved leaves any existing file alone.
func WritePackageFile(path string, pkgRels *Relationships, parts []*Part) error {
	var buf bytes.Buffer
	if err := WritePackage(&buf, pkgRels, parts); err != nil {
		return err
	}
	if err := os.WriteFile(path, buf.Bytes(), 0o666); err != nil {
		return fmt.Errorf("opc: writing package file %q: %w", path, err)
	}
	return nil
}
