package pptx_test

import (
	"os"
	"regexp"
	"sort"
	"strings"
	"testing"
)

// allowedModules is the complete set of modules this one may depend on.
//
// The port replaces lxml, XlsxWriter and Pillow's image handling with code in
// this repository, so the dependency list stays short by construction. Font
// measurement is the exception: it is the one place where reimplementing meant
// hand-rolling a TrueType parser, and golang.org/x/image/font/sfnt does that
// job properly — including the kern table, which the hand-rolled version
// ignored. golang.org/x/text arrives transitively, for decoding the name table.
//
// Both are golang.org/x repositories, released by the Go team on the Go release
// cycle. That is a materially different proposition from an arbitrary
// third-party module, which is why the list is an allow-list rather than a
// count: a new entry should be a deliberate decision, not a side effect of
// running `go mod tidy`.
var allowedModules = map[string]bool{
	"golang.org/x/image": true,
	"golang.org/x/text":  true,
}

var requireLine = regexp.MustCompile(`^\s*([\w./\-]+\.[\w./\-]+)\s+v\S+`)

// TestDependenciesAreVetted fails when go.mod gains a module that has not been
// considered here.
func TestDependenciesAreVetted(t *testing.T) {
	b, err := os.ReadFile("go.mod")
	if err != nil {
		t.Fatalf("reading go.mod: %v", err)
	}

	var unexpected []string
	inBlock := false

	for _, line := range strings.Split(string(b), "\n") {
		trimmed := strings.TrimSpace(line)
		if i := strings.Index(trimmed, "//"); i >= 0 {
			trimmed = strings.TrimSpace(trimmed[:i])
		}

		switch {
		case trimmed == "require (":
			inBlock = true
			continue
		case inBlock && trimmed == ")":
			inBlock = false
			continue
		}

		// A require may be a single line or an entry inside a block; normalize
		// both to the "module version" that follows the keyword.
		entry := trimmed
		if after, ok := strings.CutPrefix(trimmed, "require "); ok {
			entry = strings.TrimSpace(after)
		} else if !inBlock {
			continue
		}

		m := requireLine.FindStringSubmatch(entry)
		if m == nil {
			continue
		}
		if !allowedModules[m[1]] {
			unexpected = append(unexpected, m[1])
		}
	}

	sort.Strings(unexpected)
	for _, mod := range unexpected {
		t.Errorf("go.mod requires %q, which is not in allowedModules; "+
			"add it there deliberately or drop the dependency", mod)
	}
}

// TestAllowedModulesAreAllUsed keeps the allow-list from outliving its entries,
// so a dependency that is dropped does not leave permission behind for it to be
// reintroduced unnoticed.
func TestAllowedModulesAreAllUsed(t *testing.T) {
	b, err := os.ReadFile("go.mod")
	if err != nil {
		t.Fatalf("reading go.mod: %v", err)
	}
	for mod := range allowedModules {
		if !strings.Contains(string(b), mod) {
			t.Errorf("allowedModules permits %q but go.mod does not require it; "+
				"remove the entry", mod)
		}
	}
}
