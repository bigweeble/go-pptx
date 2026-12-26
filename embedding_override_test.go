package pptx_test

import (
	"go/ast"
	"go/parser"
	"go/token"
	"io/fs"
	"path/filepath"
	"sort"
	"strings"
	"testing"
)

// Go's embedding is not virtual dispatch, and this port is a translation of a
// library that leans on inheritance throughout.
//
// When python-pptx has a subclass override a method, the natural translation is
// to embed the base struct and define the method again on the outer type. That
// works for direct calls and silently fails for indirect ones: a base method
// calling the overridden method on its own receiver binds to the base version
// at compile time, so the override is skipped. Nothing warns, and the wrong
// element is read.
//
// That is not hypothetical here. CT_GroupShape and CT_GraphicalObjectFrame both
// overrode Xfrm and GetOrAddXfrm, which left twenty-eight inherited accessors
// reaching for a `p:spPr` that neither element has — a panic on any group
// shape's SetLeft. The fix was to push the per-tag difference down into the base
// method so there is nothing to override.
//
// This test fails on any new instance of the pattern. The remedy is the same:
// move the varying behaviour into the base rather than shadowing it, or if the
// types genuinely must diverge, stop embedding and restate the surface in full.
func TestNoShadowedMethodsReachedThroughEmbedding(t *testing.T) {
	pkg, err := loadRepoPackages()
	if err != nil {
		t.Fatal(err)
	}

	var findings []string
	for outer, bases := range pkg.embeds {
		for _, base := range bases {
			for _, name := range pkg.methodNames(outer) {
				if !pkg.hasMethod(base, name) {
					continue // not an override
				}
				for _, caller := range pkg.callersOfOwnMethod(base, name) {
					findings = append(findings, outer+" embeds "+base+
						" and overrides "+name+"(), but "+base+"."+caller+
						"() calls it on its own receiver, so the override is skipped")
				}
			}
		}
	}

	sort.Strings(findings)
	if len(findings) > 0 {
		t.Errorf("%d call path(s) skip an override because of embedding:", len(findings))
		for _, f := range findings {
			t.Errorf("  %s", f)
		}
	}
}

// repoPackages holds the parsed shape of every non-test type in the module.
type repoPackages struct {
	// embeds maps a struct name to the names of the types it embeds.
	embeds map[string][]string
	// methods maps a type name to its method names.
	methods map[string]map[string]bool
	// calls maps a type name to, for each of its methods, the set of sibling
	// methods that method invokes on its own receiver.
	calls map[string]map[string][]string
}

func (p *repoPackages) methodNames(typ string) []string {
	var out []string
	for name := range p.methods[typ] {
		out = append(out, name)
	}
	sort.Strings(out)
	return out
}

func (p *repoPackages) hasMethod(typ, name string) bool { return p.methods[typ][name] }

// callersOfOwnMethod returns the methods of typ that call name on their own
// receiver — the calls that bind to typ's version regardless of any override.
func (p *repoPackages) callersOfOwnMethod(typ, name string) []string {
	var out []string
	for method, called := range p.calls[typ] {
		if method == name {
			continue
		}
		for _, c := range called {
			if c == name {
				out = append(out, method)
				break
			}
		}
	}
	sort.Strings(out)
	return out
}

func loadRepoPackages() (*repoPackages, error) {
	p := &repoPackages{
		embeds:  map[string][]string{},
		methods: map[string]map[string]bool{},
		calls:   map[string]map[string][]string{},
	}
	fset := token.NewFileSet()

	err := filepath.WalkDir(".", func(path string, d fs.DirEntry, err error) error {
		if err != nil {
			return err
		}
		if d.IsDir() {
			// The walk root is named ".", so it must be let through explicitly
			// or the dot-prefix skip below discards the entire tree and this
			// test passes by examining nothing.
			if path == "." {
				return nil
			}
			// The vendored reference copy and the module cache are not ours.
			if name := d.Name(); strings.HasPrefix(name, ".") || name == "testdata" {
				return fs.SkipDir
			}
			return nil
		}
		if !strings.HasSuffix(path, ".go") || strings.HasSuffix(path, "_test.go") {
			return nil
		}

		file, err := parser.ParseFile(fset, path, nil, 0)
		if err != nil {
			return err
		}
		p.collect(file)
		return nil
	})
	if err != nil {
		return nil, err
	}
	return p, nil
}

func (p *repoPackages) collect(file *ast.File) {
	for _, decl := range file.Decls {
		switch d := decl.(type) {
		case *ast.GenDecl:
			p.collectEmbeds(d)
		case *ast.FuncDecl:
			p.collectMethod(d)
		}
	}
}

// collectEmbeds records the embedded types of each struct declaration.
func (p *repoPackages) collectEmbeds(d *ast.GenDecl) {
	for _, spec := range d.Specs {
		ts, ok := spec.(*ast.TypeSpec)
		if !ok {
			continue
		}
		st, ok := ts.Type.(*ast.StructType)
		if !ok {
			continue
		}
		for _, field := range st.Fields.List {
			// An embedded field is one with no name of its own.
			if len(field.Names) > 0 {
				continue
			}
			if name := typeName(field.Type); name != "" {
				p.embeds[ts.Name.Name] = append(p.embeds[ts.Name.Name], name)
			}
		}
	}
}

// collectMethod records a method and the sibling methods it calls on its own
// receiver.
func (p *repoPackages) collectMethod(d *ast.FuncDecl) {
	if d.Recv == nil || len(d.Recv.List) == 0 {
		return
	}
	recvType := typeName(d.Recv.List[0].Type)
	if recvType == "" {
		return
	}
	if p.methods[recvType] == nil {
		p.methods[recvType] = map[string]bool{}
	}
	p.methods[recvType][d.Name.Name] = true

	// A method with no receiver name cannot call anything on it.
	if len(d.Recv.List[0].Names) == 0 || d.Body == nil {
		return
	}
	recvName := d.Recv.List[0].Names[0].Name
	if recvName == "_" {
		return
	}

	var called []string
	ast.Inspect(d.Body, func(n ast.Node) bool {
		call, ok := n.(*ast.CallExpr)
		if !ok {
			return true
		}
		sel, ok := call.Fun.(*ast.SelectorExpr)
		if !ok {
			return true
		}
		ident, ok := sel.X.(*ast.Ident)
		if !ok || ident.Name != recvName {
			return true
		}
		called = append(called, sel.Sel.Name)
		return true
	})

	if len(called) > 0 {
		if p.calls[recvType] == nil {
			p.calls[recvType] = map[string][]string{}
		}
		p.calls[recvType][d.Name.Name] = called
	}
}

// typeName reduces *T, pkg.T and *pkg.T to T.
func typeName(expr ast.Expr) string {
	switch t := expr.(type) {
	case *ast.StarExpr:
		return typeName(t.X)
	case *ast.SelectorExpr:
		return t.Sel.Name
	case *ast.Ident:
		return t.Name
	case *ast.IndexExpr: // generic instantiation
		return typeName(t.X)
	}
	return ""
}
