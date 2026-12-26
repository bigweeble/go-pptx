package oxml

import (
	"fmt"
	"strconv"
	"strings"
	"sync"
)

// XPath support covers exactly the abbreviated syntax python-pptx uses — 46
// distinct expressions across the library — rather than XPath 1.0 in full
// (spec §4.6).
//
// Supported: the child, descendant-or-self (`//`), self (`.`), parent (`..`)
// and `ancestor::` axes; name tests `pfx:local` and `*`; predicates that are
// positional (`[1]`), attribute-valued (`[@val="none"]`, `[@idx=3]`), or a
// nested relative path (`[c:idx[@val="3"]]`); and the terminal selections
// `@attr` and `text()`.
//
// Anything outside that set panics at compile time naming the expression, so an
// unsupported construct fails loudly on first use rather than silently
// returning nothing.

type axisKind uint8

const (
	axisChild axisKind = iota
	axisDescendantOrSelf
	axisSelf
	axisParent
	axisAncestor
	axisRoot
	// axisRootMatch selects the root element and applies the step's name test
	// to it. XPath's "/" selects the document node, so "/p:sld" matches the
	// root element as a child of that document node — not a child of the root.
	axisRootMatch
)

type terminalKind uint8

const (
	terminalNodes terminalKind = iota
	terminalAttr
	terminalText
)

type predKind uint8

const (
	predPosition predKind = iota
	predAttrEquals
	predAttrExists
	predPath
)

type predicate struct {
	kind  predKind
	pos   int
	attr  string
	value string
	path  *compiledPath
}

type xstep struct {
	axis  axisKind
	name  string // "" with axisDescendantOrSelf means "any node"
	preds []predicate
}

type compiledPath struct {
	expr     string
	absolute bool
	steps    []xstep
	terminal terminalKind
	termName string
}

var (
	xpathCacheMu sync.RWMutex
	xpathCache   = map[string]*compiledPath{}
)

func compileXPath(expr string) *compiledPath {
	xpathCacheMu.RLock()
	if p, ok := xpathCache[expr]; ok {
		xpathCacheMu.RUnlock()
		return p
	}
	xpathCacheMu.RUnlock()

	p := parseXPath(expr)

	xpathCacheMu.Lock()
	xpathCache[expr] = p
	xpathCacheMu.Unlock()
	return p
}

func xpathPanic(expr, why string) {
	panic(fmt.Sprintf("oxml: unsupported XPath expression %q: %s", expr, why))
}

func parseXPath(expr string) *compiledPath {
	p := &compiledPath{expr: expr}
	s := strings.TrimSpace(expr)
	if s == "" {
		xpathPanic(expr, "empty expression")
	}

	rootFirstStep := false
	if strings.HasPrefix(s, "//") {
		p.absolute = true
		p.steps = append(p.steps, xstep{axis: axisRoot})
		p.steps = append(p.steps, xstep{axis: axisDescendantOrSelf})
		s = s[2:]
	} else if strings.HasPrefix(s, "/") {
		p.absolute = true
		rootFirstStep = true
		s = s[1:]
	}

	for _, raw := range splitSteps(expr, s) {
		if raw == "" {
			continue
		}
		p.steps = append(p.steps, parseStep(expr, raw, p))
	}

	// For a leading single "/", the first step names the root element itself.
	if rootFirstStep && len(p.steps) > 0 && p.steps[0].axis == axisChild {
		p.steps[0].axis = axisRootMatch
	}

	// A terminal @attr or text() is recorded on the path and removed from the
	// step list, because it selects strings rather than nodes.
	if n := len(p.steps); n > 0 {
		last := p.steps[n-1]
		switch {
		case strings.HasPrefix(last.name, "@"):
			if len(last.preds) > 0 {
				xpathPanic(expr, "predicates on an attribute step are not supported")
			}
			p.terminal = terminalAttr
			p.termName = last.name[1:]
			p.steps = p.steps[:n-1]
		case last.name == "text()":
			p.terminal = terminalText
			p.steps = p.steps[:n-1]
		}
	}
	return p
}

// splitSteps splits a path on '/' while respecting brackets, and turns "//"
// into an explicit descendant-or-self step.
func splitSteps(expr, s string) []string {
	var out []string
	depth, start := 0, 0
	for i := 0; i < len(s); i++ {
		switch s[i] {
		case '[':
			depth++
		case ']':
			depth--
		case '/':
			if depth != 0 {
				continue
			}
			out = append(out, s[start:i])
			if i+1 < len(s) && s[i+1] == '/' {
				out = append(out, "//")
				i++
			}
			start = i + 1
		}
	}
	if depth != 0 {
		xpathPanic(expr, "unbalanced brackets")
	}
	out = append(out, s[start:])
	return out
}

func parseStep(expr, raw string, p *compiledPath) xstep {
	if raw == "//" {
		return xstep{axis: axisDescendantOrSelf}
	}

	st := xstep{axis: axisChild}

	if strings.HasPrefix(raw, "ancestor::") {
		st.axis = axisAncestor
		raw = strings.TrimPrefix(raw, "ancestor::")
	} else if i := strings.Index(raw, "::"); i >= 0 {
		xpathPanic(expr, "unsupported axis "+raw[:i])
	}

	name, predsPart := raw, ""
	if i := strings.IndexByte(raw, '['); i >= 0 {
		name, predsPart = raw[:i], raw[i:]
	}

	switch name {
	case ".":
		st.axis = axisSelf
	case "..":
		st.axis = axisParent
	}
	st.name = name

	for _, pr := range splitPredicates(expr, predsPart) {
		st.preds = append(st.preds, parsePredicate(expr, pr))
	}
	return st
}

func splitPredicates(expr, s string) []string {
	var out []string
	depth, start := 0, 0
	for i := 0; i < len(s); i++ {
		switch s[i] {
		case '[':
			if depth == 0 {
				start = i + 1
			}
			depth++
		case ']':
			depth--
			if depth == 0 {
				out = append(out, s[start:i])
			}
		}
	}
	if depth != 0 {
		xpathPanic(expr, "unbalanced predicate brackets")
	}
	return out
}

func parsePredicate(expr, s string) predicate {
	s = strings.TrimSpace(s)

	if n, err := strconv.Atoi(s); err == nil {
		if n < 1 {
			xpathPanic(expr, "position predicates are 1-based")
		}
		return predicate{kind: predPosition, pos: n}
	}

	if strings.HasPrefix(s, "@") {
		body := s[1:]
		if i := strings.IndexByte(body, '='); i >= 0 {
			attr := strings.TrimSpace(body[:i])
			val := strings.TrimSpace(body[i+1:])
			val = strings.Trim(val, `"'`) // numeric comparisons appear unquoted
			return predicate{kind: predAttrEquals, attr: attr, value: val}
		}
		return predicate{kind: predAttrExists, attr: body}
	}

	// Anything else is a relative path that must select at least one node,
	// e.g. [c:rich] or [c:idx[@val="3"]].
	return predicate{kind: predPath, path: compileXPath(s)}
}

// ---------------------------------------------------------------------------
// Evaluation
// ---------------------------------------------------------------------------

// XPath evaluates expr against e and returns the selected elements.
//
// It panics if expr selects strings rather than nodes; use XPathStrings for
// `@attr` and `text()` expressions.
func (e *Element) XPath(expr string) []*Element {
	p := compileXPath(expr)
	if p.terminal != terminalNodes {
		panic(fmt.Sprintf("oxml: XPath %q selects strings; use XPathStrings", expr))
	}
	return p.evalNodes(e)
}

// XPathStrings evaluates expr against e and returns the selected strings.
//
// python-pptx's .xpath() returns a heterogeneous list; go-pptx splits the node
// and string cases into two methods.
func (e *Element) XPathStrings(expr string) []string {
	p := compileXPath(expr)
	nodes := p.evalNodes(e)

	switch p.terminal {
	case terminalAttr:
		out := make([]string, 0, len(nodes))
		for _, n := range nodes {
			if v, ok := n.Get(p.termName); ok {
				out = append(out, v)
			}
		}
		return out
	case terminalText:
		out := make([]string, 0, len(nodes))
		for _, n := range nodes {
			if n.Text != "" {
				out = append(out, n.Text)
			}
		}
		return out
	default:
		panic(fmt.Sprintf("oxml: XPath %q selects nodes; use XPath", expr))
	}
}

// XPathFirst returns the first element expr selects, or nil.
func (e *Element) XPathFirst(expr string) *Element {
	if nodes := e.XPath(expr); len(nodes) > 0 {
		return nodes[0]
	}
	return nil
}

func (p *compiledPath) evalNodes(ctx *Element) []*Element {
	cur := []*Element{ctx}
	for _, st := range p.steps {
		cur = applyStep(cur, st)
		if len(cur) == 0 {
			return nil
		}
	}
	return cur
}

func applyStep(ctx []*Element, st xstep) []*Element {
	var out []*Element
	seen := map[*Element]bool{}

	add := func(n *Element) {
		if n == nil || seen[n] {
			return
		}
		seen[n] = true
		out = append(out, n)
	}

	for _, c := range ctx {
		// Candidates from the axis, then filtered by the name test.
		var cands []*Element
		switch st.axis {
		case axisRoot, axisRootMatch:
			cands = []*Element{c.Root()}
		case axisSelf:
			cands = []*Element{c}
		case axisParent:
			if c.Parent != nil {
				cands = []*Element{c.Parent}
			}
		case axisAncestor:
			for a := c.Parent; a != nil; a = a.Parent {
				cands = append(cands, a)
			}
		case axisDescendantOrSelf:
			c.Iter(func(n *Element) bool {
				cands = append(cands, n)
				return true
			})
		case axisChild:
			for _, ch := range c.Children {
				if ch.Kind == NodeElement {
					cands = append(cands, ch)
				}
			}
		}

		matched := cands[:0:0]
		for _, n := range cands {
			if matchesName(n, st) {
				matched = append(matched, n)
			}
		}

		// Predicates are applied per context node, so position() counts within
		// this context's own matches — the XPath rule, and what makes
		// "./c:ser[1]" mean the first c:ser of each context rather than the
		// first overall.
		matched = applyPredicates(matched, st.preds)
		for _, n := range matched {
			add(n)
		}
	}
	return out
}

func matchesName(n *Element, st xstep) bool {
	switch st.axis {
	case axisRoot, axisSelf, axisParent:
		return true
	}
	if st.axis == axisRootMatch {
		return n.Kind == NodeElement && (st.name == "*" || n.Tag == st.name)
	}
	switch st.name {
	case "", "*":
		// An empty name on descendant-or-self is the "//" connector, which
		// selects every node; a following step applies the real name test.
		return st.axis != axisDescendantOrSelf || st.name == "" || n.Kind == NodeElement
	}
	return n.Kind == NodeElement && n.Tag == st.name
}

func applyPredicates(nodes []*Element, preds []predicate) []*Element {
	for _, pr := range preds {
		if len(nodes) == 0 {
			return nodes
		}
		switch pr.kind {
		case predPosition:
			if pr.pos <= len(nodes) {
				nodes = []*Element{nodes[pr.pos-1]}
			} else {
				nodes = nil
			}
		case predAttrEquals:
			kept := nodes[:0:0]
			for _, n := range nodes {
				if v, ok := n.Get(pr.attr); ok && v == pr.value {
					kept = append(kept, n)
				}
			}
			nodes = kept
		case predAttrExists:
			kept := nodes[:0:0]
			for _, n := range nodes {
				if _, ok := n.Get(pr.attr); ok {
					kept = append(kept, n)
				}
			}
			nodes = kept
		case predPath:
			kept := nodes[:0:0]
			for _, n := range nodes {
				if len(pr.path.evalNodes(n)) > 0 {
					kept = append(kept, n)
				}
			}
			nodes = kept
		}
	}
	return nodes
}
