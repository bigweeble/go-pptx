# Design

How go-pptx is put together, and why. Code comments cite these sections as
"spec §N".

## 1. Goal

A port of [python-pptx](https://github.com/scanny/python-pptx) 1.0.2 (commit
`278b47b`) to Go, with the same object model, the same method names and, as far
as possible, the same XML output. Fidelity comes first. The places where output
deliberately differs are listed in [differences.md](differences.md).

Not goals: Python-only ergonomics with no Go equivalent (operator overloading,
slicing, keyword arguments), and legacy binary `.ppt` files.

## 2. Constraints

**A vetted dependency allow-list.** The standard library, plus
`golang.org/x/image` and the `golang.org/x/text` it pulls in. A nearly
dependency-free module is easier to adopt and audit. Text measurement is the
exception because `x/image/font/sfnt` is the closest equivalent to what
python-pptx uses Pillow for. `nodeps_test.go` enforces the list.

Python is needed only by the parity tests, which skip when it is absent.

**No import cycles.** python-pptx relies on deferred imports throughout
(`slide.py` → `shapes/shapetree.py` → `parts/slide.py` → `slide.py`). Go forbids
cycles, which forces the flat root package described in §3.

**Byte-level XML fidelity.** lxml's serialization differs from `encoding/xml`'s
in ways that would show up in every part, so the serializer is hand-written
(§4.5).

## 3. Package layout

| Package | Contents |
|---|---|
| `pptx` (root) | The public API: presentations, slides, shapes, text, tables, charts, formatting |
| `oxml` | XML tree, parser, serializer, XPath and element wrappers |
| `opc` | The zip package: parts, relationships, content types, size limits |
| `enum` | Enumerations, mostly generated from python-pptx (see `enum/GENERATED.md`) |
| `util` | `Length` and its unit constructors |
| `exc` | Typed errors |
| `templates` | Embedded default template, themes and icons, copied from python-pptx |
| `internal/xlsx` | Minimal workbook writer, in place of XlsxWriter |
| `internal/imgmeta` | Image header parsing, in place of Pillow |
| `internal/fontmetrics` | Font discovery and text measurement |
| `internal/pyexec` | Runs the reference Python library from tests |
| `internal/tools` | Python generators for `enum`, `spec.go` and `opc` constants |

File names in the root package follow the Python path (`shapes_shapetree.go` is
`shapes/shapetree.py`), and most files name their origin in a "Ported from"
comment.

The root is flat because every domain object refers to its part and every part
constructs domain objects, so shapes, text, charts and parts are all in one
import cycle. Breaking it with interfaces would add indirection at nearly every
call site for no benefit to users.

Flattening causes one naming clash: `Category` and `Categories` exist in both
`chart/category.py` and `chart/data.py`. The types used to author a chart carry a
`ChartData` prefix (`ChartDataCategory`, `ChartDataCategories`).

## 4. The oxml layer

This replaces lxml and python-pptx's `xmlchemy` declarations.

### 4.1 The tree

`Element` is the one concrete, mutable node type. It is built from an
`encoding/xml` token stream rather than by struct unmarshaling, so elements the
library does not model survive a load and save. `Text` and `Tail` follow lxml's
model.

Tags are canonicalized to python-pptx's fixed prefixes for matching, so code can
look for `a:blip` whatever prefix the file used. The document's own spelling is
kept separately and used when serializing.

### 4.2 Element classes are zero-cost wrappers

lxml picks a Python class for each element at parse time. Here the `CT_*` types
are structs wrapping `*Element`, constructed on access:

```go
type CT_CommonSlideData struct{ *Element }

func (e *CT_CommonSlideData) Bg() *CT_Background {
    if n := e.Find("p:bg"); n != nil {
        return &CT_Background{n}
    }
    return nil
}
```

There is no registry, and identity comparisons work through the underlying
pointer.

### 4.3 Tree navigation

`*Element` has the primitives that `xmlchemy` generates code from: `Find`,
`FindAll`, `FirstChildFoundIn`, `InsertElementBefore`, `GetOrAdd` and
`RemoveAll`. Schema child order is kept as a package-level sequence, and an
insertion names its successors by slicing it (`commonSlideDataSeq[1:]`), exactly
as python-pptx slices `_tag_seq`.

### 4.4 Simple types

The `ST_*` types convert and validate attribute values through `FromXML`,
`ToXML` and `Validate`. Setting an optional attribute to its default removes it,
as in python-pptx.

Enum conversion errors must be propagated. `enum.<TYPE>_FromXML` returns
`(0, error)` on failure, and 0 is a valid member of many enumerations, so
discarding the error would turn an unknown value into a valid one.

### 4.5 Parsing and serialization

Both ends were measured directly against lxml 6.1.1 driving python-pptx 1.0.2.

**The two calls python-pptx actually makes:**

```python
oxml_parser = etree.XMLParser(remove_blank_text=True, resolve_entities=False)
serialize_part_xml = etree.tostring(elm, encoding="UTF-8", standalone=True)
```

**Serializer rules.**

| Aspect | lxml (measured) | `encoding/xml` | go-pptx |
|---|---|---|---|
| XML declaration | `<?xml version='1.0' encoding='UTF-8' standalone='yes'?>\n` — single quotes | double quotes, no `standalone` | match lxml |
| Empty elements | `<a:noFill/>` | `<a:noFill></a:noFill>` | match lxml |
| Non-ASCII | raw UTF-8 bytes | raw UTF-8 | match |
| Namespace prefixes | preserved exactly as declared, per-element, never hoisted or deduplicated | rewritten, `xmlns:_xmlns` artifacts | preserve |
| Attribute order | insertion order; re-setting an existing attribute keeps its **original position** | insertion order | match lxml |
| Comments, PIs | preserved | — | preserve |
| CDATA | **not** preserved — collapsed to escaped text | — | match lxml |

**Escaping — the exact sets.** These differ between text and attribute values,
and neither matches `encoding/xml`:

| Character | In text | In attribute value |
|---|---|---|
| `&` | `&amp;` | `&amp;` |
| `<` | `&lt;` | `&lt;` |
| `>` | `&gt;` | `&gt;` |
| `"` | literal | `&quot;` |
| `'` | literal | literal |
| tab `0x09` | literal | `&#9;` |
| LF `0x0A` | literal | `&#10;` |
| CR `0x0D` | `&#13;` | `&#13;` |

Control characters other than tab/LF/CR are illegal in XML 1.0; lxml raises
rather than escaping them, so the Go writer rejects them too.

**Parser rules.** `remove_blank_text=True` is not cosmetic — it changes the tree,
so a load→save round trip of a third-party deck is not byte-preserving unless the
Go parser reproduces it exactly. Measured behavior:

| Input shape | Result |
|---|---|
| Whitespace-only text, element has **no** element children | **preserved** (`<a:t>   </a:t>` survives — significant for text runs) |
| Whitespace-only text, element **has** element children | stripped |
| Whitespace-only tail between or after children | stripped |
| Text containing any non-whitespace | preserved entirely, surrounding whitespace included |
| Any of the above under `xml:space="preserve"` | preserved |

The first and last rows are the ones that matter: `<a:t>` run content is
whitespace-significant, and getting this wrong silently corrupts text.
`resolve_entities=False` means entity references are not expanded.

### 4.6 XPath

python-pptx uses 46 distinct XPath expressions, all abbreviated syntax. Rather
than an XPath 1.0 engine, a small compiled evaluator with a compile cache covers
exactly the constructs in use:

- axes: `/`, `//`, `.`, `..`, `ancestor::`
- name tests: `c:ser`, `*`
- predicates: positional `[1]`, attribute `[@val="none"]`, nested path
  `[c:idx[@val="3"]]`
- terminal selections: `@cx`, `text()`

Python's `.xpath()` returns a heterogeneous list; Go splits this into
`XPath(expr) []*Element` and `XPathStrings(expr) []string`. Any expression
outside the supported subset panics at compile time with the offending
expression — a programmer error, caught by the first test that exercises it.

## 5. The opc layer

`opc` depends only on `oxml` and keeps python-pptx's structure: `PackURI`, the
package reader and writer, parts, relationships and content types.

`opc/limits.go` has no python-pptx counterpart. It bounds the memory an untrusted
file can make the reader use, both when unzipping and when parsing.

**Zip determinism.** Three measured facts define what fidelity can mean here:

1. `_ZipPkgWriter` calls `zipf.writestr(membername, blob)` with a plain string
   name, so Python's `zipfile` stamps each member with **current wall-clock
   time**. Two python-pptx runs seconds apart produce different `.pptx` bytes.
   python-pptx is not byte-reproducible against *itself*.
2. Go's `compress/flate` cannot reproduce zlib's deflate stream at any level.
   For `ppt/presentation.xml` (3,196 bytes raw), zlib emits 558 bytes and Go
   emits 567 at levels 5–9, with a different byte sequence at every level. Go's
   flate is an independent implementation with different match-finding; this is
   not a tunable.
3. What python-pptx *is* deterministic about, verified across two runs: the
   member set, the member order, and the decompressed bytes of every member.

Therefore whole-file byte equality is not the target, because it is not a
property python-pptx possesses. The target is the strongest property that is
well-defined: **identical member set, identical member order, and byte-identical
decompressed content for every member** (§11).

Go's `archive/zip` is still configured to match python-pptx's container
metadata where it is free to do so — `Deflate` method, `create_system` = Unix,
external attributes `0600`, no data-descriptor flag bits — so the container
differs only in compressed bytes and timestamps.

## 6. The domain layer

A class-for-class port. Python inheritance becomes embedding. Go has no virtual
dispatch, so where a python-pptx base class calls a method its subclass
overrides, the Go type has to define that method itself.

Collections have `Len()`, `At(i)` and `All()`, which returns an iterator.
`Shape` is an interface, and iterating a slide's shapes yields the concrete type
for each element.

## 7. Enums

Members are prefixed with their type name, since Go constants are
package-scoped: `MSO_SHAPE.ROUNDED_RECTANGLE` is
`enum.MSO_SHAPE_ROUNDED_RECTANGLE`.

**Lookup order is first-wins, and this is load-bearing.** `BaseXmlEnum.from_xml`
resolves with `next(...)` over members in declaration order, so when two members
share an XML value the *first* declared one wins. Six such collisions exist —
`MSO_LANGUAGE_ID."en-US"` (ENGLISH_US, GAELIC_SCOTLAND, NO_PROOFING) and five in
`MSO_AUTO_SHAPE_TYPE` (callout variants). A Go map populated by a naive loop is
last-wins and silently resolves all six to the wrong member; `lang="en-US"`, the
common case in real decks, would yield NO_PROOFING instead of ENGLISH_US. The
differential harness cannot catch this, because every colliding member emits the
same string on the way out. The XML index must therefore skip a key that is
already present.

Some members, such as the `MIXED` sentinels, have no XML value. `ToXML` returns
an error for them. `MustToXML` panics instead, and is only for values a setter
has already validated.

## 8. Units

`util.Length` is an `int64` count of EMU. Python's `Inches`, `Pt` and similar
subclasses exist only as constructors, so here they are functions.

**Two arithmetic details, read from the source rather than assumed**:

1. The constructors use `int(inches * _EMUS_PER_INCH)` — **truncation toward
   zero**, not rounding. Go's `int64(f)` conversion also truncates toward zero,
   so these port as a direct conversion with no rounding helper. There is no
   banker's rounding anywhere in `util.py`.
2. `Length.centipoints` uses `self // _EMUS_PER_CENTIPOINT` — **floor**
   division, which differs from Go's `/` for negative values (Python
   `-300 // 127 == -3`; Go `-300 / 127 == -2`). `Length` is signed — offsets and
   adjustment values can be negative — so `Centipoints()` implements floor
   division explicitly rather than relying on `/`.

Both details are covered by a unit test that compares against values captured from
Python across positive, negative, and zero inputs.

**`Length` must never gain a `String()` method.** `ST_Coordinate.convert_to_xml`
is `str(value)` — the bare integer — so `fmt.Sprint(length)` must yield digits
and nothing else. A `String()` returning `"914400 EMU"` or an inches rendering
would silently corrupt every `%v` call site while leaving every `%d` site
working: invisible in review, and invisible to unit tests that use `%d`. A guard
test in `util/util_test.go` pins the formatting.

## 9. Error handling

Errors are returned where python-pptx raises a *recoverable* error: file I/O,
image and media loading, chart creation, key-style lookups, enum conversion and
values it validates with `ValueError`.

Pure XML mutations and reads, such as `SetLeft`, `SetText` and `AddParagraph`,
return no error.

Broken invariants panic with a typed value from `exc`: a missing required child
or attribute, an out-of-range `At(i)` on most collections, or an unsupported
XPath expression. They mean that the XML is corrupt or the API was misused.

Message text is not part of the port. Only the error type, and whether it is
returned or panics, follow python-pptx.

### 9.1 Mapping Python exceptions

| Python exception | Go treatment |
|---|---|
| `ValueError` | `*exc.ValueError`, returned |
| `NotImplementedError` | `*exc.NotImplementedError`, returned |
| `TypeError` | `*exc.TypeError`, returned |
| `KeyError` | `*exc.KeyError`, returned |
| `PackageNotFoundError` | `*exc.PackageNotFoundError`, returned |
| `InvalidXmlError` | `*exc.InvalidXmlError`, panics |
| `IndexError`, `AttributeError` | panics |
| `OSError` | the underlying `error`, wrapped |

## 10. Replacing the Python dependencies

- **lxml** is replaced by `oxml` (§4).
- **Pillow** is used for image format, size and DPI, which `internal/imgmeta`
  reads from image headers, and for measuring text, which `internal/fontmetrics`
  does with `sfnt`.
- **XlsxWriter** is used for the workbook embedded in a chart, which PowerPoint
  opens for "Edit Data". `internal/xlsx` writes a minimal one. It is not
  byte-identical to XlsxWriter's, so tests compare its contents instead.

## 11. Verification

The parity tests run the same operation through python-pptx and go-pptx and
compare the results. They sit beside the code they test and call Python through
`internal/pyexec`.

- Loading and saving the default template must give the same parts with the same
  decompressed bytes as python-pptx gives. Compressed bytes and timestamps are
  excluded, for the reasons in §5.
- Files written by go-pptx are opened by python-pptx, which reads the values
  back.
- Lower layers are compared directly with lxml, Pillow and openpyxl, and with
  python-pptx's own enum classes.

Tests build their presentations in code. The only presentation in the repository
is the default template from python-pptx, and `.gitignore` refuses any other.
