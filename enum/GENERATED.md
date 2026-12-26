# Generated enum sources

`action.go`, `chart.go`, `dml.go`, `lang.go`, `shapes.go` and `text.go` are
generated from python-pptx's enum classes. Do not edit them by hand —
`TestGeneratedFilesAreUpToDate` will fail.

To regenerate after changing the generator or repinning python-pptx:

    make venv
    .reference/venv/bin/python internal/tools/enumgen/enumgen.py enum/
    gofmt -w enum/

`enum.go` (the table runtime) and `progid.go` are hand-written.

Python enum *member aliases* — a second name bound to an already-defined value,
such as `MSO_LANGUAGE_ID.KYRGYZ` for `KIRGHIZ` — are emitted as Go alias
constants (`MSO_LANGUAGE_ID_KYRGYZ = MSO_LANGUAGE_ID_KIRGHIZ`) but deliberately
get no `member{}` table entry, since they are not distinct members. The three
that exist therefore add constants without changing the 710-member total that
`TestEnumMemberParity` pins.
