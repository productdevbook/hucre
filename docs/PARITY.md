# Read/write parity

What hucre reads, what it writes, and where those differ.

This exists because a gap you discover is worse than a gap you were told
about. v1 makes the public API a stability commitment, and part of that
commitment is being honest about the edges: everything below is either at
parity or listed here as an exception.

If you hit a loss that is **not** on this page, that is a bug — please
open an issue. That is the whole point of writing it down.

This page describes observed behaviour. [SPEC-COVERAGE.md](SPEC-COVERAGE.md)
compares schema vocabulary with names in source and sample files. A match
alone cannot tell you whether a feature survives a save. See the
[evidence guide](SPEC-PLAN.md).

## The one thing to read first

XLSX has **two** write paths, and they have different fidelity. Most
confusion about what hucre preserves comes from conflating them.

(Both, and the streaming writers, now serialize a cell through one
implementation — so an error value, `xml:space` handling and formula
result typing mean the same thing whichever writer you use. What differs
between the paths is what the _model_ can express, not how a cell is
written.)

|                | entry points             | behaviour                                                                                                                               |
| -------------- | ------------------------ | --------------------------------------------------------------------------------------------------------------------------------------- |
| **Authoring**  | `readXlsx` / `writeXlsx` | the workbook is rebuilt from the model. Only what `WriteSheet` and `WriteOptions` describe comes out                                    |
| **Round-trip** | `openXlsx` / `saveXlsx`  | retained opaque parts are copied byte-for-byte. Other parts are patched, rebuilt or dropped as [listed below](#editing-an-xlsx-package) |

So `readXlsx` → `writeXlsx` on a workbook with charts, macros or pivot
tables gives you a workbook without them. `openXlsx` → `saveXlsx` on the
same file can keep the originals. Keep the original sheet objects and
open the full workbook. Filtering out sheets or cells can lose them on save.

Pick the round-trip path when you are **editing someone's file**. Pick the
authoring path when you are **producing a new one**.

### Getting from one model to the other

`readXlsx` returns a `Workbook` and `writeXlsx` takes `WriteOptions`, and
neither is assignable to the other — `Chart` is not `SheetChart`, and
`PivotTable` is not `WritePivotTable`. `toWriteOptions` converts, drops
what the authoring model has no field for, and tells you what went:

```ts
import { readXlsx, toWriteOptions, writeXlsx } from "hucre"

const wb = await readXlsx(bytes)
wb.sheets[0].rows[0][0] = "edited"

const out = await writeXlsx(
  toWriteOptions(wb, {
    onDrop: ({ field, sheet, reason }) => console.warn(`dropped ${field}`, sheet, reason),
  }),
)
```

It reports the following fields when present — `kind`, `slicers`, `timelines`,
`threadedComments`, `charts`, `pivotTables` per sheet, and `themeColors`,
`externalLinks`, `cellImages`, `persons`, `pivotCaches`, `slicerCaches`,
`timelineCaches` per workbook — and `test/write-model.test.ts` derives
that set from the types, so a new field with no counterpart fails until
someone decides.

### Editing `rows` when the cell also has a `cells` entry

The writers let a `cells` entry win over `rows`. Entries returned by
`openXlsx`, `readXlsx` and `readOds({ readStyles: true })`, and copies made of them by `copyRange` and
`cloneSheet`, remember what they held: an edit made only to `rows` is
written, an edited entry wins, and a formula is left as it is. This holds for
`saveXlsx`, `writeXlsx` and `writeOds`. Without `readStyles`, `readOds`
remembers nothing, so on a cell that has an entry anyway — a
hyperlink or formula — edit the entry. A copy made with
`structuredClone`, a spread or a worker round trip is a new entry and wins.

## XLSX

### Read + write, at parity

Cell values and types, formulas (shared, array, dynamic and data table), rich text,
hyperlinks with tooltips, comments, checkboxes, the full cell style model
(fonts, pattern and gradient fills, borders including diagonal, every
alignment field, number formats, protection), merges, data validations,
all 15 conditional-rule types **including their dxf styles**, auto-filters
with value, custom, top-10, dynamic and date-group criteria, freeze and split panes, sheet protection, every
attribute of `CT_PageSetup` bar one — print areas, print titles, every
OOXML paper size (by name where hucre has one, by code otherwise) plus
custom `paperWidth` / `paperHeight` for the sizes that have none, page
order, first page number, draft and black-and-white, comment and error
printing, copies, DPI and printer defaults; the exception is `r:id`,
which points at a binary printer-settings part that only an edited file
can retain — headers and footers, sheet views
and tab colours, hidden and very-hidden sheets, tables, row and column
definitions (a row or column format included), manual page breaks,
outline properties, sparklines, text boxes, background images, images,
document properties, named ranges, the 1904 date system, workbook
protection and encryption. A fresh export uses the standard Office theme.

### Editing sheet positions

Coordinates are zero-based in the editing functions. The following inventory covers changes to the in-memory model.

| Operation                                                    | Positions handled                                                                                                                                                                                                                                                                                                                                                                      |
| ------------------------------------------------------------ | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `insertRows`, `deleteRows`, `insertColumns`, `deleteColumns` | Rows, detailed cells, notes, internal links, threads, row and column definitions, compact column ranges, merges, formula references and spans, data table inputs, validations and conditional rules across multiple areas, filters and criteria, tables and totals, drawings, chart series, sparklines, page breaks, print areas and titles, accessibility headers and pivot locations |
| `moveRows`                                                   | The same row positions and references as insertion and deletion, for moved and displaced rows                                                                                                                                                                                                                                                                                          |
| `sortRows`                                                   | Dense and sparse rows, detailed cells, row definitions, relative formulas, internal links, single-row merges and ranges, anchors, threads, headers, breaks and sparklines                                                                                                                                                                                                              |
| `copyRange`                                                  | Dense and sparse values, cell details including links and notes, enclosed merges, relative formulas, array extents, data table inputs, intersecting validations and conditional formats, sparklines                                                                                                                                                                                    |
| `cloneSheet`, `copySheetToWorkbook`                          | All modeled sheet fields, with explicit self-references redirected to the new name                                                                                                                                                                                                                                                                                                     |
| `hideColumns`, `hideRows`, `groupRows`                       | Column and row properties, including compact formats inherited by explicit column entries                                                                                                                                                                                                                                                                                              |
| `findCells`, `replaceCells`                                  | Dense row values or, with no rows, stored cells. Replacements update matching cell entries too.                                                                                                                                                                                                                                                                                        |
| `moveSheet`, `removeSheet`                                   | Tab order and active index. Removal also drops local names and invalidates references to the deleted sheet.                                                                                                                                                                                                                                                                            |

- Pass the workbook last when inserting or deleting rows or columns or moving rows, e.g. `insertRows(sheet, 1, 2, workbook)`, to update other sheets, scoped and qualified names, ODS base cells and worksheet pivot sources. Sheet-only calls cannot reach these.
- A deleted reference becomes `#REF!`. Surviving ranges shrink or expand. A move that would split a rectangle keeps the surviving span and applies the insertion there.
- Sorting keeps multi-row ranges at their coordinates and refuses multi-row merges. Drawings follow their start corner and keep their size during moves and sorts.
- Freeze counts and physical split distances stay fixed. Window selections live outside `Sheet` and follow the window preservation rules below.
- An image whose start corner is deleted is dropped. A deleted end corner keeps its index. Text boxes and charts clamp deleted corners to the cut.
- Range paste leaves sheet layout, tables, drawings, pivot definitions and threaded conversations in place. It keeps link destinations and translates relative formula references.
- Shared formulas can become individual formulas when copied, reordered or no longer derivable from their master. Partial array edits do not enforce application spill constraints.
- Formula edits handle A1 references, including sheet qualifiers and whole rows and columns. They do not recalculate caches, interpret strings as addresses, rename structured references or resolve 3-D and external workbook links.
- A sheet copy does not import workbook names, people or pivot caches. Editing model coordinates does not rewrite opaque package parts.

### Editing an XLSX package

`saveXlsx` links custom document properties from the package root. It
keeps the original XML when the values are unchanged. Editing
`properties.custom` rebuilds that part from the supported strings,
numbers, booleans and dates. Clearing it removes the part and its link.

Preserved pivot tables, slicers, timelines, threaded comments, drawings
and printer settings follow the original sheet object through insertions
and moves. So do the things a worksheet links to and hucre does not model:
query tables, OLE objects, form and ActiveX controls with their
`mc:AlternateContent` wrappers, sheet custom properties, header and footer
pictures, web publish items, custom views and worksheet extensions. Comment shapes
are merged into the drawing that holds form controls. Removing the sheet
drops its private parts. `cloneSheet` copies model data. It does not take
ownership of the original package parts. A clone can get its own drawing
for charts the writer can express. The source chart's own drawings stay
with its original part. New sheet drawings, pictures and notes get separate
part names where necessary.

Moving a reference in the model does not update a copied pivot definition,
pivot cache or thread. Their stored coordinates can still point at the old
cells. Worksheet charts have [separate edit rules](#charts).

What an edited save still loses:

- Anchors inside opaque XML stay put when cells move. This affects OLE
  objects, controls, header pictures and unmodeled shapes.
- Editing a table linked to a query turns it into an ordinary table.
  Even unchanged query tables lose differential and cell style references.
- Changing or removing a conditional rule drops its paired x14 extension.
  Rules present only in x14 survive.
- `smartTags` need a workbook-level list that is dropped. A differential
  style reference (`dxfId`) can cost the sheet its whole `customSheetViews`
  block or its sheet-level `sortState`. `phoneticPr` uses font 0 and
  scenario inputs lose custom `numFmtId` values.
- Only selected `workbookPr` and `sheetPr` flags survive. The workbook
  code name survives only with macros. Sheet code names survive independently.
  Unqualified `calcPr` attributes survive except for `calcId` and
  `fullCalcOnLoad`, which the writer sets on every save.

A save also keeps the default cell alignment and protection, custom table
styles with their differential formats, pictures used by the theme and
rich formatting on notes whose text is unchanged. The author list may
be reordered.

Named cell styles, each cell format's link to one and its `pivotButton` flag,
`<f ca="1">` and measured row heights (`ht` without `customHeight`) are kept
too, without appearing in the model. The named style and pivot button travel
with a cell's `style` object. `cloneCellStyle` and object spread keep them.
A replacement built from scratch or with `structuredClone` loses them. A
style copied into another workbook keeps its formatting and pivot button but
not the named style link. A measured height stays fixed even after a text
edit. Set `height` on the row definition to change it.

A no-edit comparison of 180 workbooks from the repository fixtures and the
Open XML SDK test corpus found the following losses. Counts refer to that
comparison.

| Lost                                                                                | Workbooks  |
| ----------------------------------------------------------------------------------- | ---------- |
| `calcChain.xml`, which Excel rebuilds                                               | 54         |
| Cell metadata of rich values and cube functions (`vm`, `metadata.xml`)              | 5          |
| `lastPrinted`, `template`, `totalTime` and content type document properties         | 3 or fewer |
| A dialog sheet, saved as an empty worksheet                                         | 1          |
| XML map cell bindings (`tableSingleCells`)                                          | 1          |
| The high-definition copy of a picture, and the cached drawing of a SmartArt graphic | 1          |

One further file, written by a pre-release of Excel 2007 with relationship
types of its own, opens with no sheets, and two are over the cell limit and
are refused.

`protectedRanges`, `scenarios`, `sortState`, `dataConsolidate`,
`phoneticPr`, `sheetCalcPr`, `cellWatches` and `ignoredErrors` are
otherwise kept as written; their cell references do not move with rows or
columns.

### Editing a workbook with multiple windows

`openXlsx` and `saveXlsx` retain the workbook window attributes and
worksheet view attributes, panes and selections for each window. The
editable fields describe window zero. Changing the split or freeze
coordinates discards the old pane selections in that window. Changing
the active tab updates its selection. A fresh export has no saved window
state. Extension attributes and pivot selections are outside this model.
Edits preserve `workbookPr.filterPrivacy` and `defaultThemeVersion`.
Keeping the flag does not scrub personal information. The public date
system still controls `date1904`. Producer version fields are omitted.

A cell format can carry `quotePrefix: true`. The string itself contains
no extra apostrophe. A plain cell and a quoted one may point to a single
shared string. The shared table reports both total uses and unique entries.

### Cached results and recalculation

`writeXlsx` stores `formulaResult` in `<v>`. Hücre reads that cache and
does no calculation of its own. Editing a precedent can leave a stale
result. The XLSX writers request recalculation on open with
`calcPr calcId="191029" fullCalcOnLoad="1"`. Whether a consumer honours
that request determines what a user sees. Supply current results for
consumers that rely on the cache.

### Numbers are written at full precision, not Excel's 15 digits

`1e21` is written `1e+21` and `0.1 + 0.2` is written
`0.30000000000000004` — seventeen significant digits, where Excel writes
`1E+21` and caps its _display_ at fifteen. Both spellings are conformant
`xsd:double`; the lexical space is `[Ee](\+|-)?[0-9]+`, so a lowercase
`e` is correct rather than merely tolerated.

The precision is the part that matters. `String(value)` is the only
spelling that round-trips a double exactly, and every extreme does:
`1e-7`, `1e300`, `Number.MIN_VALUE`, `Number.EPSILON`,
`Number.MAX_SAFE_INTEGER`. Rounding to fifteen digits to look more like a
file Excel wrote would turn `0.1 + 0.2` into `0.3` — a number the caller
did not write. A library for moving data faithfully should not make that
trade, and `test/number-serialisation.test.ts` pins it so the change
cannot land quietly.

The one loss is negative zero: `String(-0)` is `"0"`, and Excel has no
signed zero either, so the sign goes.

CSV has the same guarantee. It prefers the plain decimal form where Excel
would otherwise show `1E-07` — but only when that form is the same
number, which it was not for the smallest values (`Number.MIN_VALUE` used
to come out as `0.0`).

### The string ceiling, and where it still is

One JavaScript string cannot hold an arbitrarily large part. V8's limit
is 536,870,888 characters — about 512 MB — so a part above it cannot be
turned into a string at all, however much memory the machine has.
Instrument logs at Excel's row limit reach it: in a corpus of ~600, 14
workbooks had a worksheet part between 588 MB and 1.13 GB. See #503.

**`readXlsx` parses large worksheets incrementally.** The current
threshold is 8 MiB of declared uncompressed XML. Smaller parts use the
same SAX handlers with a single string. Missing or implausible sizes
also select incremental parsing, avoiding a speculative full allocation.

**Both XLSX readers also parse shared strings incrementally.** They keep
the indexed values for later cell references, so memory still grows with
the number and size of unique strings. They decode one chunk at a time
and check the table's CRC when reading from the central directory.
Sequential input can retain compressed bytes until the workbook
relationships are known. With no native raw DEFLATE support, the fallback
still inflates a complete entry before passing chunks to the XML parser.

**Both ODS readers parse `content.xml` incrementally.** They release
completed rows but keep the rest of the XML tree. `readOds` also keeps
the selected sheets. The string limit still applies to buffered XML such
as `styles.xml` and drawings. The dense cell bound still applies to a
workbook read.

**A complete stream can fail after yielding rows.** For nonempty entries,
both XLSX readers check nonzero worksheet and shared-string CRCs. The
ODS readers check `content.xml`. Sequential reads can use the local
header and finish before the central directory arrives. Early termination
can skip validation of the unread tail.

The workbook reader checks worksheet XML strictly. `streamXlsxRows`
uses a lenient worksheet parser and can drop an unfinished construct.
Shared-string XML and ODS content are checked strictly on complete reads.

### A sparse sheet has a way out

`Sheet.rows` being a dense rectangle means a read costs the bounding box
rather than the cell count. That is right for almost every sheet and
wrong for a sparse one: a real workbook with 82,000 values scattered over
a 305,612,208-slot box — 0.03% filled — could not be read at all, and
none of the three options the error named would have helped. Raising
`maxTotalCells` trades a clean error for a multi-gigabyte allocation,
`range` needs you to already know where the data is, and `maxRows` bounds
rows when the problem is columns. See #501.

Two answers, and the error now names both:

- **`streamXlsxRows`** already read that file, a row at a time, and the
  message never said so. It is the better answer when you only need to
  walk the rows once.
- **`readXlsx(input, { sparse: true })`** returns `cells` keyed
  `"row,col"` and leaves `rows` empty. Memory tracks the values rather
  than the box, the bounding-box limit does not apply because nothing
  dense is built, and you get a `Workbook` — which is what streaming
  cannot give you.

The error also reports how full the box actually is, which is what turns
"your sheet is too large" into "your sheet is mostly nothing" — a
different problem with a different answer.

`sparse` is XLSX-only and off by default. With it on, `Sheet.rows` is
empty. Helpers that use only those rows, such as `sheetToObjects`, see
no data. Use `Sheet.cells` to access the values. Both `copyRange` and
`saveXlsx` use the cell map directly on sheets opened in sparse mode.
Passing just the empty rows to a writer loses the values.

**`sparse` has a ceiling of its own: 16,777,216 filled cells.** `cells`
is a `Map`, and V8 caps a `Map` at 2^24 entries. That is not a bound
hucre chose and it cannot raise it without `Sheet.cells` ceasing to be a
`Map`, which would break every caller using it as one.

It matters because the two ways a sheet can be over the bounding-box
limit want different answers, and only one of them is `sparse`:

| the sheet is…             | example                    | use              |
| ------------------------- | -------------------------- | ---------------- |
| a large box, mostly empty | 82k values over 305M slots | `sparse: true`   |
| genuinely dense and large | 28.4M filled of 30.2M      | `streamXlsxRows` |

For the second, the cell count that blew the box limit is the same count
that blows the `Map`, so `sparse` cannot work by construction. The
oversize error now says which case it is looking at and stops offering
`sparse` when the filled count is already past what a `Map` holds; going
over anyway is a `ParseError` naming the sheet, not a raw
`RangeError: Map maximum size exceeded`. `streamXlsxRows` has no such
bound. See #527.

### A style-only cell does not widen the sheet

Excel writes a self-closing `<c r="WVF45" s="3"/>` for every position
formatting was ever applied to. A real packing-list workbook had 145,315
of them against 197 values, so `rows` came back 45 x 16,126 and
`writeCsv` of that was 727 KB — 99.75% bare commas — from 1.8 KB of data.

Under the default `readStyles: false` those cells contribute nothing:
their styles are not read, so their only effect was null padding a caller
cannot tell from never-written cells. They no longer extend the sheet, and
the row they sit in is not allocated either. Fixed in #492.

With `readStyles: true` nothing changes — there the styles _are_ the
information, and the full box is what the caller asked for. `openXlsx`
reads styles by default, so its sheets keep the full box too: `saveXlsx`
writes the formats back from those cells.

Only the **trailing** box shrinks. Interior positions are untouched: a
value at D1 still sits at index 3 behind three nulls, and an empty row
between two populated ones is still there.

### A row format and the cells already in it

A row's format (`<row s customFormat>`) is the format of the cells that
are not in the row (ECMA-376 Part 1 §18.3.1.73). A cell that is present
keeps its own `s`, and that includes `s="0"` or no `s` at all. With
`readStyles`, such a cell inside a formatted row reads back with
`style: {}`. That says the file chose the default format, and the writer
keeps it at `s="0"` instead of giving it the row's format, as it does
for a cell the caller left without a style. Without the `{}`, read →
write moved the row's format onto it. Found in review of #612.

A row formatted with the default format (`s="0" customFormat="1"`, or any
xf that sets nothing) reads back with `RowDef.style` of `{}`, so it is
told apart from a row with no format, whose `style` is absent. See #642.

### `Sheet.rows` is a dense rectangle

Every row is an array, every row is the same length, and no element is
`undefined`. That is what makes `rows[r][c]` safe without guarding either
index, and it is what the readers' limits are sized against — the cost of
a sheet is its bounding box rather than its cell count, which is why
`maxTotalCells` bounds the product.

The XLSX reader checks that growing product before allocating each cell's
row or column padding, in both buffered and streamed worksheet parsing.
An over-limit sheet is rejected as soon as its retained bounding box exceeds
the bound; the error's dimensions and fill count describe that parsed prefix.

The contract went unwritten and two readers did not hold it. `readXls`
and `readXlsb` padded a row only to its _own_ last cell and never
allocated a row the file left empty, so one authored sheet saved three
ways came back three shapes, and a gap row came back as `undefined` —
which `CellValue` cannot express. Fixed in #494; it is now stated on
`Sheet.rows` as well as here.

### Number-format rendering has explicit bounds

`formatValue` rejects applied formats over 255 characters, decimal or
scientific precision over 100 places, and fixed fraction denominators
outside JavaScript's safe-integer range with `InvalidArgumentError`.
Variable fraction denominators use a bounded continued-fraction
approximation, capped at `Number.MAX_SAFE_INTEGER`; placeholder width still
controls padding. Non-finite values under fraction formats return their
string representation. These bounds apply to rendering; number-format
strings are still preserved when reading and writing cell styles.

### Line endings are normalized on the way in

XML 1.0 §2.11 requires a processor to turn a literal CRLF, and a literal
lone CR, into a single LF before the application sees the content.
hucre's writer knew this — it escapes a deliberate CR as `&#13;` — and
the parser did not, so the two disagreed.

Excel writes a multi-line cell with a literal CRLF inside `<t>`, so the
same authored workbook read as `.xlsx` gave `"line one\r\nline two"` and
as `.xlsb` — which stores a bare LF — gave `"line one\nline two"`. Fixed
in #493.

A character reference is not a literal line ending: `&#13;` still comes
through as CR, which is what makes a deliberate one distinguishable from
a line break and what keeps hucre's own round trip exact.

### Cached formula results, whatever their type

`Cell.formulaResult` was assigned in one place — the numeric arm of the
cell-type switch — so a cached result survived only when it happened to
be a number. A formula whose result is a string, an error or a boolean
lost it.

That was a round-trip loss rather than a missing field: the _writer_ has
always been able to write those back, so `readXlsx` → `writeXlsx` emitted
`<f>` with no `<v>`, and anything opening the result without
recalculating saw an empty cell where Excel showed `#DIV/0!`. Fixed in
#497.

One behaviour changed with it. A formula cell now reports
`type: "formula"` whatever its cached result is; it used to report
`"error"` on the way in and `"formula"` on the way back out, and both
cannot be right. `value` still holds the error token, so spotting an
error by its value is unaffected, and a _hard-coded_ error cell — one
with no formula — still reports `"error"`.

An error result and a text result are told apart. Both hold a string in
`formulaResult`, and a formula can return the text `"#DIV/0!"` as well as
the error, so the token alone cannot say which it is. A cached `t="e"`
result now reads with `formulaResultType: "error"`, and the writer emits
`t="e"` for it rather than `t="str"`; before #599 every error result was
written back as text. Set `formulaResultType: "error"` on a streamed formula
cell to write a recognized error cache. Unmarked string results stay text.

The flag is honoured only when the cached string is a known error token
(the standard seven plus `#GETTING_DATA`, `#SPILL!`, `#CALC!`, `#FIELD!`,
`#BLOCKED!`, `#CONNECT!`, `#UNKNOWN!`, `#BUSY!`, `#PYTHON!`). A `t="e"` cell
whose token is outside both sets is therefore rewritten as `t="str"`: the
text survives, its error type does not.

A plain text cell is told apart from an error cell the same way. A string
equal to an error token written bare is still an error cell, but
`type: "string"` on the cell now writes it as text. The reader reports
text that reads like an error token (`#N/A` stored as a string) as a
`cells` entry with `type: "string"`, so `readXlsx` → `writeXlsx` keeps
it as text instead of turning it into an error. `writeXlsxStream` has no
per-cell type and still writes such a string as an error. See #640.

### ISO-8601 date cells

`ST_CellType` (§18.18.11) has seven members and the reader's switch had
six: `d`, "cell containing a date in the ISO 8601 format", fell through
to the numeric branch and came back as a **string**. openpyxl writes it
whenever `iso_dates=True`, so the same day under the same number format
read as a `Date` when stored as a serial and as text when stored as ISO.
Fixed in #496.

The parse is deliberately strict — `new Date(text)` accepts a great deal
that is not ISO 8601 — and two cases stay text on purpose: a bare time
(`13:45:30`, which openpyxl writes for a `datetime.time`) has no day to
anchor it, and anything that is not an ISO date is left as the file wrote
it. An unqualified time is read as UTC, and `date1904` is **not** applied:
the value is an instant, not an offset from an epoch.

### Not every tab is a worksheet

`xl/workbook.xml`'s `<sheets>` lists every tab whatever its kind — chart
sheets, dialog sheets and macro sheets included — and the _relationship
type_ is what tells them apart. A chart sheet used to make the whole
workbook unreadable: its rId was not in the worksheet map, so the lookup
missed and the reader threw, taking every ordinary worksheet beside it
down too. On one corpus of real instrument-exported files that was 52
failures out of 538. See #499.

A non-worksheet tab now reads as an empty `Sheet` carrying
`kind: "chartsheet"` (or `"dialogsheet"`). It is kept rather than skipped
so `sheets: [2]` still selects Excel's third tab — renumbering would be a
quieter kind of wrong. `kind` is **read-only**: hucre writes worksheets,
and `toWriteOptions` reports it as a drop. `saveXlsx` keeps chart sheets opened
from `xl/chartsheets/` with their charts. Their formulas do not follow
sheet edits.
Adding rows, cell entries, pictures, text boxes or charts to a chart sheet
turns it into a worksheet. Dialog sheets save as worksheets.

`streamXlsxRows` on a non-worksheet tab yields nothing rather than
throwing. A missing worksheet _part_ is still a `ParseError`, because
that is damage rather than a different kind of tab.

### Ranges: two spellings, one meaning

Ranges are A1 strings on `DataValidation.range`, `ConditionalRule.range`,
`AutoFilter.range`, `TableDefinition.range`, `NamedRange.range`,
`PageSetup.printArea` and `ReadOptions.range`, and coordinate objects on
`MergeRange`, `SheetImage.anchor` and the sparkline fields. There was no
rule to hold in your head about which a field wanted.

The authoring surfaces that take a rectangle now take either —
`WriteSheet.merges`, `XlsxStreamWriter`'s `merges`, and `copyRange` — and
`toRange` / `toRanges` are exported for anywhere else. `Sheet.merges`
stays coordinates, because that is what the reader produces and a read
model with two spellings would push the normalising onto every consumer.

`SheetImage.anchor` is a different shape — a corner plus an optional
second corner, not a rectangle — and is unchanged.

`test/xlsx-write-read-parity.test.ts` holds every field of `WriteSheet`
and `WriteOptions` in a register typed over `keyof Required<…>`. Adding a
field to either interface fails `tsc` until it is registered — as a probe
that round-trips, or as a one-way entry with its reason. That register,
not this list, is the thing that stays current.

### Drawing anchors carry a sub-cell offset, in pixels

The `from` / `to` corners of `SheetImage.anchor`, `SheetTextBox.anchor` and
`SheetChart.anchor` (and the read-side `ChartAnchor`) take an optional
`colOff` / `rowOff`: pixels at 96 DPI from the cell's top-left corner, the
same unit as `width` / `height`. They are written as `xdr:colOff` /
`xdr:rowOff` in EMU (pixels x 9525) and read back the same way, so two
images can share one cell (#567). Absent means 0 and the output is
byte-identical to what was written before the fields existed.

Two small losses, both deliberate: a zero offset reads back as absent, and
an offset that is not a whole number of pixels (EMU not divisible by 9525)
reads back fractional, not rounded, so writing it again restores the exact
EMU. A negative offset is carried through in both directions (the schema
allows it), so a round trip does not change bytes; a non-finite one is
written as 0.

`readOds` and `writeOds` also carry [picture offsets](#pictures). The
streaming writers and the XLS and XLSB readers carry no drawing anchors.

### Newer functions read back with their `_xlfn.` prefix

Functions added after Excel 2007 are stored under a prefixed name —
`_xlfn.XLOOKUP`, `_xlfn.IFS`, `_xlfn._xlws.FILTER` — that Excel hides in
the formula bar. The writer adds the prefix to cell, conditional
formatting, data validation, table total and defined name formulas, and
the reader keeps formula text as the file has it. So a formula written as
`XLOOKUP(…)` reads back as `_xlfn.XLOOKUP(…)`: the same formula, but a
strict equality check on a round trip sees the difference. Writing the
prefixed form again does not prefix it twice (#597).

The names LET and LAMBDA bind get theirs too: `LET(x,2,x*3)` is written
`_xlfn.LET(_xlpm.x,2,_xlpm.x*3)`, and an optional `[b]` is bound as
`_xlop.b`. A use of a bound name is written in the spelling of its
binding, as Excel writes it, so `LET(Ab,2,aB)` reads back as
`_xlfn.LET(_xlpm.Ab,2,_xlpm.Ab)`.

A built-in function passed as an argument rather than called, as in
`GROUPBY(A2:A3,B2:B3,SUM)`, is written `_xleta.SUM` (#617). That is done
only for the argument of GROUPBY, PIVOTBY, BYROW, BYCOL, MAP, REDUCE, SCAN
and MAKEARRAY that takes a function, and only when it is a lone name from
hucre's list of Excel's function names that no LET or LAMBDA binds. A
future function gets only `_xleta.` (`_xleta.PERCENTOF`). The limits: a
function missing from the list, or a defined name that spells a listed
function and sits in such a slot, is not what Excel would store. A named
LAMBDA (`MAP(B2:B3,MyLambda)`) is left bare, unless its name is in the
function list: a defined name `Rate` passed in a function slot is
wrongly written `_xleta.Rate`. `LOG10` and `ATAN2` read as cell
references, so they are left out of the list and stay bare in a function
slot: `BYROW(A1:B2,LOG10)` still computes `#NAME?`. A function passed
through a LET (`LET(f,SUM,BYROW(A1:B2,f))`) or to anything other than
the eight helpers is also left bare. This was written from
Excel 16.114 for Mac's output for the nine forms in the issue, not
checked against other helpers or versions.

### Styles read out of a file are shared, not copied

`readXlsx(…, { readStyles: true })` gives every cell its own `CellStyle`
wrapper, but the `font`, `fill`, `border`, `alignment` and `protection`
objects inside it are **the parsed records themselves** — one per distinct
format in `xl/styles.xml`, referenced by every cell that uses it. So

```ts
cells.get("0,0").style.font === cells.get("5,3").style.font // true, same format
```

and writing through one changes every cell that shares it. Copying per
cell nearly doubles peak memory on a styled read — 407 MB against 787 MB
over 720,000 styled cells — for a guarantee most callers never need,
since a resolved style is normally read and not written through.

Use `cloneCellStyle` before editing one cell's format:

```ts
import { cloneCellStyle } from "hucre"

const mine = cloneCellStyle(cell.style!)
mine.font!.bold = true
cell.style = mine
```

The same holds for a conditional rule's `style`, which is the workbook's
`<dxf>` record shared by every rule pointing at it.

### A cell font comes back whole

A cell's `<font>` is complete in itself and does not layer on the
workbook's default. So a cell font that names no face or size, such as
`{ bold: true }`, is written with the `name` and `size` of `defaultFont`
(Calibri 11 when there is none) and reads back with them:
`{ bold: true, size: 10, name: "Arial" }`. When the face is inherited,
the default's `family`, `charset` and `scheme` come with it. Colour and
the other parts do not. See #594.

A conditional rule's `style` is a differential format, where a part left
out means "keep the cell's own", so it is written and read back exactly
as given.

### Read and round-trip only — no authoring API

These are parsed into the model and preserved through `openXlsx` →
`saveXlsx`, but there is no way to create one from scratch:

|                                         | model field                                                                 |
| --------------------------------------- | --------------------------------------------------------------------------- |
| Slicers and their caches                | `Sheet.slicers`, `Workbook.slicerCaches`                                    |
| Timeline filters and their caches       | `Sheet.timelines`, `Workbook.timelineCaches`                                |
| Threaded comments and their person list | `Sheet.threadedComments`, `Workbook.persons`                                |
| External workbook links                 | `Workbook.externalLinks`                                                    |
| WPS DISPIMG cell images                 | `Workbook.cellImages`                                                       |
| Theme colours from the file             | `Workbook.themeColors` — `writeXlsx` always emits the standard Office theme |

`WriteSheet` has no fields for these, deliberately: a typed field that is
silently discarded is worse than no field at all, which is why
`WriteSheet.threadedComments` was removed rather than left in place.

### Charts

16 chart kinds are read and round-tripped; **7 can be authored** (bar,
column, line, pie, scatter, area, doughnut). `bar3D`, `line3D`, `pie3D`,
`area3D`, `bubble`, `radar`, `surface`, `surface3D`, `stock` and `ofPie`
read and survive `saveXlsx`, but `SheetChart` cannot express them.

On an opened worksheet `sheet.charts` controls which charts survive.
Untouched charts keep their original bytes even beside edited pictures.
Keep each chart object and edit it in place. Moving existing corners or
changing alt text or the frame title patches the drawing. Repointing
existing series references or the additional entries in `Chart.formulas`
patches the chart XML, including on read-only kinds. `openXlsx` records
those extra formulas in document order, including linked titles and
series names. When only the values move to another sheet, a series name
on the old sheet follows them.

For a changed formula, `saveXlsx` keeps a numeric, text or multilevel
category cache only if its points match the new sheet-qualified A1 range.
Unchanged formulas retain their caches even after a cell edit. Other
edits can trigger `cloneChart` and a rewrite, losing unsupported formatting,
flattening a 3D kind or choosing one family from a combination. When
conversion fails, a matched original can survive with the unsupported
edit ignored. A new chart that cannot be converted is dropped. See #465.

`cloneChart` carries the cap and compound style of an axis title border.
As with other title formatting, omit the override to inherit it or pass
`null` to clear it.

### Pivot tables

Read and written, but **the two types are disjoint**. `PivotTable` (what
the reader produces: layout, fields, cache id) is not accepted by the
writer, and `WritePivotTable` (source range plus rows/columns/pages/values)
is not what the reader returns. A pivot table therefore cannot be
round-tripped _through the model_ — `openXlsx`/`saveXlsx` preserves it as
a raw part instead. The writer also emits the pivot structure without
pre-computed value cells; Excel computes them on open.

`Workbook.pivotCaches` follows from that: it is the read model's view of
the workbook-level caches, and has no write counterpart because
`WritePivotTable` builds its own cache from the source range.

### A table's total row comes back as cells

A table with `showTotalRow: true` is written with its total row filled
in: the `totalLabel` as a string, a built-in `totalFunction` as
`SUBTOTAL(109,Table1[Qty])` and the like, a custom one as its
`totalFormula`. Read back, those are ordinary cells in `rows` and
`cells`, on a row the caller may not have written. A total-row cell the
caller did fill is kept as it is.

The table part describes the total row, but Excel reads it from the
cells. Without them a built-in total showed an empty row, and a custom
total made Excel repair the file and drop the row. Fixed in #604.

### Write-only, by design

| field                                                     | why                                                                                                                                                                                                                                                                                                                                                                      |
| --------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `WriteOptions.vbaProject`                                 | attaches a macro project; `Workbook` has no counterpart, so `readXlsx` → `writeXlsx` **drops macros silently**. Use `openXlsx`/`saveXlsx` to edit a macro-enabled workbook                                                                                                                                                                                               |
| `WriteOptions.encryption`                                 | a property of the container, not of the workbook. Read back with `ReadOptions.password`                                                                                                                                                                                                                                                                                  |
| `WriteOptions.stringMode`                                 | an encoding choice with nothing to surface on read                                                                                                                                                                                                                                                                                                                       |
| `WriteSheet.data`                                         | the object form of `rows`; comes back as `rows`                                                                                                                                                                                                                                                                                                                          |
| `WriteSheet.a11y`                                         | authoring metadata. `a11y.summary` is promoted to `properties.description` and does survive; `a11y.headerRow` has no cell to live in                                                                                                                                                                                                                                     |
| `SheetProtection.password`, `workbookProtection.password` | the file holds a one-way digest, never the password. The digest is read into `protection.digest` / `workbookProtection.digest` (and `revisionsDigest`, with `lockRevision` and the password character sets) and written back unchanged on `openXlsx` → `saveXlsx`; the password cannot be recovered. A plaintext `password` set before saving wins over a carried digest |

### A column with no width comes back with one

A `ColumnDef` that sets a `style`, an outline level or `hidden` but no
`width` is written with the sheet's `defaultColWidth`, or 9.140625 —
Excel's default, 8.43 characters shown — when the sheet has none, and
reads back with that `width`. `customWidth` is not set, so the file still
says it is the default.

The schema lets `width` be left out, but Excel reads a `<col>` without
one as zero wide, which hid the column: `columns: [{ style }]` produced a
column the user could not see. Excel itself always writes a width, even
for a column that only has a format. Fixed in #603.

**`customWidth` is not read, so a round trip sets it.** `ColumnDef` has a
`width` and no flag for whether that width was chosen, so the reader keeps
the width and drops `customWidth`. Every `<col>` with a width is written
back with `customWidth="1"` — including the defaulted one above and any
column Excel wrote with a width but without the flag. Reading the file
`readXlsx` → `writeXlsx` or `openXlsx` → `saveXlsx` therefore turns "this
is the default width" into "the user set this width". The width itself is
exact; what is lost is only which of the two it was, and Excel shows the
column the same either way. Dropping `customWidth` when the width equals
the default would fix only the columns hucre defaulted, not the ones Excel
did, so it is not done; the real fix is a field on `ColumnDef`.

### A `<col min max>` range is read per column and written as a range

The reader expands `<col min="2" max="16384">` into one `ColumnDef` per
column (the `ColumnDef` API has no range), and the writers — `writeXlsx`,
`saveXlsx` and the stream writer — merge adjacent columns whose attributes
are all identical back into one `<col min max>`. A B:XFD template therefore
round-trips as one element, not 16,383. Columns that differ are not merged,
so the merge changes the XML, never what Excel shows. Fixed in #622.

**`readXlsx(input, { columnRanges: true })` returns the ranges as stored.**
Expanding costs one `ColumnDef` and one style clone per column, so a
whole-column format (`B:XFD`, a single `<col min="2" max="16384">`) came back
as 16,383 of each (#651). With `columnRanges` on, `Sheet.columnRanges` holds
one `{ start, end, width?, hidden?, outlineLevel?, collapsed?, autoWidth?, style? }`
per `<col>` element (`start` and `end` are 0-based and inclusive), `style` is one
record shared by the whole range, and `Sheet.columns` carries no `<col>`-derived
entries. The default is off and the default read is unchanged.

`WriteSheet.columnRanges` writes each range as one `<col min max>` with its style
registered once, in `writeXlsx`, `saveXlsx` and the stream writers. Where it
overlaps an entry of `columns`, the `columns` entry wins and the range is split
around it, so no two `<col>` elements overlap; of two overlapping ranges the
earlier wins. An entry of `columns` or an earlier range claims its columns even
when it sets nothing that reaches the file. A range's `style` also reaches the
cells that carry no style of their own and no row format, as `columns[c].style`
does. `autoWidth` on a range is written as `bestFit="1"` and is not
measured. Column insertion and deletion shift and clip compact ranges.
`hideColumns` inherits the range properties when creating explicit entries.
`cloneSheet` copies both representations. This option applies only to XLSX.
`readOds`, `readXls` and `readXlsb` ignore the option.

### A list validation value cannot hold a comma in XLSX

XLSX stores `values` as one quoted literal with "," between the entries and
has no escape for a comma inside one, so such a value is written as two. ODS
keeps it. Supply quotes literally in `values`. Both writers double embedded
quotes and both readers undo the doubling.

### A `<dataValidation>` with no `type` reads as `type: "none"`

`type` is optional in the schema and defaults to `none` (§18.3.1.32), which
is how Excel stores a validation that only shows an input message.
`ValidationType` includes `"none"`, and the writer leaves the attribute off
for it. Fixed in #622.

### Auto-filter criteria, and the two kinds that are not carried

Every `<filterColumn>` of an `<autoFilter>` is read and written: value
lists (with `blank` and date-group items), custom filters (one or two
comparisons, and/or), top/bottom-N (items or percent), and dynamic filters
such as `aboveAverage` or `thisMonth`, plus `hiddenButton`, `showButton`,
`calendarType`, `top10` `filterVal` and `valIso` / `maxValIso`. A column takes
one criterion kind and at most two custom conditions; `writeXlsx` throws an
`InvalidArgumentError` for more rather than dropping the excess. Until #565 only
the value-list columns survived, so a sheet filtered on a number or text
condition in one column and a value in another came back with a single
column.

**Colour and icon filters are not carried.** Their criterion is a `dxfId`
into the workbook's differential styles, and the writer renumbers those. A
column whose only criterion is a colour or icon filter is left out of
`AutoFilter.columns`; the `ref` range stays. Reading a file with
`readXlsx` and writing it with `writeXlsx` therefore removes those
columns' filter criteria. `sortState` inside an `<autoFilter>` is also
not read or written, so a sort stored with the filter is lost.

### In-cell pictures ("Place in Cell") are read, not written

A picture placed in a cell through Excel's Insert > Picture > Place in Cell
is stored as a rich value, not as a drawing anchor: the cell carries
`<c vm="N">`, and the image sits behind `xl/metadata.xml`,
`xl/richData/rdrichvalue.xml` and `xl/richData/richValueRel.xml` (with its
`.rels` pointing at `xl/media/`). hucre follows that chain. The picture is
listed in `Workbook.cellImages` with the path of its media part as `id`
(two cells showing the same picture share one entry), and the cell's
`Cell.cellImage` holds that `id`. The cell itself reads as empty (`null`, type
`"empty"`) instead of the `#VALUE!` error Excel caches in it.

Only PNG, JPEG, GIF, SVG and WebP pictures are read, because those are the
formats `CellImage.type` can name. A BMP, ICO or TIFF picture keeps the cached
`#VALUE!` and is not listed in `Workbook.cellImages`.

What is still lost:

- `writeXlsx` has no way to author one, and `Cell.cellImage` is ignored there.
- `openXlsx` → `saveXlsx` does not keep them: the `vm` attribute is not
  written back, so the cell is left empty and the picture is gone even though
  its media part may remain in the package.
- Only `_localImage` rich values are read. Other rich values (linked data
  types, stocks, geography) still read as the cached value the file holds, and
  a picture's alt text is not read.
- `streamXlsxRows` does not resolve `vm`, so a streamed picture cell is still
  the cached `#VALUE!`.

WPS `DISPIMG` pictures are a different mechanism and are supported (see
above). See #565.

### A cell's own style replaces its row's and its column's

A cell resolves to the first style present of its own, its row's, then its
column's, and that style is used whole. It is never layered over the next:
a cell given `{ font: { bold: true } }` in a column with `numFmt: "0.00"`
is bold with the General format, not bold and `0.00`. This is how Excel
stores it, since a cell's `xf` is complete and self-contained; to get both,
give the cell both. `writeXlsx` has always behaved this way.
`writeXlsxStream` and `XlsxStreamWriter` used to add the column's `numFmt`
to a cell style that had none, so the same input produced a different
workbook; they no longer do, which changes the number format of any
streamed styled cell that relied on it. They also now write the column's
format on `<col style>`, as `writeXlsx` does, so it reads back on the
column and applies to cells typed there later. Fixed in #616.

### Losses inside fields that otherwise round-trip

Three cases where a field is carried but a particular _value_ is not.

**An indexed colour outside the palette keeps its index and no RGB.**
A colour may name a palette index rather than an RGB. hucre resolves those
against the file's `<indexedColors>` when it overrides the palette and
against the ECMA-376 §18.8.27 defaults otherwise, so `ColorSpec` carries
both the `indexed` it was given and the `rgb` it stands for.

Two indices are not colours: 64 is the system foreground and 65 the system
background, and the specification gives neither an ARGB. Those keep the
index and get no `rgb`, because the colour depends on the reader's own
theme and inventing one would be answering a question the file did not
ask. The same is true of any index past the end of the palette — Excel
writes 81 for tooltip text.

**A cell whose text is literally `_x0041_` is written as `_x005F_x0041_`
— in XLSX.** OOXML uses `_xHHHH_` to encode characters XML cannot hold,
and hucre decodes it on read. Excel disambiguates by escaping the
underscore that opens a literal one as `_x005F_`, and so does hucre, for
shared strings, inline strings and rich-text runs. Only an underscore
that starts a `_xHHHH_` sequence is touched, so `snake_case_name`, `_x`
and `x_0041_` are written exactly as given, and the text reads back
unchanged (#666). It was once left unescaped for fear of mangling
ordinary underscored text; escaping just that underscore does not.

The convention is OOXML's alone. ODF has no
`_xHHHH_`, so the same string round-trips through ODS unchanged. The ODS
writer used to borrow the spelling for carriage returns, which meant
`"a\r\nb"` came back as `"a_x000D_\nb"` — and LibreOffice showed those
seven characters too, since to anything but Excel that is all they are.
ODS now writes `&#13;`, which is what XML gives you for this: a character
reference is not subject to the end-of-line normalisation of §2.11, so it
survives any conforming parse.

The characters XML 1.0 cannot hold at all — the C0 controls other than
tab, LF and CR, and U+FFFE and U+FFFF — have no ODS spelling. A character
reference cannot carry them either, so the ODS writers drop them: a string
with a `\u0001` in it comes back from ODS without it. XLSX keeps them as
`_xHHHH_`.

**Serial 60 collapses onto 59.** Serial 60 in the 1900 system is the
Lotus 1-2-3 phantom 29 February 1900, a date that does not exist. It has
no instant to map to, so `serialToDate(60)` gives 28 February 1900 —
the same as serial 59 — and writing that back produces 59. A workbook
containing serial 60 shifts by one day on rewrite. Excel produces it only
for files inherited from Lotus.

Reading with `dates: "serial"` avoids it, along with the millisecond
rounding of every conversion: a date-formatted cell then comes back as the
number the file holds, typed `"number"`, and the format stays on its
style. A `t="d"` ISO cell is converted to a serial too, so the whole
workbook reads one way. Through `openXlsx` → `saveXlsx` the date format
comes back because `openXlsx` reads styles by default; with
`readStyles: false` the serial is written as a plain number, and without
the read style it has no format to carry. See #600.

**A `Date` you build with local components is converted as an instant.**
`dateToSerial(new Date(2024, 0, 15))` in UTC+3 is 45305.875, not 45306,
because local midnight is 21:00 the previous day in UTC. hucre reads UTC
components everywhere, which is what keeps the readers, the writers and
`formatValue` consistent; it does not infer a calendar day from a
timezone. Use `Date.UTC(...)` when you mean a day.

**Built-in number formats come back under their id only through
`saveXlsx`.** A cell styled with a built-in id reads back with the id's
format code, and `saveXlsx` writes that code under the id the opened file
used, so a locale-dependent format such as 14 (short date) keeps following
the reader's locale instead of turning into a literal `m/d/yyyy`.
`writeXlsx` never does this: a caller writing `numFmt: "m/d/yyyy"` gets a
custom `<numFmt>` with that literal code, not the locale's id 14.

Ids 5-8 are the exception even in `saveXlsx`: their codes spell a literal
`$` while the ids mean the locale's currency, so they are written as custom
formats, and a workbook that showed złoty or euro through id 5 shows dollars
after a round trip. Ids 37-40 and 47 are custom too: this table follows
ECMA-376 while Excel defines these ids differently (MS-OI29500 §18.8.30:
ECMA `#,##0 ;(#,##0)` vs Excel `#,##0_);(#,##0)`, ECMA `mmss.0` vs Excel
`mm:ss.0`), so mapping the code back to the id would change the rendering.

A code the opened file also declares as a custom `<numFmt>` is written
custom everywhere, even for the cells that used the built-in id: the
save cannot tell which of the two each cell meant, so a file holding id 14
and a custom `m/d/yyyy` loses the locale behaviour on those id-14 cells.

## ODS

An ODS round trip preserves only the modeled fields. Saving a workbook
can discard content even if the input and output are both ODS.

`readOds` and `writeOds` carry values, translatable formulas, merges,
links, workbook and sheet-local ranges and the features below. They carry
seven document properties — `title`, `subject`, `creator`, `description`,
`keywords`, `created` and `modified`. Missing or invalid timestamps are
omitted on read. The writer defaults `modified` to the current time.

A cell can have a link on any value type. Only the first link is read.
A string with a separate link display reads back as the displayed text.
Numeric, boolean and date cells can keep their typed value beside it.
Tooltips, notes, charts, text boxes, background and in-cell pictures,
auto width and workbook protection are outside this model.

`writeOdsStream` and `OdsStreamWriter` carry one sheet of values and
translatable formulas, headers, column widths and document properties.
Use `value` for a formula's cache. `OdsStreamWriter` also takes cell styles
and applies column styles to cells without their own. Use `writeOds` for
sheet features such as panes, tables, row formats, pictures and printing.

### Tables

A table is a Calc database range, which LibreOffice exports to XLSX as a table.
Carried: name, range, the header row and filter buttons; column names are read
from the header cells. **Lost on write**: `displayName`, the table style and
stripes, and the total row with its functions and labels: its cells stay, outside
the range. A range without a header row or oriented by column has no table form
and is not read. A named range that carries filter criteria is read as the
sheet's `autoFilter`, as a table holds none.

Only a range XLSX allows as a table is read as one. These are not, and become the
sheet's `autoFilter` if they show filter buttons, the sheet has none and they
overlap no table; otherwise they are not read: a header row with no data row, a
range over merged cells, over an earlier table or over a filter with criteria, a
header cell that is empty, a number, a date, a formula or the same text as another
(ignoring case), and a name that Excel rejects or that an earlier table
or a defined name has, ignoring case. A sheet filter without criteria that
overlaps a table is dropped; on the same cells, the table gets its buttons.

The column names are the header cells, which the reader never changes. At most
4,096 named ranges are considered as tables and 65,536 table columns read per workbook.

### Row and column formats, default sizes and view settings

Row and column styles are carried with `readStyles`. LibreOffice 25.8 applies a
row's `table:default-cell-style-name` to other rows, so a row style is written
the way Calc writes it, on every cell of the row up to the last column, and read
back from such a run. ODF has no sheet default for heights and widths:
`defaultRowHeight` and `defaultColWidth` are written on every row and column
without one, to the edge of the grid. A row at the default height reads back
without `height`; a column states its width even at the default.

The first view in `settings.xml` supplies panes, zoom, gridlines and
headings. Zoom is written in whole steps from 10 to 400 and 100 reads
back as unset. A table style carries right-to-left and tab colour.
Calc shows headings per document, so they are hidden only when every
sheet hides them. LibreOffice
saves zoom, gridlines and panes only from a window it opened: a headless resave
drops them, while its XLSX export keeps them.

Split positions are stored in whole pixels, so twips come back as a
multiple of 15. A freeze takes precedence over a split.

### Outline groups and page breaks

Row and column levels up to 7 (deeper groups read as 7), collapsed groups and
manual page breaks are carried. ODF puts "collapsed" on the group: it reads back
on the row or column after the group, where Excel marks it with summaries below
or right. `outlineProperties` is not stored, so a workbook with summaries above
or left is written correctly but reads back marked after the group. A
`collapsed` flag beside no group is dropped. Repeated print rows or columns take
the level of the first of them, as no group can start among them. Each row or
column repeated under a break style starts a page. The reader takes up to
1,026 manual breaks in each direction.

### Validation

The reader collects the cells that name each validation and returns rules
in declaration order. It translates relative references to the first
cell of the area. An omitted `allowBlank` writes as false. On input,
an absent `table:allow-empty-cell` means true. Conditions outside the
modeled types and validations with untranslatable formulas are dropped.

### Auto filter

Carried: the range and, per column, a value list with or without blanks, one or
two comparisons, and top/bottom N by count or percent. Without an ODF form, and so left off the
column: date groups, dynamic filters, and comparisons for (un)equality that
hold the wildcards `*`, `?` or `~`. `calendarType` is dropped. A filter read
from a file that joins different columns with "or", uses regular expressions or
text operators loses those criteria. LibreOffice 25.8 itself drops a column of
values **and** blanks when a second column filters too. A comparison for
equality alone reads back as a value list.

### Page setup, headers and footers

Carried: paper size (letter, tabloid, legal, statement, executive, A3–A6, B4,
B5, folio, quarto, DL and C5 envelopes, or `paperWidth`/`paperHeight`),
orientation, margins, scale, fit to pages, page order, first page number,
centering, gridlines, row and column headings, print areas, repeated rows and
columns, and the six header and footer texts with `&L &C &R` and the fields
`&P &N &D &T &F &A &Z`. Every font, size, colour and style code is dropped, as
are `&G`, `blackAndWhite`, `draft`, `cellComments`, `errors`, `copies`, the
print resolution, `usePrinterDefaults` and the other paper sizes.

When fitting to pages, an unspecified width or height writes as one page.
Whole rows and columns in print areas expand to the cells they cover.
A written master page states Excel's default margins
where the sheet gives none, and letter paper for a landscape sheet of no size,
so these read back. Header and footer margins survive only beside a header or
footer. A file LibreOffice saved gives every sheet the setup it would print,
its default "sheet name" header and "page" footer included.

### Pictures

PNG, JPEG, GIF, SVG and WebP frames anchored in cells, with offsets, size, alt
text and title. The writer supplies `width`/`height` even for a two-cell
anchor, defaulting to 640×480. Sizes read back in whole pixels. Positive
offsets are rounded to hundredths of a pixel, others omitted. Frames anchored
to the page, grouped, linked to a file outside the package or holding inline
data are dropped, as are rotation, cropping and every other drawing style.
LibreOffice writes a zero end offset as
the far edge of the previous cell, and its XLSX export anchors every picture to
two cells and drops the title.

### Conditional formatting

Carried: cell comparisons, formulas, the four text rules, blanks and non-blanks,
duplicate and unique values, above average, colour scales, data bars and icon
sets. Use `readStyles` to recover the applied cell style. Text and blank
rules read back with an accompanying formula. Dropped: `top10` (the model holds no rank),
time periods, below average, reversed icon sets, error rules, and a rule whose
formula has no translation. `stopIfTrue` is not kept: Calc stops at the first
true condition of one range anyway. Priorities are renumbered in the order read.
Formats are written in priority order, a range again where another ranks between
its rules, and whole columns and rows as the cells they cover (also for filters,
print areas and validations). A formula threshold reads back as `num` with the formula in `value`.
A data bar carries its positive colour and thresholds.
Colours lose their alpha. These are Calc's `calcext` elements, which make the
document an extended rather than a strict ODF one.

### Sheet protection

A password, or the legacy 16-bit digest of an XLSX file, is written as ODF's
legacy Excel hash. **A salted digest (`algorithmName`, `hashValue`,
`saltValue`) cannot be converted**: the sheet stays protected under a key that no
password satisfies, rather than opening without one. The salt and spin count are
lost, and LibreOffice 25.8 discards every salted key except SHA-1 when it saves.
A password with characters outside ASCII does not open through the legacy hash.
LibreOffice saves a legacy hash as its SHA-1, which reads as `algorithmName:
"SHA-1(legacy-hash-excel)"`; hucre writes it back to ODS unchanged, but no XLSX
reader can verify it. Of the allowed actions only selecting locked and unlocked
cells and inserting and deleting rows and columns are carried, in Calc's
`loext:table-protection`. Cells are locked unless their style's
`protection` says otherwise.

### Cell style facets

Use `readStyles: true` to recover rich text on non-formula strings and
cell formats. The reader carries font name, size, colour, bold, italic,
underline, strikethrough, background colour, borders including diagonals,
horizontal and vertical alignment, wrapping and multi-section number formats.
Expanding more than 1,000,000 additional runs from repeated rich text
cells raises `ParseError`.

Indent (in steps of 10px, Calc's), text rotation, shrink to fit, reading
direction, superscript and subscript, and locked and hidden cells are carried,
with `readStyles`. ODF's default states are read as absent: `locked: true`,
`hidden: false`, `readingOrder: "context"` and rotation 0. ODF text turned past
the vertical (91° to 269°) has no Excel form and is dropped, and
`hidden-and-protected`, which hides a cell's content as well as its formula,
reads as `hidden`. Calc has no cell-wide superscript or subscript: LibreOffice
drops it from a cell style and keeps it on a rich text run.

### Formulas

`Cell.formula` is Excel syntax and `table:formula` is OpenFormula; hucre
translates between them in both directions: argument and array separators,
references (sheets, whole rows and columns, 3-D ranges), union, intersection,
and the function names LibreOffice 25.8 uses. What it cannot translate is not
guessed. The cell keeps its cached value and loses the formula.
`readOds` puts the cache in `value`. Supply it there when writing too.
For an untranslatable formula `writeOds` falls back to `formulaResult`
if the value is null or absent.

Without a translation when writing: structured references, external workbook
references, sheet-scoped names (`Sheet1!name`), spill and implicit
intersection operators, and functions LibreOffice does not have (`LAMBDA` and
its helpers, `GROUPBY`, `PIVOTBY`, `REGEX*`, `CUBE*`, `RTD`, among
others). When reading: external references, `ORG.OPENOFFICE.*` and
`ORG.LIBREOFFICE.*` functions, and OpenFormula's own `CEILING` and `FLOOR`,
which round negative numbers differently from Excel's. A function hucre does
not know passes through by name. The streaming reader yields values only.

### Dates and times

A `time` cell reads as XLSX holds the same value: the `Date` of that serial in
the 1900 system (`PT12H` is 1899-12-31T12:00Z, `PT36H` 1900-01-01T12:00Z).
This applies to both readers. `readOds` ignores `dates: "serial"`. A duration in years or
months stays a string. A `Date` is written back as a time cell when its format
is an elapsed one (`[hh]:mm`), or a clock one and the serial is below 60, or
when it has no format and is a time of day (serial 0 up to 1). Without
`readStyles` no format is read, so a duration of a day or more, or a negative
one, is then written as a date cell.

`streamOdsRows` skips rows with no values and trims trailing nulls.
It includes hidden rows and sheets. `readOds` counts repeated rows
toward `maxRows` per sheet. A `range` masks values and detailed cells
outside the selection while retaining row positions, widths and merges.
It does not reduce the rectangle checked against `maxTotalCells`.

### Layout and format losses

Sizes and styles that come back changed:

| what                                                    | comes back as                                       |
| ------------------------------------------------------- | --------------------------------------------------- |
| `veryHidden` sheet                                      | `hidden`; ODF has one kind of hidden sheet          |
| underline `singleAccounting` / `doubleAccounting`       | `true` / `"double"`                                 |
| alignment `centerContinuous` / `distributed`            | `center` / `justify`                                |
| alignment `general`, vertical `justify` / `distributed` | unset                                               |
| border `slantDashDot`                                   | `mediumDashDot`                                     |
| a border or theme colour with no RGB                    | black border; theme and indexed colours are dropped |
| pattern and gradient fills                              | a solid fill of the foreground colour, or none      |

Column widths are converted at 7px per character plus 5px, at 96 DPI, and
rounded to 0.01 characters. Row heights are points. The reader reports a row
height only when the file does not mark it optimal. A visible, ungrouped
column run reaching column 1,024 is treated as padding beyond the data.
A final visible run can supply `defaultColWidth`. Beyond the data, the
reader budgets 65,536 extra column entries and 65,536 extra row definitions
per workbook for layout runs. Collapsed row markers are added separately.

A row hidden by a filter is read as `hidden` and saved as collapsed. Editing
the structure of `sheet.rows` directly (`shift`, `pop`, `splice`, `sort`) does
not move or remove `cells` entries; use the sheet-operation helpers.

Borders are written as `solid`, `dotted` and `dashed`, and as LibreOffice's
`double-thin`, `dash-dot` and `dash-dot-dot`, which XSL does not define.
LibreOffice 25.8 exports an XSL `double` border to XLSX as a single line.

### Named ranges

Workbook and sheet-local ranges use `<table:named-expressions>`.
A local block belongs to the table identified by `NamedRange.scope`.
Names on different sheets may share a spelling. A sheet filter leaves
the name inventory intact. The writer omits a local name if its owner
is absent. `NamedRange.baseCell` preserves non-default relative bases,
for example `Data!$B$2`. When omitted, local relative references use
the owning sheet's A1 and workbook references use the target sheet's
A1. Use uppercase A1 coordinates and qualify workbook ranges with
the sheet name. Unparseable names are omitted. Formula names (`<table:named-expression>`) are outside the model.

### Number formats

Number format is carried, but not every Excel code has an ODF spelling.
These do not survive intact. Every row was measured through the round
trip rather than reasoned about:

| code              | comes back as | why                                                                                             |
| ----------------- | ------------- | ----------------------------------------------------------------------------------------------- |
| `0.00_);(0.00)`   | `0.00;(0.00)` | `_)` reserves the width of a character. ODF has no equivalent, so the padding is dropped        |
| `[mm]:ss`, `[ss]` | `mm:ss`, `ss` | the elapsed marker survives on hours (`[hh]:mm`) but not on minutes or seconds alone            |
| `0.00;[Red]-0.00` | `0.00;-0.00`  | colour tags are dropped on purpose — it is what stops `[White]0.00` being read as a time format |
| `0.00;;`          | `0.00`        | empty trailing sections have nothing to write                                                   |

`General` returning no `numFmt` is not in that list: General _is_ the
absence of a data style, so there is nothing lost.

Three rows have left that list since it was written, all for the same
reason and all found the same way. Engineering notation — `##0.0E+0`,
where the exponent steps in threes — was listed here as lost, with
`number:exponent-interval` named as its ODF spelling _in the same
sentence_: the attribute existed all along and the writer simply did not
emit it. It does now, along with `number:forced-exponent-sign`, which is
what keeps `0.00E-00` from becoming `0.00E+00`. `#` versus `0` — an optional digit
against a mandatory one — was described here as a distinction ODF could
not express; it expresses it with `number:min-decimal-places` and
`number:min-integer-digits`, which LibreOffice writes on every number
style. `#,###` was worse than documented: it lost its thousands separator
as well, because the writer's grouping test only recognised `#,##0` and
`0,000` literally.

`@` — the text format — used to be on that list, described here as having
"no data style to write". That was wrong. ODF spells it
`<number:text-style>` and LibreOffice writes one into every document it
saves; hucre carries it now. The error survived because it was written
down: a documented loss is one nobody looks at again. It was found by
crossing the ODF grammar with a LibreOffice file
([`SPEC-COVERAGE.md`](SPEC-COVERAGE.md)), not by anyone re-reading this
page.

Ordinary scientific formats — `0.00E+00` and its widths — do round-trip,
through `<number:scientific-number>`. They did not until it was written:
the code fell through to the plain-number branch, so `0.00E+00` became
`0.00` and the file displayed a plain decimal in LibreOffice too.

With `readStyles: true`, the ODS reader opens `styles.xml` when present
and resolves common cell and number styles. Automatic styles in
`content.xml` take precedence. Parent style chains are applied, child over
parent; the family's `style:default-style` is not. An explicit cell style
wins over the row default, which wins over the column default. Repeated
cells inherit each destination column's format. Trailing empty cells with
the Calc `Default` style are treated as padding. `writeOds` regenerates styles,
master pages and settings from the supported fields. Original style
names, inheritance chains and additional views are lost.

See [What ODS carries](../README.md#what-ods-carries) for the consequences
worth knowing before relying on it.

## `Sheet.rows` is not guaranteed rectangular

Every reader returns `rows: CellValue[][]`, and they do not agree on the
shape of an empty row. `readXlsx` pads to the sheet's bounding box, so an
all-empty row comes back as `[null, null, …]`; `readOds` returns `[]` for
it, and `parseCsv` returns whatever the file had, so a short line stays
short.

Code that walks a sheet generically — `sheetToObjects`, `toHtml`,
`toMarkdown`, `a11y.audit`, the schema validator — has to read
`row[i] ?? null` rather than assume a slot exists. That is what they all
do; it is written down here because nothing said so.

The streaming readers _do_ agree: `streamXlsxRows`, `streamXlsRows` and
`streamOdsRows` all skip an entirely empty row and keep the true index on
`StreamRow`, so a gap in the indexes is the signal.

For `streamXlsxRows`, "empty" means what it means to `readXlsx` without
`readStyles`, and that is not "every value is null". Excel writes a
`<row>` for every row that ever had a format, a height or a hidden flag,
often holding a self-closing `<c r="B7" s="3"/>` per styled position;
none of those cells counts toward `readXlsx`'s bounding box, so the row
is not yielded. A cell that does count yields its row even when its value
is null — a formula with no cached result, or a shared-string index the
table does not have. The row set `streamXlsxRows` yields for a sheet is
the set of rows `readXlsx(…, { sparse: true })` has a cell in, not
counting a cell that exists only to carry a hyperlink or comment. Under
`readStyles: true`, `readXlsx` does count a style-only cell — it carries
a style then — so it has rows the stream, which reads no styles, skips.
Up to v1.3.0 the stream yielded every `<row>` element, so an Excel-saved
sheet could stream hundreds of all-null rows `read()` did not have.

The same test decides a cell's value. A cell that does not count is
`null` in the stream, as it is a hole in `readXlsx`, even in a row that
is yielded for another cell. Up to v1.3.0 the stream resolved it anyway:
`<c t="b"/>` came out `false`, an empty `t="str"` came out `""`, and
`<c t="s"/>` with no `<v>` came out as the first shared string.

By default a `StreamRow` carries values only, so the stream cannot say
that `"#N/A"` is an error rather than text, or that a number came from a
formula. `streamXlsxRows(bytes, { cellTypes: true })` adds `types` and
`formulaResultTypes`, which are `Cell.type` and `Cell.formulaResultType`
as `readXlsx` reports them, aligned with `values` and `"empty"` where the
row has no cell. The corresponding `formulaResultTypes` entry is
`undefined`. With `range`, rows keep their column indexes and extend
through the last requested column or the last cell, whichever is farther.

One exception to the row sets matching: a `<c>` whose `r` names a
different row from its `<row>`. `readXlsx` places the cell by its own
`r`, and the stream places it in the enclosing `<row>`, so
`<row r="2"><c r="A5">` is row index 4 to one and row index 1 to the
other. No producer hucre has a fixture from writes one; the readers are
left as they are rather than guessing which `r` a malformed file means.

`maxRows` also counts differently in the two XLSX readers.
`streamXlsxRows` counts the rows it yields. `readXlsx` counts `<row>`
elements from the top of `sheetData`, so two kinds of row use up its cap
that do not use up the stream's:

- a row with no counted cell, such as a styled empty row, and
- a row before the start of `range`.

So on a sheet that interleaves styled empty rows with data, `readXlsx`
can return fewer data rows than the stream under the same `maxRows`. With
`range: "A2:A9", maxRows: 1`, `readXlsx` returns nothing, because row 1
used up the cap, while the stream returns row 2.

They do **not** agree on how many sheets they walk. `streamXlsxRows` and
`streamXlsRows` yield one sheet — the first, unless `sheet` names another —
while `streamOdsRows` walks every sheet in the document and tags each row
with `sheetIndex`. So the same loop over a three-sheet workbook gives you
one sheet of it as `.xlsx` or `.xls` and all three as `.ods`, silently.
For XLSX and XLS, pass `sheet` to select one sheet. For ODS use
`sheets: ["Sales"]` or `sheets: [0]`. Unknown names yield no rows.
An empty list selects all sheets. A positive ODS stream `maxRows` counts
yielded rows across all selected sheets.

With sequential input, `streamOdsRows` can start at `content.xml` if
`mimetype` precedes it and the local ZIP headers give usable sizes.
It checks the local CRC when present and can finish before the archive
tail arrives. Otherwise it buffers the archive for random access and
checks the central directory CRC. `maxInputBytes` limits both the retained
prefix and any full archive buffered from the source.

Both paths decode `content.xml` incrementally. The parser feeds at most 8 KiB at a time,
holds the unfinished row and drains completed rows before parsing more.
Repeated rows expand as requested. Without native raw DEFLATE support the
ZIP fallback still inflates the complete entry. A complete read checks the
entry checksum when present and rejects incomplete or mismatched XML.
Rows may have been yielded before an error. Stopping early, including via
`maxRows`, cancels the entry without validating its unread tail.

`streamXlsRows` reads the `.xls` itself whole, since a CFB container needs
random access, and streams the sheet out of it, so its memory follows the
file and its shared strings rather than the sheet. To stream, the cells
have to come in row order — the order BIFF lays its row blocks out in,
and the one Excel writes.
A sheet whose records go back a row is buffered and yielded in order
instead, holding its cells as `readXls` would, under the same
`maxTotalCells` bound.

### `streamXmlRows` gives you a row's own keys, not a rectangle

XML rows are objects rather than arrays, and the two XML readers differ
in one way worth knowing before you swap one for the other.

`readXml` returns a **rectangle**: it collects the union of every row's
keys and fills the gaps, so a record with no `<note>` still comes back
with `note: null` and an empty `<record/>` is a row of nulls.

Knowing that union means having read the last row, so `streamXmlRows`
cannot do it — each row carries **only the keys it had**, and an empty
`<record/>` yields `{}`. Read `values.note ?? null` rather than
`values.note` when moving code across; `undefined` is where `null` used
to be.

It is the same cause as the `rowTag` difference already documented on
that function: what a streaming reader gives up is everything that
depends on the end of the document.

## XLSX workbook read warnings

Some broken references allow recovery. A cell pointing at a shared string
the file does not have reads as `null`; a cell naming a format that is
not there reads unstyled. That is the right default for a format you
receive rather than control — half a sheet is usually more useful than an
exception.

It used to be the only mode, which made a damaged file indistinguishable
from a clean one. `ReadOptions.onWarning` is the other half:

```ts
const warnings: ReadWarning[] = []
const wb = await readXlsx(bytes, { onWarning: (w) => warnings.push(w) })

// unresolved-shared-string — Cell A1 points at shared string 9999, which
// the file does not have (3 present). Read as empty.
```

Each warning carries a `code` and a message, with location where available. Nothing changes when the option is omitted, and a file hucre wrote
produces none.

| code                       | what silently went missing                                     |
| -------------------------- | -------------------------------------------------------------- |
| `unresolved-shared-string` | a cell's text; reads as empty                                  |
| `unresolved-style`         | a cell's format; reads unstyled                                |
| `unresolved-dxf`           | a conditional rule's formatting; the rule keeps its condition  |
| `unresolved-hyperlink`     | a link's target; reads as an empty target                      |
| `unusable-paper-size`      | the sheet's paper size; reads as unset                         |
| `malformed-cell-ref`       | one cell whose `r` is not a reference; the sheet is still read |

Each is a place where leniency produces something _indistinguishable from
correct_ — an empty cell, an unstyled cell, a rule that paints nothing, a
link that goes nowhere. Where a reader drops something that is visibly
absent instead, there is no warning, because none is needed.

Structural damage still throws: a missing `xl/workbook.xml`, or a
worksheet part a sheet declares and the archive does not contain, is a
`ParseError`. The difference is whether the answer would be _short_ or
_wrong_.

## Read options, per reader

`ReadOptions` is one interface for `readXlsx`, `readOds`, `readXlsb`,
`readXls` and `read`. Not every option means something to every format:

| option                 | `readXlsx` | `readOds` | `readXlsb` | `readXls` |
| ---------------------- | :--------: | :-------: | :--------: | :-------: |
| `maxInputBytes`        |    yes     |    yes    |    yes     |    yes    |
| `maxTotalCells`        |    yes     |    yes    |    yes     |    yes    |
| `maxDecompressedBytes` |    yes     |    yes    |    yes     |    n/a    |
| `maxSpinCount`         |    yes     |    n/a    |    yes     |    n/a    |
| `sheets`               |    yes     |    yes    |    yes     |    yes    |
| `readStyles`           |    yes     |    yes    |    n/a     |    n/a    |
| `dateSystem`           |    yes     |    n/a    |    yes     |    yes    |
| `dates`                |    yes     |    n/a    |    yes     |    yes    |
| `password`             |    yes     |     —     |    yes     |     —     |
| `maxRows`              |    yes     |    yes    |    yes     |    yes    |
| `range`                |    yes     |    yes    |    yes     |    yes    |
| `columnRanges`         |    yes     |    n/a    |    n/a     |    n/a    |
| `sparse`               |    yes     |    n/a    |    n/a     |    n/a    |
| `onWarning`            |    yes     |     —     |     —      |     —     |
| `codepage`             |    n/a     |    n/a    |    n/a     |    yes    |

`n/a` means the option cannot apply: ODS stores ISO date strings, so
there is no 1900/1904 system to pick and no serial to return, neither
legacy reader surfaces styles at all, `.xls` is a CFB container rather
than a ZIP, and ODS encryption is not implemented (#156). A `—` is a gap, not a decision.

`readXlsb` and `readXls` take `sheets`, `maxRows`, `range` and
`maxTotalCells` to mean what they mean for `readXlsx`: `maxRows` counts
the rows the file holds, not row numbers, and an unselected sheet is not
decoded. A truncated record, a sheet with no end record, or two sheets
sharing one body is a `ParseError`.

### Resource limits

The bounds in `src/limits.ts` are exported from the root, so a caller can
quote `MAX_TOTAL_CELLS` in their own message instead of hard-coding
20,000,000. Set `maxInputBytes` for buffered stream input, `maxTotalCells` for dense
sheets, `maxDecompressedBytes` per ZIP entry and `maxSpinCount` for
encrypted OOXML. Byte arrays already in memory bypass `maxInputBytes`.

Two fixed limits clamp oversized counts on read.

| bound              | where                         |
| ------------------ | ----------------------------- |
| `MAX_REPEAT_COUNT` | ODS `text:c` / decimal places |
| `MAX_SPAN_CELLS`   | HTML `rowspan` x `colspan`    |

`MAX_SPAN_CELLS` also belongs to `fromHtml`, which takes its own options
type rather than `ReadOptions`.

## XLS and XLSB — read only

No writer exists for either. What the readers surface is narrower than
XLSX, which matters because converting to XLSX can only carry what was
read:

|                                                 | XLS (BIFF5 / BIFF8) | XLSB |
| ----------------------------------------------- | ------------------- | ---- |
| Sheet names, strings, numbers, booleans, errors | yes                 | yes  |
| Dates, honouring the file's 1900/1904 flag      | yes                 | yes  |
| Formula **values** (never the formula text)     | yes                 | yes  |
| Merges                                          | yes                 | yes  |
| Hidden and very hidden sheets                   | yes                 | yes  |
| Everything else on `Sheet` / `Workbook`         | no                  | no   |

So **XLS/XLSB → XLSX is a values-and-names conversion**. Every formula
becomes a hard-coded value, styles and dimensions are dropped, and
workbook properties and named ranges are lost.

BIFF5 and BIFF7 (Excel 5.0/95) read the same set. Their text is bytes in
one Windows code page: the file's CODEPAGE record names it, `codepage`
stands in for a file that carries none (1C exports do this), and
Windows-1252 is the last resort. Anything older is rejected outright
rather than misread.

## CSV / TSV

Symmetric: delimiter (including tab auto-detection), quote character, line
separator, header handling, `skipHeaderRow`, type inference, leading-zero
preservation, comment lines, and formula-injection escaping — which now
has an inverse in `unescapeFormulae`.

Two things a `writeCsv` → `parseCsv` round-trip does not carry, both
facts about the format rather than defects. Property testing found them
(#473); they are here so nobody has to find them again.

**A final row holding a single empty cell is lost.** It renders as
nothing after the preceding line's terminator, and a file ending in a
terminator is universally read as having no record after it. RFC 4180
leaves the trailing CRLF optional and says nothing about the ambiguity.
A trailing row of _two_ empty cells survives — it renders as a bare
delimiter — and so does an empty row anywhere but the end.

**Delimiter auto-detection is a guess, and a file can defeat it.**
`[["with,comma"], ["with\ttab"]]` written with the default comma quotes
its one comma, so the only unquoted separator character left in the file
is a tab — and `parseCsv` is right to read it as tab-separated. Pass
`delimiter` when you know it; there is no reading of those bytes that
recovers the intent.

**Encoding is read, not guessed.** The readers take bytes and honour a
byte-order mark — UTF-8, UTF-16LE, UTF-16BE — and fall back to UTF-8.
Anything else has to be named through `encoding`, because an encoding like
windows-1254 leaves no trace in the file and distinguishing it from
windows-1252 by byte frequency is a guess. The write side emits UTF-8
only; `bom: true` is the option that makes Excel read it correctly on
every locale.

One-way, and documented on each option:

| option               | why                                                                                                                          |
| -------------------- | ---------------------------------------------------------------------------------------------------------------------------- |
| `nullValue`          | CSV has no null. Any token you choose reads back as that string, and treating `""` as null would guess for every empty field |
| custom `dateFormat`  | the reader recognises ISO only, and `03/04/2024` cannot be disambiguated. The ISO default does round-trip                    |
| `quoteStyle: "none"` | produces output no read option can reliably parse back — inherent to the mode                                                |

`CsvReadOptions.escape` is honoured on read with no writer counterpart:
hucre can read a backslash-escaped dialect it does not write.

There is no `parseTsv`. TSV reads through `parseCsv` because tab is an
auto-detect candidate — which is a guess, and a single-column TSV or one
whose values contain commas can lose to `,`. Pass `delimiter: "\t"` when
you know.

## JSON / NDJSON

The most symmetric formats in the library. Values and types round-trip in
both the whole-string and streaming readers and writers.

ISO dates round-trip **under `typeInference`**, which is off by default.
JSON already carries numbers and booleans, so the only type it genuinely
cannot express is a date — and reviving one means deciding that a string
which looks like a date was meant as one, which is the caller's call:

```ts
parseJson(json).data[0].when // "2024-01-15T00:00:00.000Z"
parseJson(json, { typeInference: true }).data[0].when // Date
```

Same option, same default, same reasoning as `CsvReadOptions`.

Nesting is the exception worth understanding. `flatten` turns
`{user:{name}}` into `{"user.name"}` by default on read, and
`unflatten: true` reverses it on write — but not exactly, and it cannot
be made exact: `flatten` does not escape dots that were already in a key,
so `{"a.b": 1}` and `{a:{b:1}}` are indistinguishable by the time the
inverse runs. Every dot is treated as a separator. Primitive arrays are
joined into one cell and are not recoverable at all.

`workbookToJson` emits a bare array for a one-sheet workbook and a
sheet-keyed object otherwise; `shape: "sheets"` pins the keyed form, and
`jsonToWorkbook` reads either. `parseJson` on a multi-sheet document
throws rather than returning one row of stringified sheets.

`format: "arrays"` and `format: "columns"` (in `src/export/json.ts`) are
write-only — handoffs to a charting library or dataframe, with no reader.

## XML

Reads and writes nested data, and its writer is the one that un-flattens
dot-paths. Its asymmetry is the mirror image of JSON's: `readXml` returns
every value as a string, with no type-inference option.

## HTML

`fromHtml` reconstructs values, types, merges, header structure
(`<thead>` or an all-`<th>` row → `a11y.headerRow`), and `<caption>` →
`a11y.summary`. Type CSS classes are honoured as declarations, so a
string `"42"` written by `toHtml` comes back a string.

Named HTML entities are decoded from the HTML 4.01 set plus `&apos;`; a
reference outside it is left as written rather than guessed at. `<br>`
becomes a newline. `<script>` and `<style>` are skipped as raw text, the
way HTML5 parses them. `<tfoot>` is placed last however it was declared,
matching where a browser renders it. A document with several tables reads
the first unless `tableIndex` says otherwise.

Not reconstructed: inline styles, the `<style>` block, `role` and
`aria-label`. There is nowhere in `Sheet` for CSS to live, and inventing
a place for it would be a bigger lie than saying HTML export is
presentation output. Cell text is trimmed on read and preserved on write —
indentation in markup is not data.

## Markdown — write only

There is no `fromMarkdown`, and none is planned. `toMarkdown` is a
terminal output format, not an interchange one: it truncates any cell over
50 characters by default and converts newlines to `<br>` with no inverse.

---

Every gap on this page is either a deliberate scope decision or has an
open issue. Anything else is a bug.
