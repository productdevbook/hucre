# Spreadsheet specification evidence and backlog

A clause in [the test inventory](../scripts/spec-coverage.mjs) identifies
the subject of a test. Read the assertion before inferring which behavior
it verifies. The [vocabulary report](SPEC-COVERAGE.md) finds names in
source and sample files. [OOXML validation](../scripts/validate-ooxml.mjs)
and [ODF validation](../scripts/validate-odf.mjs) check selected generated
parts against schemas. Each answers a different question. None supplies
a denominator for all requirements of a standard.

## Reading a CI run

Open the [CI runs for v2](https://github.com/productdevbook/hucre/actions/workflows/ci.yml?query=branch%3Av2)
and select a commit. Its summary and `compatibility-<sha>` artifact separate four measures.

| Question                               | Evidence                                                                             | How to count what remains                                                                                                                        |
| -------------------------------------- | ------------------------------------------------------------------------------------ | ------------------------------------------------------------------------------------------------------------------------------------------------ |
| Did the selected behaviors pass?       | `clauses.json` lists each mapped test and standard reference.                        | Subtract passed clauses from selected clauses. Unmapped requirements have no count yet.                                                          |
| Are the generated parts valid?         | `xlsx-parts.json` and `ods-parts.json` list individual parts.                        | Inspect failures and exclusions separately. The OOXML suite uses Transitional schemas. The ODF run omits ID/IDREF checking.                      |
| Which schema names need investigation? | `sml.json` and `odf.json` compare declarations with source and fixtures.             | Start with the two `*-review.json` files. They list names in real samples with no source match. A match can occur in comments or unrelated code. |
| Which applications ran?                | `compatibility.md` and `compatibility.json` show the consumer, scope and job result. | Check skipped jobs independently. Visual review stays unverified and full conformance stays null.                                                |

To expand the selection, link a specific version and clause to a focused
test in [the inventory](../scripts/spec-coverage.mjs). Verify the failure
case as well as a positive example. Keep the report with the commit so
a changed denominator is visible. Reproduce the behavior check locally with

```sh
bun x vitest run --reporter=json --outputFile=spec-tests.json $(node scripts/spec-coverage.mjs --list-tests)
node scripts/spec-coverage.mjs --vitest spec-tests.json --evidence clauses.json
```

The `excel-fixtures-<sha>` artifact contains batch, edited, stream and
incremental XLSX files plus `CHECKLIST.md`. Record the Excel build, any
repair warning, chart appearance and recalculated values after reopening.
For the automated desktop check use a dedicated interactive Windows runner
with licensed Excel, VBScript and labels `self-hosted`, `Windows`, `X64` and
`hucre-excel`. Restrict it to trusted code and set repository variable
`HUCRE_EXCEL_RUNNER=true` only when available. The job runs on pushes
only. A skipped job leaves `allJobsPassed` false.

## Following a finding back to a file

The inventory command uses Bun to load the repository ZIP and XML readers
before a build. It records file paths, XML parts and owner tags without
copying cell values. In each `*-review.json`, one entry groups a kind and
name with the types declaring it and the observed examples. A matching
local name cannot establish which type applied to the original XML.
Comments, character data and foreign SpreadsheetML lookalikes are excluded.

The behavior report (`clauses.json`, schema version 2) groups tests from
different files under a single standard and clause number. Citations
include the file path and line numbers. All mapped assertions must pass.
`xlsx-links.json` records internal targets, external link counts and
note anchors per package. A VML drawing still falls outside XSD validation.
Its comment references and grid bounds have separate checks.

### What the checks cover

The [ODF validator](../scripts/validate-odf.mjs) checks the content,
styles, metadata and settings from all three ODS writers and checks the
manifest when its schema is available. Before validation it removes
`calcext:conditional-formats`, `loext:table-protection` and `loext`
attributes. A passing result says nothing about those extensions. The
[Calc harness](../scripts/libreoffice.mjs) separately exercises selected
rules, protection, database ranges, filters, printing, pictures, outlines,
breaks, formats and views. Check its job log for the commit in question.
See [ODS losses](PARITY.md#ods).

Package link checks establish reachability. They cannot tell whether a
chart still refers to the intended cells or a copied pivot cache is
current. Compare [chart edits](../test/xlsx-preserved-chart-edits.test.ts),
[linked objects](../test/xlsx-preserved-objects.test.ts) and
[workbook settings](../test/xlsx-preserved-workbook.test.ts) with the
[save limits](PARITY.md#editing-an-xlsx-package). Desktop Excel opening,
repair behaviour and visual layout remain unverified.

## Snapshot at 315fa6b

[CI run 52748256661](https://github.com/productdevbook/hucre/actions/runs/52748256661)
recorded 61 of 61 selected clauses passing from 60 tests and 73 mappings.
The [report](https://github.com/productdevbook/hucre/actions/runs/52748256661/artifacts/18239414746)
contains 164 valid XLSX parts, one excluded VML drawing and 15 valid ODS
parts. The [desktop samples](https://github.com/productdevbook/hucre/actions/runs/52748256661/artifacts/18239223368)
still need an Excel run. CI artifacts expire. Use the same workflow to
regenerate the evidence.

| Schema                 |       Source mentions | No match | In fixtures without a match | Distinct names to investigate |
| ---------------------- | --------------------: | -------: | --------------------------: | ----------------------------: |
| SpreadsheetML          | 1,364 / 2,117 (64.4%) |      753 |                          19 |                            13 |
| ODF spreadsheet subset |     184 / 377 (48.8%) |      193 |                           9 |                             9 |

## What a missing name means in practice

At `6e85c9f`, we saved each of the 27 XLSX fixtures with `openXlsx` and
`saveXlsx`, using sparse mode for `excel-sparse.xlsx`. A separate XML
reader compared the original and saved attribute values by part and
owner tag. Each count below is the number of source parts with that
attribute. Several attributes may occur in one part.

| Attributes                                                                                      | Observed on save                                                                                                                                                                                                                                      |
| ----------------------------------------------------------------------------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `activeCell`, `tabSelected`, `zoomToFit`                                                        | Matched in 7/7, 10/10 and 1/1 parts respectively. The chart sheet carries the last example.                                                                                                                                                           |
| `firstSheet`, `tabRatio`, `minimized`, the scroll and sheet tab flags, `autoFilterDateGrouping` | All seven matched in each of six workbooks. A view can preserve attributes generically even if a literal source search misses them.                                                                                                                   |
| `filterPrivacy`, `defaultThemeVersion`                                                          | Matched in 21/21 workbooks. This checks stored flags only.                                                                                                                                                                                            |
| `outlineLevelRow`, `outlineLevelCol`, `quotePrefix`, `pivotButton`                              | These samples contained only zeroes. The writer omitted them. [Outline tests](../test/roundtrip-sheet-format.test.ts) and [quoted text tests](../test/xlsx-quote-prefix.test.mjs) exercise nonzero cases. An enabled pivot button remains unverified. |
| `fileVersion` and its producer fields                                                           | Omitted from all 21 workbooks that supplied them.                                                                                                                                                                                                     |

The [opened workbook tests](../test/xlsx-preserved-workbook.test.ts)
now check an enabled `pivotButton` and the named style link in the saved
cell format. This verifies XML retention. The button's behaviour in Excel
remains unverified.

The following list keeps the original investigation topics from `3c79037`.
The [fixture tests](../test/real-files.test.ts) now exercise edits to
the Excel and openpyxl view examples.

A name such as `tabSelected` occurs under more than one schema type.
Check its XML parent before assigning a gap to a feature. For each
candidate compare a freshly generated export and a saved edit of an
existing file. An opaque part may survive the edit without parser support.

| Original candidates     | Candidates from the reports                                                                                                                                             | Observable behavior                                                                                            |
| ----------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------- |
| Text and dates          | `quotePrefix`, `table:null-year`                                                                                                                                        | Compare the stored type and displayed text of a leading-zero identifier and a two-digit year.                  |
| Formula evaluation      | `table:calculation-settings`, `table:automatic-find-labels`, `table:case-sensitive`, `table:maximum-difference`, `table:use-regular-expressions`, `table:use-wildcards` | Recalculate in Calc and compare the results with the original after changing one precedent.                    |
| Visible state           | `activeCell`, `tabSelected`, `firstSheet`, `baseColWidth`, `outlineLevelRow`, `outlineLevelCol`, `zoomToFit`, `number:fill-character`                                   | Check the selected sheet, active cell, outline levels, widths and displayed padding after reopen.              |
| Other workbook settings | `minimized`, `showHorizontalScroll`, `showVerticalScroll`, `showSheetTabs`, `tabRatio`, `pivotButton`, `autoFilterDateGrouping`                                         | Compare window controls, pivot controls and date filters in the original application.                          |
| Producer metadata       | `fileVersion`, `appName`, `lastEdited`, `lowestEdited`, `rupBuild`, `filterPrivacy`, `defaultThemeVersion`                                                              | Record which values survive a save and which are intentionally regenerated. Check privacy behavior separately. |

## Review of the original 21 mappings

The review retained 20 clause references after correcting three identifiers.
One additional case remains a producer compatibility test. This is a review
of the initial selection. Use the generated evidence file for current counts
and run status.

### OOXML

The following references are to [ECMA-376 Part 1](https://ecma-international.org/publications-and-standards/standards/ecma-376/).

| Clauses                                                             | What the selected assertions establish                                                                                                                                                                                                                  |
| ------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| [§18.2.27][workbook], [§18.3.1.99][worksheet]                       | [Writer ordering](../test/writer-spec-compliance.test.ts) checks workbook protection against views and worksheet pictures against tables and extensions. Other child orderings need their own assertions.                                               |
| [§18.3.1.4][row], [§18.3.1.73][worksheet], [§18.3.1.32][validation] | [Empty cells](../test/xlsx-empty-cell-no-style.test.ts) exercise the default style, [row styles](../test/row-style.test.ts) the emitted style flags and [validation](../test/roundtrip-validation-without-type.test.ts) an omitted type.                |
| [§18.4.8][strings], [§18.18.11][cell]                               | [Shared rich text](../test/rich-text-shared-strings.test.ts) checks run recovery. [ISO dates](../test/iso-date-cells.test.ts) cover plain dates and an explicit time zone. The cell type enumeration is broader.                                        |
| [§18.8.27][colors], [§18.8.30][formats]                             | [Palette checks](../test/indexed-color-palette.test.ts) sample entries and length. [Style parsing](../test/styles-parser.test.ts) checks date detection after a format ID override. Excel's rendering of those overrides needs separate verification.   |
| [§21.2.2.22][bubble], [§21.2.3.42][shape]                           | [Chart series](../test/coverage-chart-series.test.ts) reads the bubble size reference and six 3D shape tokens. The earlier citations to §21.2.2.30 and §21.2.3.34 pointed elsewhere.                                                                    |
| [§21.2.2.52, §21.2.2.55 and §21.2.2.211][series]                    | [Chart parser tests](../test/coverage-chart-series.test.ts) exercise rejection of malformed point indices, error bar selectors and trendline types. These assertions describe parser decisions. Review optional children separately against the schema. |

### Other formats and Microsoft extensions

| Reference                                                                                                                       | What the selected assertions establish                                                                                                                                                                                                                                                                                                                    |
| ------------------------------------------------------------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| [MS-XLSX §2.2.2](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/3d025add-118d-4413-9856-ab65712ec1b0)     | [Future function prefixes](../test/formula-future-prefix.test.ts) checks stored formula spelling for selected functions. Calculation is a separate application check.                                                                                                                                                                                     |
| [MS-XLS §2.4.265](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/b6231b92-d32e-4626-badd-c3310a672bab)  | [Binary string parsing](../test/coverage-binary-formats.test.ts) exercises an SST with mixed string encodings and a continuation. The individual string structure and continuation rules deserve separate mappings.                                                                                                                                       |
| [MS-XLSB §2.5.10](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xlsb/1e3e0c46-6175-4123-b02b-903643a5cc07) | [The styled date case](../test/xlsb-short-records.test.ts) exercises a full Cell header via its style. This corrects the former §2.5.9 reference.                                                                                                                                                                                                         |
| SheetJS short records                                                                                                           | The same [fixture tests](../test/xlsb-short-records.test.ts) verify implicit columns. Microsoft's [record table §2.3.2](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xlsb/30e2eaae-0b1e-4e8e-a465-e1ce5575868d) jumps from 11 to 19. Keep IDs 12–18 outside clause totals. The previous ShortCell citation actually describes Cell. |
| [ODF 1.3 Part 2 §3.3][packages]                                                                                                 | [SheetJS input](../test/ods-third-party.test.ts) checks tolerance when the MIME entry appears late. [ODS writer tests](../test/ods.test.ts) separately check entry placement, compression and the local header.                                                                                                                                           |
| [XML 1.0 §2.3](https://www.w3.org/TR/xml/#sec-common-syn) and [§2.11](https://www.w3.org/TR/xml/#sec-line-ends)                 | [Names](../test/xml-names.test.ts) exercise Turkish letters. [Line endings](../test/xml-eol-normalization.test.ts) exercise literal CRLF and CR normalization. These are shared XML behaviors.                                                                                                                                                            |

## Next behavioral checks

Each row identifies an observation still missing from the reviewed evidence.
Existing adjacent tests make useful starting points. Test a valid input
and the smallest change that would expose a silent loss. Record expected
values independently of Hücre's output.

| Area                                                              | Existing evidence                                                                                                                          | Missing check and acceptance criterion                                                                                                                                            |
| ----------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------ | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| OOXML markup compatibility, [ECMA-376 Part 3][ecma]               | [Worksheet branch selection](../test/xlsx-alternate-content.test.ts) checks choices and fallbacks in both readers.                         | Check alternate content outside worksheets and account for extension namespaces before broadening the supported set.                                                              |
| SpreadsheetML styles and DrawingML                                | [Bubble chart edit](../scripts/office-roundtrip.mjs) checks references and color in Calc and ONLYOFFICE using a converted scatter fixture. | Compare rendered bubble sizes and displayed format overrides before and after a value edit in Excel and Calc.                                                                     |
| [ODF 1.3 Part 3][odf-schema]                                      | [Local names](../test/ods-named-ranges.test.ts) and [column styles](../test/ods-column-default-style.test.ts)                              | Compare a cell that relies on `style:default-style` with what Calc displays.                                                                                                      |
| [OpenFormula, ODF 1.3 Part 4][formula]                            | [Calc recalculation](../scripts/libreoffice.mjs) checks quoted sheets, local and global names and B2-relative references after edits.      | Check formula names and references across sheet renames, including an escaped apostrophe.                                                                                         |
| [Excel implementation notes][office] and [MS-XLSX formulas][xlsx] | [Dynamic array metadata](../test/formulas-advanced.test.ts) and [future prefixes](../test/formula-future-prefix.test.ts)                   | Recalculate a dynamic array in desktop Excel with a blocked spill, then clear the obstruction. Check the error, recovered range, saved values and any repair log after reopening. |

## Application evidence

Use [the application checks](V2.md) and [fixture provenance](../test/fixtures/PROVENANCE.md)
as the baseline. Record the application build, operating system, producer,
input fixture, operation, expected result and observed result for each run.
Keep skipped checks visible when an application is unavailable.

- **Excel desktop.** Run [the Excel harness](../scripts/excel.mjs) with Excel installed. Capture repair warnings and inspect chart layout after resave. The Open XML SDK path checks package structure and programmatic edits.
- **Calc and ONLYOFFICE.** Extend [the edit and reopen cases](../scripts/office-roundtrip.mjs) with visual comparisons of the bubble chart. Record UI recalculation separately from cached values returned by a converter. Retain the existing Sales chart observations as evidence for that example alone.
- **Gnumeric.** [The conversion test](../scripts/gnumeric.mjs) seeds incorrect cached totals in both formats and requires ssconvert to recalculate the expected values. Check styles and chart rendering separately.
- **Other consumers.** There is no comparable reviewed run here for Apple Numbers or Google Sheets. Before claiming compatibility, use a non-sensitive fixture and record imported types, date epoch, formula results and references after export and reopen.

[ecma]: https://ecma-international.org/publications-and-standards/standards/ecma-376/
[workbook]: https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.sheets?view=openxml-3.0.1
[worksheet]: https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.sheetdata?view=openxml-3.0.1
[row]: https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.row?view=openxml-3.0.1
[validation]: https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.datavalidations?view=openxml-3.0.1
[strings]: https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.sharedstringtable?view=openxml-3.0.1
[cell]: https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.cell?view=openxml-3.0.1
[colors]: https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.colors?view=openxml-3.0.1
[formats]: https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.numberingformats?view=openxml-3.0.1
[bubble]: https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.charts.bubblechartseries?view=openxml-3.0.1
[shape]: https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.charts.shape?view=openxml-3.0.1
[series]: https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.charts.scatterchartseries?view=openxml-3.0.1
[packages]: https://docs.oasis-open.org/office/OpenDocument/v1.3/os/part2-packages/OpenDocument-v1.3-os-part2-packages.html
[odf-schema]: https://docs.oasis-open.org/office/OpenDocument/v1.3/os/part3-schema/OpenDocument-v1.3-os-part3-schema.html
[formula]: https://docs.oasis-open.org/office/OpenDocument/v1.3/os/part4-formula/OpenDocument-v1.3-os-part4-formula.html
[office]: https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/
[xlsx]: https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/3d025add-118d-4413-9856-ab65712ec1b0
