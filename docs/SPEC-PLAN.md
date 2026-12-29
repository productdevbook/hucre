# Spreadsheet specification evidence and backlog

A clause in [the test inventory](../scripts/spec-coverage.mjs) identifies
the subject of a test. Read the assertion before inferring which behavior
it verifies. The [vocabulary report](SPEC-COVERAGE.md) finds names in
source and sample files. [OOXML validation](../scripts/validate-ooxml.mjs)
and [ODF validation](../scripts/validate-odf.mjs) check selected generated
parts against schemas. Each answers a different question. None supplies
a denominator for all requirements of a standard.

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

| Area                                                                 | Existing evidence                                                                                                         | Missing check and acceptance criterion                                                                                                                                                                                                                |
| -------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| OOXML packaging and markup compatibility, [ECMA-376 Parts 2–4][ecma] | [Strict relationship matching](../test/reader-parity.test.ts) and [OOXML examples](../test/ooxml-spec-compliance.test.ts) | Add packages with an unsupported `mc:Choice` and an equivalent fallback containing distinguishable values. Both readers must return exactly the expected branch. Repeat with a supported choice and verify no duplicate rows.                         |
| SpreadsheetML styles and DrawingML                                   | [Row styles](../test/row-style.test.ts) and [chart round trips](../test/chart-roundtrip.test.ts)                          | Open a workbook with a format ID override and a bubble chart in Excel and Calc. Record displayed text, source ranges and bubble sizes before and after a value edit. Verify rendered changes independently of XML order.                              |
| [ODF 1.3 Part 3][odf-schema]                                         | [Workbook names](../test/ods-named-ranges.test.ts) and [column styles](../test/ods-column-default-style.test.ts)          | Add a Calc workbook with two sheet-local names sharing a spelling and a column inheriting a named style from `styles.xml`. Check the resolved ranges and rendered formats after editing an unrelated cell. Track unsupported preservation explicitly. |
| [OpenFormula, ODF 1.3 Part 4][formula]                               | [Formula serialization](../test/ods-formula-richtext.test.ts)                                                             | Use Calc to recalculate a formula spanning quoted sheet names and a scoped name after editing its precedent. Assert the new cached value and formula references on reopen.                                                                            |
| [Excel implementation notes][office] and [MS-XLSX formulas][xlsx]    | [Dynamic array metadata](../test/formulas-advanced.test.ts) and [future prefixes](../test/formula-future-prefix.test.ts)  | Recalculate a dynamic array in desktop Excel with a blocked spill, then clear the obstruction. Check the error, recovered range, saved values and any repair log after reopening.                                                                     |

## Application evidence

Use [the application checks](V2.md) and [fixture provenance](../test/fixtures/PROVENANCE.md)
as the baseline. Record the application build, operating system, producer,
input fixture, operation, expected result and observed result for each run.
Keep skipped checks visible when an application is unavailable.

- **Excel desktop.** Run [the Excel harness](../scripts/excel.mjs) with Excel installed. Capture repair warnings and inspect chart layout after resave. The Open XML SDK path checks package structure and programmatic edits.
- **Calc and ONLYOFFICE.** Extend [the edit and reopen cases](../scripts/office-roundtrip.mjs) with the ODF and chart examples above. Record UI recalculation separately from cached values returned by a converter. Retain the existing Sales chart observations as evidence for that example alone.
- **Other consumers.** There is no comparable reviewed run here for Gnumeric, Apple Numbers or Google Sheets. Before claiming compatibility, use a non-sensitive fixture and record imported types, date epoch, formula results and references after export and reopen.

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
