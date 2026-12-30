import { expect, it } from "vitest"
import { writeXlsx } from "../src/xlsx/writer"
import { openXlsx, saveXlsx } from "../src/xlsx/roundtrip"
import { readXlsx } from "../src/xlsx/reader"
import type { Sheet, Workbook, Cell } from "../src/_types"
import {
  insertRows,
  deleteRows,
  insertColumns,
  deleteColumns,
  moveRows,
  sortRows,
  cloneSheet,
  copyRange,
  hideColumns,
  findCells,
  replaceCells,
  removeSheet,
  moveSheet,
} from "../src/sheet-ops"

function fixture(formula = "A1"): Sheet {
  return {
    name: "S",
    rows: [[3], [1], [2]],
    cells: new Map<string, Cell>([["0,1", { type: "formula", value: 3, formula }]]),
  }
}

it("shifts local qualifiers, reversed ranges and whole rows and columns, preserving names and literals", () => {
  const s = fixture('SUM(s!A2:A3,B3:B1,$2:$3,B:C,Other!A2,T[A2],"A2",a2,XFE1)')
  insertRows(s, 1, 1)
  deleteColumns(s, 2, 1)
  expect(s.cells!.get("0,1")!.formula).toBe(
    'SUM(s!A3:A4,B4:B1,$3:$4,B:B,Other!A2,T[A2],"A2",A3,XFE1)',
  )
  deleteRows(s, 2, 2)
  expect(s.cells!.get("0,1")!.formula).toBe(
    'SUM(#REF!,B2:B1,#REF!,B:B,Other!A2,T[A2],"A2",#REF!,XFE1)',
  )
})

it("moves internal destinations in both reader and author forms, leaving external anchors alone", () => {
  const s = fixture()
  const links = [
    { target: "S!A2", location: "S!A2" },
    { target: "", location: "A2" },
    { target: "#A2" },
    { target: "x.xlsx", location: "S!A2" },
  ]
  links.forEach((hyperlink, i) =>
    s.cells!.set("0," + i, { type: "string", value: "go", hyperlink }),
  )
  insertRows(s, 1, 1)
  expect(links).toEqual([
    { target: "S!A3", location: "S!A3" },
    { target: "", location: "A3" },
    { target: "#A3" },
    { target: "x.xlsx", location: "S!A2" },
  ])
  deleteRows(s, 2, 1)
  expect(links[0].target).toBe("#REF!")
})

it("keeps disjoint validations and conditional formats when one area disappears", () => {
  const s = fixture()
  s.dataValidations = [{ type: "custom", range: "A2 B3:C4", formula1: "S!B3", formula2: "A2" }]
  s.conditionalRules = [{ type: "expression", priority: 1, range: "D1:D3 E2", formula: "S!A2" }]
  deleteRows(s, 1, 1)
  expect(s.dataValidations![0]).toMatchObject({
    range: "B2:C3",
    formula1: "S!B2",
    formula2: "#REF!",
  })
  expect(s.conditionalRules![0]).toMatchObject({ range: "D1:D2", formula: "#REF!" })
})

it("aligns compact formats, filters and table columns, including totals", () => {
  const s = fixture()
  s.columnRanges = [
    { start: 1, end: 3, width: 17 },
    { start: 16383, end: 16383 },
  ]
  s.autoFilter = { range: "B1:D4", columns: [{ colIndex: 1 }, { colIndex: 2 }] }
  s.tables = [
    {
      name: "Items",
      range: "B1:D4",
      columns: [{ name: "Column1" }, { name: "Qty" }, { name: "Cost", totalFormula: "SUM(D2:D3)" }],
    },
  ]
  insertColumns(s, 2, 1)
  expect(s.columnRanges).toEqual([{ start: 1, end: 4, width: 17 }])
  expect(s.tables[0].columns.map((c) => c.name)).toEqual(["Column1", "Column2", "Qty", "Cost"])
  expect(s.autoFilter.columns).toEqual([{ colIndex: 2 }, { colIndex: 3 }])
  deleteColumns(s, 1, 3)
  expect(s.columnRanges).toEqual([{ start: 1, end: 1, width: 17 }])
  expect(s.autoFilter.columns).toEqual([{ colIndex: 0 }])
  expect(s.tables[0].columns).toEqual([{ name: "Cost", totalFormula: "SUM(B2:B3)" }])
  hideColumns(s, 1, 1)
  expect(s.columns![1]).toMatchObject({ width: 17, hidden: true })
  deleteColumns(s, 1, 1)
  expect(s.columnRanges).toEqual([])
})

it("preserves compact styles and widths before a hidden column", () => {
  const s = fixture()
  s.columnRanges = [{ start: 0, end: 5, width: 22, style: { numFmt: "0" } }]
  hideColumns(s, 2, 1)
  expect(s.columns).toEqual([
    { width: 22, style: { numFmt: "0" } },
    { width: 22, style: { numFmt: "0" } },
    { width: 22, style: { numFmt: "0" }, hidden: true },
  ])
})

it("moves print settings, headers and pivot outputs and drops deleted spans", () => {
  const s = fixture()
  s.pageSetup = { printArea: "$A$2:$C$3", printTitlesRow: "$2:$3", printTitlesColumn: "$B:$C" }
  s.pivotTables = [{ name: "P", cacheId: 0, location: "B2:C3", fields: [] }]
  s.a11y = { headerRow: 1 }
  insertRows(s, 1, 1)
  insertColumns(s, 2, 1)
  expect(s.pageSetup).toEqual({
    printArea: "$A$3:$D$4",
    printTitlesRow: "$3:$4",
    printTitlesColumn: "$B:$D",
  })
  expect(s.a11y.headerRow).toBe(2)
  expect(s.pivotTables[0].location).toBe("B3:D4")
  deleteRows(s, 2, 2)
  deleteColumns(s, 1, 3)
  expect(s.pageSetup).toEqual({})
  expect(s.pivotTables).toEqual([])
  expect(s.a11y.headerRow).toBeUndefined()
})

it("shifts chart corners and all series references, including quoted names", () => {
  const s = fixture()
  s.name = "Bob's"
  s.charts = [
    {
      kinds: ["bubble"],
      seriesCount: 1,
      anchor: { from: { row: 1, col: 1, rowOff: 2 }, to: { row: 3, col: 3 } },
      series: [
        {
          kind: "bubble",
          index: 0,
          valuesRef: "'Bob''s'!$B$2:$B$3",
          categoriesRef: "Data!A1:A2",
          bubbleSizeRef: "C2:C3",
        },
      ],
    },
  ]
  insertRows(s, 0, 1)
  deleteColumns(s, 2, 1)
  expect(s.charts[0].anchor).toEqual({
    from: { row: 2, col: 1, rowOff: 2 },
    to: { row: 4, col: 2 },
  })
  expect(s.charts[0].series![0]).toMatchObject({
    valuesRef: "'Bob''s'!$B$3:$B$4",
    categoriesRef: "Data!A1:A2",
    bubbleSizeRef: "#REF!",
  })
})

it("moves threads with their roots and removes orphan replies even out of order", () => {
  const s = fixture()
  const msg = { text: "a", personId: "p" }
  s.threadedComments = [
    { ...msg, id: "c", parentId: "b" },
    { ...msg, id: "b", parentId: "a" },
    { ...msg, id: "a", ref: "B2" },
    { ...msg, id: "d", ref: "D4" },
  ]
  insertColumns(s, 0, 1)
  expect(s.threadedComments[2].ref).toBe("C2")
  deleteRows(s, 1, 1)
  expect(s.threadedComments).toEqual([{ ...msg, id: "d", ref: "E3" }])
})

it("tracks moved blocks, displaced rows and enclosing ranges", () => {
  const s = fixture("A1+A3+SUM(A1:A3)")
  s.merges = [{ startRow: 0, endRow: 0, startCol: 1, endCol: 2 }]
  s.rowBreaks = [0, 1, 1]
  s.dataValidations = [{ type: "custom", range: "B1:C1", formula1: "D2" }]
  s.sparklines = [{ location: "D1", dataRange: "S!A1:C1" }]
  s.textBoxes = [{ text: "Hi", anchor: { from: { row: 0, col: 1 } } }]
  moveRows(s, 0, 1, 3)
  expect(s.cells!.get("2,1")!.formula).toBe("A3+A2+SUM(A1:A3)")
  expect(s.merges[0]).toMatchObject({ startRow: 2, endRow: 2 })
  expect(s.rowBreaks).toEqual([0, 2])
  expect(s.dataValidations[0]).toMatchObject({ range: "B3:C3", formula1: "D1" })
  expect(s.sparklines[0]).toMatchObject({ location: "D3", dataRange: "S!A3:C3" })
  expect(s.textBoxes[0].anchor.from.row).toBe(2)
  moveRows(s, 2, 1, 0)
  expect(s.cells!.get("0,1")!.formula).toBe("A1+A3+SUM(A1:A3)")
})

it("sorts cell formulas relatively and takes row-local features with their rows", () => {
  const s = fixture("$A1+A$1")
  s.threadedComments = [{ id: "a", personId: "p", ref: "A1", text: "x" }]
  s.sparklines = [{ location: "D1", dataRange: "A1:C1" }]
  s.images = [{ data: new Uint8Array(), type: "png", anchor: { from: { row: 0, col: 1 } } }]
  s.autoFilter = { range: "A1:B3" }
  sortRows(s, 0)
  expect(s.cells!.get("2,1")!.formula).toBe("$A3+A$1")
  expect(s.threadedComments[0].ref).toBe("A3")
  expect(s.sparklines[0]).toMatchObject({ location: "D3", dataRange: "A3:C3" })
  expect(s.images[0].anchor.from.row).toBe(2)
  expect(s.autoFilter.range).toBe("A1:B3")
})

it.each([false, true])(
  "translates copied formulas, including spill ranges, sparse=%s",
  (sparse) => {
    const s = fixture('SUM(A1:$B2,$A1,A$1,$A$1,Other!Z1,"A1")')
    if (sparse) s.rows = []
    const cell = s.cells!.get("0,1")!
    cell.formulaType = "array"
    cell.formulaRef = "B1:B2"
    copyRange(s, "B1:B2", "D3")
    expect(s.cells!.get("2,3")).toMatchObject({
      formula: 'SUM(C3:$B4,$A3,C$1,$A$1,Other!AB3,"A1")',
      formulaRef: "D3:D4",
    })
    copyRange(s, "B1", "A1")
    expect(s.cells!.get("0,0")!.formula).toContain("#REF!")
  },
)

it("pastes validation, formatting and sparkline formulas with the source", () => {
  const s = fixture()
  s.dataValidations = [{ type: "custom", range: "A1:A2", formula1: "B1" }]
  s.conditionalRules = [{ type: "expression", priority: 1, range: "A1:A2", formula: ["C1"] }]
  s.sparklines = [{ location: "A1", dataRange: "S!B1:D1" }]
  copyRange(s, "A1:A2", "B3")
  expect(s.dataValidations[1]).toMatchObject({ range: "B3:B4", formula1: "C3" })
  expect(s.conditionalRules[1]).toMatchObject({ range: "B3:B4", formula: ["D3"] })
  expect(s.sparklines[1]).toEqual({ location: "B3", dataRange: "S!C3:E3" })
})

it("retains a shared follower's calculation after deleting its master or copying the follower alone", () => {
  const s = fixture("A1+$C$3")
  Object.assign(s.cells!.get("0,1")!, {
    formulaType: "shared",
    formulaSharedIndex: 1,
    formulaRef: "B1:B2",
  })
  s.cells!.set("1,1", {
    type: "formula",
    value: 1,
    formula: "",
    formulaType: "shared",
    formulaSharedIndex: 1,
  })
  copyRange(s, "B2", "D3")
  expect(s.cells!.get("2,3")!.formula).toBe("C3+$C$3")
  deleteRows(s, 0, 1)
  expect(s.cells!.get("0,1")!.formula).toBe("A1+$C$2")
  expect(s.cells!.get("0,1")!.formulaSharedIndex).toBeUndefined()
})

it("preserves sparse representation for insertion, search and replacement", () => {
  const s: Sheet = {
    name: "Sparse",
    rows: [],
    cells: new Map([["999999,42", { type: "string", value: "xy" }]]),
  }
  insertRows(s, 0, 1)
  expect(s.rows).toEqual([])
  expect(findCells(s, /y/)).toEqual([{ row: 1000000, col: 42, value: "xy" }])
  expect(replaceCells(s, "xy", "z")).toBe(1)
  expect(s.cells!.get("1000000,42")!.value).toBe("z")
})

it("tracks the active tab and invalidates references when a tab is removed", () => {
  const s = fixture(),
    other = fixture("S!A1+A2")
  other.name = "Other"
  const wb: Workbook = {
    sheets: [s, other],
    activeSheet: 1,
    namedRanges: [
      { name: "local", scope: "S", range: "A1" },
      { name: "global", range: "S!A2" },
    ],
  }
  moveSheet(wb, 0, 1)
  expect(wb.activeSheet).toBe(0)
  removeSheet(wb, 1)
  expect(other.cells!.get("0,1")!.formula).toBe("#REF!+A2")
  expect(wb.namedRanges).toEqual([{ name: "global", range: "#REF!" }])
})

it("redirects explicit self references in clones only", () => {
  const s = fixture("S!A2+Data!A3")
  const copy = cloneSheet(s, "New Sheet")
  expect(copy.cells!.get("0,1")!.formula).toBe("'New Sheet'!A2+Data!A3")
  expect(s.cells!.get("0,1")!.formula).toBe("S!A2+Data!A3")
})

it("updates scoped names, pivot sources and qualified references on other sheets with a workbook", () => {
  const s = fixture(),
    other = fixture("A2+S!A2")
  other.name = "Other"
  const wb: Workbook = {
    sheets: [s, other],
    namedRanges: [
      { name: "global", range: "S!$A$1:$A$3" },
      { name: "local", scope: "S", range: "B2", baseCell: "S!$A$2" },
      { name: "foreign", scope: "Other", range: "A2" },
    ],
    pivotCaches: [{ cacheId: 0, fieldNames: [], sourceSheet: "S", sourceRef: "A1:B3" }],
  }
  insertRows(s, 1, 1, wb)
  expect(wb.namedRanges!.map((n) => n.range)).toEqual(["S!$A$1:$A$4", "B3", "A2"])
  expect(wb.namedRanges![1].baseCell).toBe("S!$A$3")
  expect(wb.pivotCaches![0].sourceRef).toBe("A1:B4")
  expect(other.cells!.get("0,1")!.formula).toBe("A2+S!A3")
  deleteColumns(s, 0, 2, wb)
  expect(wb.pivotCaches![0].sourceRef).toBe("#REF!")
  expect(other.cells!.get("0,1")!.formula).toBe("A2+#REF!")
})

it("copies part of a validation and preserves the uncovered destination", () => {
  const s = fixture()
  s.dataValidations = [
    { type: "custom", range: "A1:A4", formula1: "B1" },
    { type: "whole", range: "D1:D5", formula1: "0" },
  ]
  copyRange(s, "A2:A3", "D2")
  expect(s.dataValidations).toEqual([
    { type: "custom", range: "A1:A4", formula1: "B1" },
    { type: "whole", range: "D1:D1 D4:D5", formula1: "0" },
    { type: "custom", range: "D2:D3", formula1: "E2" },
  ])
})

it("copies a shared group without editing source formulas and protects followers when a paste overwrites the master", () => {
  const s = fixture("A1")
  const master = s.cells!.get("0,1")!
  Object.assign(master, { formulaType: "shared", formulaSharedIndex: 5, formulaRef: "B1:B2" })
  s.cells!.set("1,1", {
    type: "formula",
    value: 1,
    formula: "",
    formulaType: "shared",
    formulaSharedIndex: 5,
  })
  copyRange(s, "B1:B2", "C1")
  expect(master.formulaType).toBe("shared")
  expect(s.cells!.get("1,2")!.formula).toBe("B2")
  copyRange(s, "A1", "B1")
  expect(s.cells!.get("1,1")!.formula).toBe("A2")
})

it("sorts sparse values and carries empty sort keys and row metadata without allocating rows", () => {
  const s: Sheet = {
    name: "S",
    rows: [],
    cells: new Map<string, Cell>([
      ["999999,0", { type: "number", value: 1 }],
      ["3,1", { type: "string", value: "no key" }],
      ["0,0", { type: "number", value: 2 }],
    ]),
    rowDefs: new Map([[999999, { height: 12 }]]),
  }
  sortRows(s, 0)
  expect(s.rows).toEqual([])
  expect(s.cells!.get("0,0")!.value).toBe(1)
  expect(s.cells!.get("1,0")!.value).toBe(2)
  expect(s.cells!.get("4,1")!.value).toBe("no key")
  expect(s.rowDefs!.get(0)!.height).toBe(12)
})

it("does not collapse a range when rows are moved immediately after themselves", () => {
  const s = fixture("SUM(A1:A2)")
  moveRows(s, 0, 1, 1)
  expect(s.cells!.get("0,1")!.formula).toBe("SUM(A1:A2)")
})

it("keeps off-sheet, structured and external references intact while moving local references", () => {
  const s = fixture("SUM([Book.xlsx]S!A1:A2,T[[#Headers],[B2]],'Other'!A1:B2,S!A1:S!A2,A1)")
  insertRows(s, 0, 1)
  expect(s.cells!.get("1,1")!.formula).toBe(
    "SUM([Book.xlsx]S!A1:A2,T[[#Headers],[B2]],'Other'!A1:B2,S!A2:S!A3,A2)",
  )
})

it("keeps compact column formatting on the inserted part of a range with explicit overrides", () => {
  const s = fixture()
  s.columns = [{ width: 3 }]
  s.columnRanges = [{ start: 1, end: 8, width: 24 }]
  insertColumns(s, 3, 1)
  expect(s.columns[3].width).toBe(24)
  expect(s.columnRanges[0].end).toBe(9)
})

it("moves internal destinations stored directly in a sheet-qualified target", () => {
  const s = fixture()
  const c = s.cells!.get("0,1")!
  c.hyperlink = { target: "S!A2" }
  insertRows(s, 0, 1)
  expect(c.hyperlink.target).toBe("S!A3")
})

it("moves a large block without a spread argument limit", () => {
  const s: Sheet = { name: "S", rows: [[1], [2]] }
  insertRows(s, 1, 150000)
  expect(s.rows[150001][0]).toBe(2)
  moveRows(s, 1, 150000, 0)
  expect(s.rows[150000][0]).toBe(1)
})

it("sorts rule formulas relative to the first cell of their surviving area", () => {
  const s = fixture()
  s.dataValidations = [
    { type: "custom", range: "A1:A3", formula1: "B1" },
    { type: "custom", range: "C1:D1", formula1: "B2+$A$1" },
  ]
  s.conditionalRules = [{ type: "expression", range: "C2:D2", priority: 1, formula: "B2+$B$2" }]
  sortRows(s, 0)
  expect(s.dataValidations).toEqual([
    { type: "custom", range: "A1:A3", formula1: "B1" },
    { type: "custom", range: "C3:D3", formula1: "B4+$A$1" },
  ])
  expect(s.conditionalRules[0]).toMatchObject({ range: "C1:D1", formula: "B1+$B$2" })
})

it("moves internal links to sorted rows, leaving cached values untouched", () => {
  const s = fixture()
  s.cells!.get("0,1")!.hyperlink = { target: "S!A2", location: "S!A2" }
  sortRows(s, 0)
  expect(s.cells!.get("2,1")).toMatchObject({
    value: 3,
    hyperlink: { target: "S!A1", location: "S!A1" },
  })
})

it("moves referenced ranges when cutting a block across their edge", () => {
  const s = fixture("SUM(A1:A2,A2:A3)")
  moveRows(s, 0, 1, 3)
  expect(s.cells!.get("2,1")!.formula).toBe("SUM(A1:A1,A1:A2)")
})

it("keeps single-row merges, group formulas and break points consistent after moving down and back", () => {
  const s = fixture()
  const c = s.cells!.get("0,1")!
  c.formulaType = "array"
  c.formulaRef = "B1:B2"
  s.rowBreaks = [0, 1]
  s.images = [
    {
      data: new Uint8Array(),
      type: "png",
      anchor: { from: { row: 1, col: 1 }, to: { row: 2, col: 3 } },
    },
  ]
  s.merges = [{ startRow: 2, endRow: 2, startCol: 1, endCol: 2 }]
  moveRows(s, 0, 2, 3)
  expect(c.formulaRef).toBe("B2:B3")
  expect(s.rowBreaks).toEqual([1, 2])
  expect(s.merges[0].startRow).toBe(0)
  expect(s.images[0].anchor).toEqual({ from: { row: 2, col: 1 }, to: { row: 3, col: 3 } })
  moveRows(s, 1, 2, 0)
  expect(c.formulaRef).toBe("B1:B2")
})

it("leaves a sheet and its dependents untouched when a late map key overflows", () => {
  const s = fixture()
  s.cells!.set("1048575,0", { value: 2, type: "number" })
  const book: Workbook = { sheets: [s], namedRanges: [{ name: "a", range: "S!A1" }] }
  const before = structuredClone(book)
  let threw = false
  try {
    insertRows(s, 0, 1, book)
  } catch {
    threw = true
  }
  expect(threw).toBe(true)
  expect(book).toEqual(before)
})

it("clips rule areas on all four sides of a paste and keeps the remaining formula origin", () => {
  const s = fixture()
  s.conditionalRules = [{ type: "expression", range: "A1:C3", priority: 1, formula: "D1" }]
  copyRange(s, "D1", "B2")
  expect(s.conditionalRules[0].range).toBe("A1:C1 A2:A2 C2:C2 A3:C3")
  copyRange(s, "D1:F1", "A1")
  expect(s.conditionalRules[0]).toMatchObject({ range: "A2:A2 C2:C2 A3:C3", formula: "D2" })
})

it("updates dependent charts, sparks and names when removing their source", () => {
  const s = fixture()
  const other: Sheet = {
    name: "Other",
    rows: [],
    sparklines: [{ location: "D1", dataRange: "S!A1:A3" }],
    charts: [
      {
        kinds: ["line"],
        seriesCount: 1,
        series: [{ kind: "line", index: 0, valuesRef: "S!A1:A3" }],
      },
    ],
  }
  const book: Workbook = {
    sheets: [s, other],
    namedRanges: [
      { name: "OtherData", range: "Other!A1" },
      { name: "Own", range: "S!A1" },
    ],
    pivotCaches: [
      { cacheId: 0, fieldNames: [], sourceType: "worksheet", sourceSheet: "S", sourceRef: "A1:B2" },
      { cacheId: 1, fieldNames: [], sourceType: "external", sourceRef: "S!A1" },
    ],
  }
  removeSheet(book, 0)
  expect(other.sparklines).toEqual([])
  expect(other.charts![0].series![0].valuesRef).toBe("#REF!")
  expect(book.namedRanges!.map((n) => n.range)).toEqual(["Other!A1", "#REF!"])
  expect(book.pivotCaches!.map((c) => c.sourceRef)).toEqual(["#REF!", "S!A1"])
})

it("saves the shifted filter, formatting, print settings and workbook references together", async () => {
  const book = await openXlsx(
    await writeXlsx({
      sheets: [
        {
          name: "Data",
          rows: [
            ["Key", "Qty", "Cost"],
            ["abc", 3, 6],
            ["def", 4, 9],
          ],
          columnRanges: [{ start: 1, end: 3, width: 15 }],
          dataValidations: [{ type: "custom", range: "B2:B3", formula1: "C2>0" }],
          conditionalRules: [{ type: "expression", range: "C2:C3", priority: 1, formula: "B2>0" }],
          autoFilter: { range: "A1:C3", columns: [{ colIndex: 1, filters: ["3"] }] },
          pageSetup: {
            printArea: "$A$1:$C$3",
            printTitlesRow: "$1:$1",
            printTitlesColumn: "$A:$B",
          },
          cells: new Map([
            ["1,0", { value: "abc", hyperlink: { target: "", location: "Data!C3" } }],
          ]),
        },
        {
          name: "Report",
          rows: [[9]],
          cells: new Map([["0,0", { formula: "SUM(Data!B2:B3)", value: 9 }]]),
        },
      ],
      namedRanges: [{ name: "Qty", range: "Data!$B$2:$B$3" }],
    }),
    { columnRanges: true },
  )
  const s = book.sheets[0]
  insertRows(s, 2, 2, book)
  insertColumns(s, 1, 1, book)
  deleteRows(s, 2, 1, book)
  const out = await readXlsx(await saveXlsx(book), { columnRanges: true })
  const data = out.sheets[0]
  expect(data.autoFilter?.columns?.[0].colIndex).toBe(2)
  expect(data.columnRanges?.at(-1)?.start).toBe(2)
  expect(data.cells?.get("1,0")?.hyperlink?.location).toBe("Data!D4")
  expect(data.conditionalRules?.[0].range).toBe("D2:D4")
  expect(data.dataValidations?.[0].range).toBe("C2:C4")
  expect(data.pageSetup?.printArea).toBe("$A$1:$D$4")
  expect(data.pageSetup?.printTitlesColumn).toBe("$A:$C")
  expect(out.namedRanges?.[0].range).toBe("Data!$C$2:$C$4")
  expect(out.sheets[1].cells?.get("0,0")?.formula).toBe("SUM(Data!C2:C4)")
})
