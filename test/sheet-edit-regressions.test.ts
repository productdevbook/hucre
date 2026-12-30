import { expect, it, vi } from "vitest"
import type { Sheet, Cell } from "../src/_types"
import { InvalidArgumentError } from "../src/errors"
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
  hideRows,
  groupRows,
  removeSheet,
  moveSheet,
} from "../src/sheet-ops"
import { buildNamedRanges } from "../src/xlsx/derived-ranges"
import { buildSeries } from "../src/xlsx/chart/series"

function sheet(formula = "A1", name = "S"): Sheet {
  return {
    name,
    rows: [[2], [1]],
    cells: new Map([["0,1", { type: "formula", formula, value: 0 }]]),
  }
}

function shared(formula: string, count = 1): Sheet {
  const s = sheet()
  const cells = new Map<string, Cell>()
  for (let i = 0; i < count; i++) {
    const row = i * 2
    const base = {
      type: "formula",
      value: 0,
      formulaType: "shared",
      formulaSharedIndex: i,
    } as const
    cells.set(row + ",1", { ...base, formula, formulaRef: `B${row + 1}:B${row + 2}` })
    cells.set(row + 1 + ",1", { ...base })
  }
  s.cells = cells
  return s
}

it.each(["dense", "sparse", "wide"])("indexes shared groups once per %s paste", (mode) => {
  const s = shared("A1", 64)
  if (mode !== "dense") s.rows = []
  const visits = vi.spyOn(s.cells!, Symbol.iterator)
  copyRange(s, mode === "wide" ? "D1:F127" : "A1:A127", "B1")
  expect(s.cells!.get("127,1")!.formula).toBe("A2")
  expect(visits.mock.calls.length).toBeLessThanOrEqual(4)
})

it("reads compact definitions once when materializing columns", () => {
  const s = sheet()
  let reads = 0
  s.columnRanges = Array.from({ length: 200 }, (_, i) => ({
    get start() {
      reads++
      return i
    },
    end: i,
    width: i + 1,
  })).reverse()
  hideColumns(s, 199, 1)
  expect(s.columns!.map((c) => c.width)).toEqual(Array.from({ length: 200 }, (_, i) => i + 1))
  expect(reads).toBeLessThan(2000)
})

it.each(["[", "'", '"'])("leaves an unterminated %s opaque", (mark) => {
  const f = mark.repeat(10001) + "A1+B2"
  const s = sheet(f)
  insertRows(s, 0, 1)
  expect(s.cells!.get("1,1")!.formula?.endsWith("A1+B2")).toBe(true)
})

it("handles long runs of punctuation and names", () => {
  for (const c of ["[", "'", '"', "A", "1", "$", ".", ":", "é", "𐐀"]) {
    const f = c.repeat(100000)
    const s = sheet(f)
    insertRows(s, 0, 1)
    expect(s.cells!.get("1,1")!.formula === f).toBe(true)
  }
}, 5000)

it("recognizes full Unicode names around cells, rows and columns", () => {
  const names = "años1+Rés10+A1é+A1?+\\A1+𐐀A1+ä2:4+2:4ß+èA:B+A:Bé"
  const s = sheet(names + "+Özet!A2+Özet!2:4+Özet!A:B+Ö.zet!A1", "Özet")
  insertRows(s, 0, 1)
  insertColumns(s, 0, 1)
  expect(s.cells!.get("1,2")!.formula).toBe(names + "+Özet!B3+Özet!3:5+Özet!B:C+Ö.zet!A1")
  const other = sheet("Özet!A2+Özet!2:4+zet!A2")
  const zet = sheet("", "zet")
  insertRows(zet, 0, 1, { sheets: [zet, other] })
  expect(other.cells!.get("0,1")!.formula).toBe("Özet!A2+Özet!2:4+zet!A3")
})

it("keeps both ends of 3-D references and external ranges opaque", () => {
  const f =
    "SUM(Sheet1:Sheet3!A2,A1:Sheet3!B2:C3,'One A':Sheet3!2:3,'One A:Sheet3'!A:A,[Book]Sheet3!A1:B2,'[Book]Sheet3'!A1)"
  const s = sheet(f, "Sheet3")
  insertRows(s, 0, 1)
  expect(s.cells!.get("1,1")!.formula).toBe(f)
  copyRange(s, "B2", "C3")
  expect(s.cells!.get("2,2")!.formula).toBe(f)
  expect(cloneSheet(s, "Other").cells!.get("1,1")!.formula).toBe(f)
})

it.each(["A1", "xfd1048576", "R1C1", "RC", "R", "c", "r1c", "True", "FALSE", "1.2", "O'Brien"])(
  "quotes %s for self references, print names and charts",
  (name) => {
    const prefix = "'" + name.replaceAll("'", "''") + "'!"
    expect(cloneSheet(sheet("S!B2"), name).cells!.get("0,1")!.formula).toBe(prefix + "B2")
    expect(buildNamedRanges([{ name, rows: [], pageSetup: { printArea: "A1:B2" } }])[0].range).toBe(
      prefix + "A1:B2",
    )
    expect(buildSeries({ values: "A1:B2" }, 0, name, false, { chartType: "line" })).toContain(
      prefix + "A1:B2",
    )
  },
)

it.each([false, true])(
  "expands shared groups across a referenced insertion (dependent=%s)",
  (dependent) => {
    const s = shared(dependent ? "Data!A5" : "A5")
    const data = dependent ? sheet("", "Data") : s
    insertRows(data, 5, 1, dependent ? { sheets: [s, data] } : undefined)
    expect(s.cells!.get("1,1")!.formula).toBe(dependent ? "Data!A7" : "A7")
    expect(s.cells!.get("0,1")!.formulaType).toBeUndefined()
  },
)

it("expands a group whose member moves away from its master", () => {
  const s = shared("A5")
  insertRows(s, 1, 1)
  expect(s.cells!.get("2,1")!.formula).toBe("A7")
})

it("handles whole axes and absolute markers in multi-area rules", () => {
  const s = sheet()
  s.dataValidations = [{ type: "custom", range: "2:4 A:A $A:$B", formula1: "A1" }]
  s.conditionalRules = [{ type: "expression", range: "$2:$3", priority: 1 }]
  insertRows(s, 0, 1)
  insertColumns(s, 0, 1)
  expect(s.dataValidations[0].range).toBe("3:5 B:B $B:$C")
  expect(s.conditionalRules[0].range).toBe("$3:$4")
  deleteRows(s, 2, 3)
  deleteColumns(s, 1, 1)
  expect(s.dataValidations[0].range).toBe("$B:$B")
  expect(s.conditionalRules).toEqual([])
})

it("clips whole axes to the copied cells", () => {
  const s = sheet()
  s.dataValidations = [
    { type: "custom", range: "2:4", formula1: "A2" },
    { type: "whole", range: "$A:$B" },
  ]
  copyRange(s, "A2:B3", "D7")
  expect(s.dataValidations.map((r) => r.range)).toEqual(["2:4", "$A:$B", "D7:E8", "D7:E8"])
})

const invalid: Record<string, (s: Sheet) => void> = {
  negative: (s) => insertRows(s, -1, 1),
  fraction: (s) => insertColumns(s, 0.5, 1),
  count: (s) => deleteRows(s, 0, 0.5),
  nan: (s) => deleteColumns(s, NaN, 1),
  move: (s) => moveRows(s, 0, 1, 3),
  source: (s) => moveRows(s, 1, 2, 0),
  beyond: (s) => moveRows(s, 0, 1, 1048578),
  sort: (s) => sortRows(s, -1),
  hide: (s) => hideColumns(s, 0, 1.5),
  row: (s) => hideRows(s, -1, 1),
  group: (s) => groupRows(s, 0, 2.1),
  remove: (s) => removeSheet({ sheets: [s] }, -1),
  reorder: (s) => moveSheet({ sheets: [s] }, 0, 1.5),
}
it.each(Object.keys(invalid))("rejects invalid %s before mutation", (key) => {
  const s = sheet()
  const before = structuredClone(s)
  expect(() => invalid[key](s)).toThrow(InvalidArgumentError)
  expect(s).toEqual(before)
})

it.each(["insert", "sort", "copy"])(
  "leaves every field intact if a later rule is invalid (%s)",
  (operation) => {
    const s = shared("A2")
    s.dataValidations = [{ type: "custom", range: "A1:A2" }]
    s.conditionalRules = [{ type: "expression", range: "XFE1:XFE2", priority: 1 }]
    const before = structuredClone(s)
    expect(() => {
      if (operation === "copy") copyRange(s, "A1", "B1")
      else if (operation === "sort") sortRows(s, 0)
      else insertRows(s, 0, 1)
    }).toThrow(InvalidArgumentError)
    expect(s).toEqual(before)
  },
)

it("handles Unicode names in shared formula utilities", async () => {
  const { replaceA1Ranges, replaceA1Refs } = await import("../src/cell-utils")
  const text = "ÅA1+A1ü+Özet!A2"
  expect(replaceA1Ranges(text, (m) => m.sheet1 + "!B2")).toBe("ÅA1+A1ü+Özet!B2")
  expect(replaceA1Refs(text, () => "B2")).toBe("ÅA1+A1ü+Özet!B2")
})

it("does not partially update other sheets when a dependent formula cannot be rewritten", () => {
  const s = sheet()
  const other = sheet("S!A1", "Other")
  Object.freeze(other.cells!.get("0,1"))
  const book = { sheets: [s, other] }
  const before = structuredClone(book)
  expect(() => insertRows(s, 0, 1, book)).toThrow()
  expect(book).toEqual(before)
})

it.each(["insert", "delete", "move"])("rejects negative %s counts", (kind) => {
  const s = sheet()
  const before = structuredClone(s)
  expect(() => {
    if (kind === "insert") insertColumns(s, 0, -1)
    else if (kind === "delete") deleteRows(s, 0, -1)
    else moveRows(s, 1, -1, 0)
  }).toThrow(InvalidArgumentError)
  expect(s).toEqual(before)
})

it("treats Unicode case folds as names, never ASCII columns", () => {
  const s = sheet("K1+ſ2+K:K+A1")
  insertRows(s, 0, 1)
  insertColumns(s, 0, 1)
  expect(s.cells!.get("1,2")!.formula).toBe("K1+ſ2+K:K+B2")
})

it.each([false, true])("leaves an unclonable paste unchanged (sparse=%s)", (sparse) => {
  const s = sheet()
  if (sparse) s.rows = []
  s.cells!.set("0,0", { type: "number", value: 1 })
  s.cells!.get("0,1")!.comment = new Proxy({ text: "test" }, {})
  const before = JSON.stringify([s, [...s.cells!]])
  expect(() => copyRange(s, "A1:B1", "A2")).toThrow()
  expect(JSON.stringify([s, [...s.cells!]])).toBe(before)
})

it("validates all rows before shifting any column", () => {
  const s = sheet()
  Object.freeze(s.rows[1])
  const before = structuredClone(s)
  expect(() => insertColumns(s, 0, 1)).toThrow()
  expect(s).toEqual(before)
})

it("preserves cells on a failed paste into a shared group", () => {
  const s = shared("A1")
  Object.freeze(s.cells!.get("1,1"))
  const before = structuredClone(s)
  expect(() => copyRange(s, "A1", "B1")).toThrow()
  expect(s).toEqual(before)
})

it("keeps qualified defined names intact", () => {
  const s = sheet("S1!Budget+S1!años1+A1")
  insertRows(s, 0, 1)
  expect(s.cells!.get("1,1")!.formula).toBe("S1!Budget+S1!años1+A2")
})

it("validates a non-writable formula before updating the sheet", () => {
  const s = sheet()
  Object.defineProperty(s.cells!.get("0,1")!, "formula", { writable: false })
  const before = structuredClone(s)
  expect(() => insertRows(s, 0, 1)).toThrow()
  expect(s).toEqual(before)
})

it("leaves an immutable tab list and all references intact", () => {
  const s = sheet(),
    other = sheet("S!B2", "Other")
  const book = { sheets: [s, other] }
  Object.freeze(book.sheets)
  const before = structuredClone(book)
  expect(() => removeSheet(book, 0)).toThrow()
  expect(book).toEqual(before)
})

it("does not partially hide columns if a later definition is immutable", () => {
  const s = sheet()
  s.columns = [{}, Object.freeze({ width: 33 })]
  const before = structuredClone(s)
  expect(() => hideColumns(s, 0, 3)).toThrow()
  expect(s).toEqual(before)
})

it("does not partially move the grid when a sheet field is read-only", () => {
  const s = sheet()
  Object.defineProperty(s, "cells", { writable: false })
  const before = structuredClone(s)
  expect(() => insertRows(s, 0, 1)).toThrow()
  expect(s).toEqual(before)
})

it("validates an immutable array span before changing a formula", () => {
  const s = sheet()
  const cell = s.cells!.get("0,1")!
  cell.formulaType = "array"
  Object.defineProperty(cell, "formulaRef", { value: "B1:B2", writable: false, enumerable: true })
  const before = structuredClone(s)
  expect(() => insertRows(s, 0, 1)).toThrow()
  expect(s).toEqual(before)
})

it("moves rows that only have detailed cells or formats", () => {
  const sparse = (): Sheet => ({
    name: "S",
    rows: [["header"]],
    cells: new Map([
      ["5,0", { value: "x", type: "string" }],
      ["6,0", { value: null, type: "formula", formula: "A6" }],
    ]),
    rowDefs: new Map([[8, { height: 30 }]]),
  })
  const up = sparse()
  moveRows(up, 5, 1, 0)
  expect(up.rows).toEqual([[], ["header"]])
  expect([...up.cells!.keys()]).toEqual(["0,0", "6,0"])
  expect(up.cells!.get("6,0")!.formula).toBe("A1")

  const down = sparse()
  moveRows(down, 0, 1, 4)
  expect(down.rows).toEqual([[], [], [], ["header"]])

  const format = sparse()
  moveRows(format, 8, 1, 2)
  expect(format.rows).toEqual([["header"]])
  expect([...format.rowDefs!.keys()]).toEqual([2])
  expect(() => moveRows(sparse(), 9, 1, 0)).toThrow(InvalidArgumentError)
})
