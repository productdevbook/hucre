import { expect, it } from "vitest"
import type { Cell, Sheet } from "../src/_types"
import { cloneSheet, copyRange } from "../src/sheet-ops"

function original(): Sheet {
  const day = new Date(Date.UTC(2024, 0, 3))
  const cache = new Date(Date.UTC(2024, 0, 4))
  const cells = new Map<string, Cell>([
    ["0,1", { type: "date", value: day }],
    ["0,2", { type: "formula", value: cache, formula: "B1+1", formulaResult: cache }],
  ])
  return { name: "Original", rows: [[new Date(Date.UTC(2024, 0, 2)), day, cache]], cells }
}

it.each(["clone", "range"])("%s isolates dates in the grid, entries and formula caches", (mode) => {
  const source = original()
  if (mode === "range") copyRange(source, "A1:C1", "A2")
  const target = mode === "clone" ? cloneSheet(source, "Copy") : source
  const row = mode === "clone" ? 0 : 1
  const day = target.cells!.get(`${row},1`)!
  const formula = target.cells!.get(`${row},2`)!
  ;(target.rows[row][0] as Date).setUTCFullYear(2030)
  ;(day.value as Date).setUTCFullYear(2031)
  ;(formula.formulaResult as Date).setUTCFullYear(2032)
  expect(source.rows[0]).toEqual(original().rows[0])
  expect(source.cells!.get("0,1")).toEqual(original().cells!.get("0,1"))
  expect(source.cells!.get("0,2")).toEqual(original().cells!.get("0,2"))
  // Preserve the reader's aliases within the copied cell.
  expect(target.rows[row][1]).toBe(day.value)
  expect(target.rows[row][2]).toBe(formula.value)
  expect(formula.value).toBe(formula.formulaResult)
})

it("keeps a cache edited independently of the grid separate in a clone", () => {
  const source = original()
  const cell = source.cells!.get("0,2")!
  cell.formulaResult = new Date(Date.UTC(2025, 0, 4))
  const copy = cloneSheet(source, "Copy")
  const cache = copy.cells!.get("0,2")!.formulaResult as Date
  expect(cache).toEqual(cell.formulaResult)
  cache.setUTCFullYear(2032)
  expect(cell.formulaResult).toEqual(new Date(Date.UTC(2025, 0, 4)))
  expect(copy.rows[0][2]).toEqual(new Date(Date.UTC(2024, 0, 4)))
})

it("isolates sparse date entries when there is no corresponding row", () => {
  const source = original()
  source.rows = []
  const copy = cloneSheet(source, "Copy")
  ;(copy.cells!.get("0,1")!.value as Date).setUTCFullYear(2031)
  expect(source.cells!.get("0,1")!.value).toEqual(new Date(Date.UTC(2024, 0, 3)))
})

it("keeps a copied row and formula cache linked when the entry has a separate value", () => {
  const source = original()
  source.cells!.get("0,2")!.value = null
  copyRange(source, "C1", "C2")
  const cell = source.cells!.get("1,2")!
  expect(cell.value).toBeNull()
  expect(cell.formulaResult).toBe(source.rows[1][2])
  expect(cell.formulaResult).not.toBe(source.rows[0][2])
})
