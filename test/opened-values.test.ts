import { expect, it } from "vitest"
import { carryOpenedValues, openedValues, recordOpenedValues } from "../src/_opened-values"
import type { Cell, CellValue } from "../src/_types"

function cell(value: CellValue): Cell {
  return { type: "empty", value }
}

it("keeps a single detached snapshot of an equivalent date in both views", () => {
  const row = new Date(123)
  const entry = cell(new Date(123))
  recordOpenedValues(entry, row)
  row.setTime(456)
  ;(entry.value as Date).setTime(789)
  const [beforeRow, beforeCell] = openedValues(entry)!
  expect(beforeRow).toEqual(new Date(123))
  expect(beforeCell).toBe(beforeRow)
})

it("preserves falsy values when carrying the original state to a copy", () => {
  for (const value of [null, false, 0, ""]) {
    const source = cell(value)
    const copy = cell(value)
    recordOpenedValues(source, value)
    carryOpenedValues(source, value, copy)
    expect(openedValues(copy)).toEqual([value, value])
  }
})

it("keeps distinct row and cell snapshots for sparse or divergent edits", () => {
  const source = cell(new Date(100))
  recordOpenedValues(source, undefined)
  const copy = cell(source.value)
  carryOpenedValues(source, undefined, copy)
  expect(openedValues(copy)).toEqual([undefined, new Date(100)])
  expect(openedValues(cell(null))).toBeUndefined()
})
