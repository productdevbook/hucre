// ── Values a cells entry had when openXlsx read it ───────────────────
//
// With styles read, a styled cell has a `cells` entry carrying a copy of
// its value, and the writer lets `cells` win over `rows`. `saveXlsx`
// needs to know which of the two the caller edited, so `openXlsx` records
// both values per entry here, and `cloneCell` carries the record to the
// copies `copyRange` and `cloneSheet` make. Keyed by the entry object, so
// an entry the caller builds has no record and keeps the writer's rule.

import type { Cell, CellValue } from "./_types"

type Opened = readonly [row: CellValue | undefined, cell: CellValue]

const opened = new WeakMap<Cell, Opened>()

/** A `Date` is mutable, so the record keeps a copy rather than the object. */
function snapshot<T extends CellValue | undefined>(value: T): T {
  return (value instanceof Date ? new Date(value.getTime()) : value) as T
}

export function recordOpenedValues(cell: Cell, rowValue: CellValue | undefined): void {
  opened.set(cell, [snapshot(rowValue), snapshot(cell.value)])
}

export function openedValues(cell: Cell): Opened | undefined {
  return opened.get(cell)
}

export function carryOpenedValues(from: Cell, to: Cell): void {
  const record = opened.get(from)
  if (record) opened.set(to, record)
}
