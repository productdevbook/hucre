// ── Values a cells entry had when openXlsx read it ───────────────────
//
// With styles read, a styled cell has a `cells` entry carrying a copy of
// its value, and the writer lets `cells` win over `rows`. `saveXlsx`
// needs to know which of the two the caller edited, so `openXlsx` records
// both values per entry here, and `copyRange` and `cloneSheet` carry a
// record to the copies they make. Keyed by the entry object, so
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

export function rowValueAt(rows: CellValue[][], key: string): CellValue | undefined {
  const comma = key.indexOf(",")
  return rows[Number(key.slice(0, comma))]?.[Number(key.slice(comma + 1))]
}

export function sameValue(a: CellValue | undefined, b: CellValue | undefined): boolean {
  if (a instanceof Date && b instanceof Date) return a.getTime() === b.getTime()
  return Object.is(a, b)
}

export function openedValues(cell: Cell): Opened | undefined {
  return opened.get(cell)
}

/**
 * Give a copy the record that makes it save as its source would. An
 * untouched entry keeps its record, so a pending row edit still wins. An
 * entry edited together with its row — `replaceCells` writes both —
 * starts a fresh record from the current values. An entry edited alone
 * gets none, so it wins over its row as the source's would.
 */
export function carryOpenedValues(from: Cell, fromRowValue: CellValue | undefined, to: Cell): void {
  const record = opened.get(from)
  if (!record) return
  if (sameValue(from.value, record[1])) opened.set(to, record)
  else if (sameValue(fromRowValue, from.value))
    opened.set(to, [snapshot(fromRowValue), snapshot(from.value)])
}
