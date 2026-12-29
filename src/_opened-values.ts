// ── Values a cells entry had when openXlsx read it ───────────────────
//
// With styles read, a styled cell has a `cells` entry carrying a copy of
// its value, and the writer lets `cells` win over `rows`. `saveXlsx`
// needs to know which of the two the caller edited, so `openXlsx` records
// both values per entry here, and `copyRange` and `cloneSheet` carry a
// record to the copies they make. Keyed by the entry object, so
// an entry the caller builds has no record and keeps the writer's rule.

import type { Cell, CellValue } from "./_types"

type Opened = [row: CellValue | undefined, cell: CellValue]

// Most cells mirror their row exactly. Keep one snapshot in that case,
// including just one copy of a mutable Date. A sparse sheet may have an
// absent row value, so it still needs a pair.
const opened = new WeakMap<Cell, CellValue | Opened>()

/** A `Date` is mutable, so the record keeps a copy rather than the object. */
function snapshot<T extends CellValue | undefined>(value: T): T {
  return (value instanceof Date ? new Date(value.getTime()) : value) as T
}

export function recordOpenedValues(cell: Cell, rowValue: CellValue | undefined): void {
  const value = snapshot(cell.value)
  opened.set(cell, sameValue(rowValue, cell.value) ? value : [snapshot(rowValue), value])
}

export function rowValueAt(rows: CellValue[][], key: string): CellValue | undefined {
  const comma = key.indexOf(",")
  return rows[Number(key.slice(0, comma))]?.[Number(key.slice(comma + 1))]
}

export function sameValue(a: CellValue | undefined, b: CellValue | undefined): boolean {
  if (a instanceof Date && b instanceof Date) return a.getTime() === b.getTime()
  return Object.is(a, b)
}

export function openedValues(cell: Cell): Readonly<Opened> | undefined {
  const record = opened.get(cell)
  if (record === undefined || Array.isArray(record)) return record
  return [record, record]
}

/**
 * Give a copy the record that makes it save as its source would. An
 * untouched entry keeps its record, so a pending row edit still wins. An
 * entry edited together with its row — `replaceCells` writes both —
 * starts a fresh record from the current values. An entry edited alone
 * needs its original record to distinguish a clear or stale rich text.
 */
export function carryOpenedValues(from: Cell, fromRowValue: CellValue | undefined, to: Cell): void {
  const record = opened.get(from)
  if (record === undefined) return
  const original = Array.isArray(record) ? record[1] : record
  if (sameValue(from.value, original) || !sameValue(fromRowValue, from.value)) {
    opened.set(to, record)
    return
  }
  // The new baseline must not make old runs look like a subsequent edit.
  if (to.richText?.map((run) => run.text).join("") === original) delete to.richText
  opened.set(to, snapshot(from.value))
}
