// ── Values a cells entry had when a reader returned it ───────────────────
//
// A cell with a style, link, comment, formula or runs has a `cells` entry
// carrying a copy of its value, and the writers let `cells` win over `rows`. They need to know
// which of the two the caller edited, so `openXlsx`, `readXlsx` and
// `readOds` record both values per entry here, and `copyRange` and
// `cloneSheet` carry a record to the copies they make. Keyed by the entry
// object, so an entry the caller builds has no record and keeps the
// writer's rule.

import type { Cell, CellValue, Sheet } from "./_types"

/** `display` is kept only when a link shows something else than the value. */
type Opened = [row: CellValue | undefined, cell: CellValue, display?: string]

// Most cells mirror their row exactly. Keep one snapshot in that case,
// including just one copy of a mutable Date. A sparse sheet may have an
// absent row value, so it still needs a pair.
// A private field, stamped onto the reader's own object: invisible to callers
// like a WeakMap entry, at a fraction of the memory over a large sheet.
class Existing {
  constructor(target: object) {
    return target
  }
}

class Stamp extends Existing {
  #record: CellValue | Opened

  private constructor(cell: Cell, record: CellValue | Opened) {
    super(cell)
    this.#record = record
  }

  static set(cell: Cell, record: CellValue | Opened): void {
    if (#record in cell) (cell as unknown as Stamp).#record = record
    else new Stamp(cell, record)
  }

  static get(cell: object): CellValue | Opened | undefined {
    return #record in cell ? (cell as Stamp).#record : undefined
  }
}

/** A `Date` is mutable, so the record keeps a copy rather than the object. */
function snapshot<T extends CellValue | undefined>(value: T): T {
  return (value instanceof Date ? new Date(value.getTime()) : value) as T
}

export function recordOpenedValues(cell: Cell, rowValue: CellValue | undefined): void {
  const value = snapshot(cell.value)
  const display = cell.hyperlink?.display
  if (display !== undefined && display !== cell.value) {
    Stamp.set(cell, [snapshot(rowValue), value, display])
  } else {
    Stamp.set(cell, sameValue(rowValue, cell.value) ? value : [snapshot(rowValue), value])
  }
}

export function recordOpenedSheets(sheets: Sheet[]): void {
  for (const sheet of sheets) {
    if (!sheet.cells) continue
    let lastDate: Cell | undefined
    for (const [key, cell] of sheet.cells) {
      const row = rowValueAt(sheet.rows, key)
      if (cell.value instanceof Date && !cell.hyperlink && sameValue(row, cell.value)) {
        // Only the detached edit baseline can be shared across equal dates.
        if (lastDate && sameValue(lastDate.value, cell.value)) {
          Stamp.set(cell, Stamp.get(lastDate)!)
          continue
        }
        lastDate = cell
      }
      recordOpenedValues(cell, row)
    }
  }
}

export function rowValueAt(rows: CellValue[][], key: string): CellValue | undefined {
  const comma = key.indexOf(",")
  return rows[Number(key.slice(0, comma))]?.[Number(key.slice(comma + 1))]
}

export function sameValue(a: CellValue | undefined, b: CellValue | undefined): boolean {
  if (a instanceof Date && b instanceof Date) return a.getTime() === b.getTime()
  return Object.is(a, b)
}

/**
 * The cells entry to write over `row`: the entry itself, unless only the
 * row value was edited since the read. A display text that repeated the old
 * value would hide the new one, so it goes too, as do rich text runs. A
 * formula keeps its value: the row holds only the cached result.
 */
export function reconcileRowEdit(cell: Partial<Cell>, row: CellValue | undefined): Partial<Cell> {
  const rich = cell.richText?.length
  if (cell.formula !== undefined && !rich) return cell
  // Nothing was edited apart from the row, and the row says the same.
  if (!rich && !cell.hyperlink && row === cell.value) return cell
  const at = openedValues(cell as Cell)
  if (!at) return cell
  const [openedRow, opened, display = opened] = at
  let value = cell.value as CellValue
  const untouched = cell.formula === undefined && sameValue(value, opened)
  if (untouched && row !== undefined && !sameValue(row, openedRow)) value = row
  // A formula set over rich text replaces the runs even with the same result.
  const changed = !sameValue(value, opened)
  if (!changed && !(cell.formula !== undefined && rich)) return cell

  const next = { ...cell, value }
  if (next.richText?.map((run) => run.text).join("") === opened) delete next.richText
  if (changed) dropStaleDisplay(next, display)
  return next
}

function dropStaleDisplay(cell: Partial<Cell>, old: CellValue): void {
  if (cell.hyperlink?.display !== undefined && cell.hyperlink.display === old) {
    cell.hyperlink = { ...cell.hyperlink, display: undefined }
  }
}

export function openedValues(cell: Cell): Readonly<Opened> | undefined {
  const record = Stamp.get(cell)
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
  const record = Stamp.get(from)
  if (record === undefined) return
  const original = Array.isArray(record) ? record[1] : record
  if (sameValue(from.value, original) || !sameValue(fromRowValue, from.value)) {
    Stamp.set(to, record)
    return
  }
  // The new baseline must not make old runs look like a subsequent edit.
  dropStaleDisplay(to, (Array.isArray(record) ? record[2] : undefined) ?? original)
  if (to.richText?.map((run) => run.text).join("") === original) delete to.richText
  Stamp.set(to, snapshot(from.value))
}
