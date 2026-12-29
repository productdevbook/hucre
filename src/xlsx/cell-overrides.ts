import type { Cell, WriteSheet } from "../_types"
import { validateColumnIndex, validateRowIndex } from "../_validate"
import { InvalidArgumentError } from "../errors"

interface OverrideRow {
  index: number
  edits: Array<{ col: number; cell: Partial<Cell> }>
}

/** A worksheet normally arrives in file order. Verify that before emitting
 * any rows, since a late edit can append an earlier row to the map. */
function ordered(cells: NonNullable<WriteSheet["cells"]>): boolean {
  let last = -1
  for (const key of cells.keys()) {
    const row = parseInt(key, 10)
    if (row < last) return false
    last = row
  }
  return true
}

/** Use one row of extra storage for ordered workbooks. A caller-built
 * map can interleave rows; only then do we need a second index. */
export function* overrideRows(cells: WriteSheet["cells"]): Generator<OverrideRow, undefined> {
  if (!cells?.size) return
  const byRow = ordered(cells) ? undefined : new Map<number, OverrideRow>()
  let current: OverrideRow | undefined
  for (const [key, cell] of cells) {
    // parseInt alone silently maps "1.5,2" to C2.
    if (!/^\d+,\d+$/.test(key))
      throw new InvalidArgumentError(`Invalid cell key "${key}", expected row,col`)
    const comma = key.indexOf(",")
    const index = Number(key.slice(0, comma))
    const col = Number(key.slice(comma + 1))
    validateRowIndex(index)
    validateColumnIndex(col)
    if (current?.index !== index) {
      if (current && !byRow) yield current
      current = byRow?.get(index) ?? { index, edits: [] }
      byRow?.set(index, current)
    }
    current.edits.push({ col, cell })
  }
  if (byRow) yield* [...byRow.values()].sort((a, b) => a.index - b.index)
  else if (current) yield current
}
