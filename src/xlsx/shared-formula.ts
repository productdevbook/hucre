// ── Shared-Formula Followers ─────────────────────────────────────────
//
// A formula that was filled down or across is stored once, as a group:
// the first cell (the master) carries the formula text, the `si` index
// and the group's range in `ref`; every other cell of the range (the
// followers) carries only `<f t="shared" si="N"/>`. The follower's
// formula is real — Excel displays it translated to the follower's
// position — but the file stores no text for it, so the reader keeps
// `formula: ""` (#644 kept the follower itself; the text was never there
// to keep).
//
// The text is derivable without a formula engine: the master's formula
// is stored relative to the master cell, so a follower's formula is the
// master's with every relative reference shifted by the distance
// between the two cells. `resolveSharedFormula` does that translation
// and nothing else. It deliberately does not change the model: the
// writer emits a follower as a text-less `<f t="shared" si/>`, so a
// reader that filled the text in would make every read→write round
// trip emit followers carrying text Excel never wrote.
//
// The return is the follower's formula text, or `undefined` — never a
// guess — when the pairing cannot be established: no master carries the
// follower's `si` on the sheet, more than one does (a hostile file), the
// follower lies outside the master's `ref`, or the translation leaves
// the sheet (Excel has no such cell). Those are the corrupt-group
// shapes, and the `undefined` is how a consumer tells one from a healthy
// follower.

import type { Cell, Sheet } from "../_types"
import { colToLetter, isInRange, letterToCol, parseRange, replaceA1Refs } from "../cell-utils"

/** One A1 reference as matched inside a formula: `$A$1`, `B$2`, `C3`. */
const REF_PARTS = /^(\$?)([A-Z]{1,3})(\$?)([0-9]+)$/

/** The sheet is 1048576 rows by 16384 columns; a ref outside it is not a ref. */
const MAX_ROW = 1_048_575
const MAX_COL = 16_383

/**
 * Shift one A1 reference by a cell distance. Absolute (`$`) parts stay
 * where they were; a shift that leaves the sheet returns `undefined`,
 * because the group the file describes cannot exist.
 */
function shiftRef(ref: string, rowDelta: number, colDelta: number): string | undefined {
  const parts = REF_PARTS.exec(ref)
  if (!parts) return undefined
  const [, colAbs, colLetters, rowAbs, rowDigits] = parts
  const col = letterToCol(colLetters!)
  const row = Number(rowDigits) - 1
  const nextCol = colAbs ? col : col + colDelta
  const nextRow = rowAbs ? row : row + rowDelta
  if (nextCol < 0 || nextCol > MAX_COL || nextRow < 0 || nextRow > MAX_ROW) return undefined
  return `${colAbs}${colToLetter(nextCol)}${rowAbs}${nextRow + 1}`
}

/**
 * The formula text a spreadsheet shows for a shared-formula follower —
 * its master's formula translated to the follower's position — without
 * evaluating anything.
 *
 * `row` and `col` are 0-based, the same coordinates `parseCellRef`
 * returns and the `Sheet.cells` map is keyed by. Returns `undefined`
 * for a cell that is not a text-less shared-formula follower, and for
 * a follower whose group cannot be established (see the file header):
 * `undefined` means "not resolvable", never "empty formula".
 */
export function resolveSharedFormula(sheet: Sheet, row: number, col: number): string | undefined {
  const cells = sheet.cells
  if (!cells) return undefined
  const cell = cells.get(`${row},${col}`)
  if (
    !cell ||
    cell.formulaType !== "shared" ||
    cell.formula !== "" ||
    cell.formulaSharedIndex === undefined
  ) {
    return undefined
  }

  // Pair by `si`. The index is per sheet in the file format, so the
  // master is looked for on the follower's own sheet only.
  let master: Cell | undefined
  let masterRow = 0
  let masterCol = 0
  for (const [key, candidate] of cells) {
    if (candidate.formulaType !== "shared" || !candidate.formula) continue
    if (candidate.formulaSharedIndex !== cell.formulaSharedIndex) continue
    if (master) return undefined // two masters for one si: not a group
    master = candidate
    const comma = key.indexOf(",")
    masterRow = Number(key.slice(0, comma))
    masterCol = Number(key.slice(comma + 1))
  }
  if (!master?.formula) return undefined

  // The master's `ref` is the group's own statement of its range. Excel
  // writes it on the master; a follower outside it means the file is
  // wrong about its own group, which is a corrupt-group shape.
  if (master.formulaRef) {
    const range = parseRange(master.formulaRef)
    if (!isInRange(row, col, range)) return undefined
  }

  // Relative references shift by the distance between the cells;
  // absolute ones stay. `replaceA1Refs` leaves string literals, function
  // names (LOG10, ATAN2) and embedded identifiers alone, and a reference
  // whose shift leaves the sheet fails the whole translation rather
  // than emitting a ref Excel cannot have.
  const rowDelta = row - masterRow
  const colDelta = col - masterCol
  let offSheet = false
  const translated = replaceA1Refs(master.formula, (ref) => {
    const shifted = shiftRef(ref, rowDelta, colDelta)
    if (shifted === undefined) offSheet = true
    return shifted ?? ref
  })
  return offSheet ? undefined : translated
}
