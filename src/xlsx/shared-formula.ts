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
// between the two cells. Whole-column and whole-row references carry
// only one of the two axes — a fill-down shifts `1:1` and leaves `A:A`,
// a fill-across the reverse — and a reference spelled lowercase stays
// lowercase (#698). `resolveSharedFormula` does that translation and
// nothing else. It deliberately does not change the model: the
// writer emits a follower as a text-less `<f t="shared" si/>`, so a
// reader that filled the text in would make every read→write round
// trip emit followers carrying text Excel never wrote.
//
// The return is the follower's formula text, or `undefined` — never a
// guess — when the pairing cannot be established: no master carries the
// follower's `si` on the sheet, more than one does (a hostile file), the
// master carries no `ref` of its own (the format puts the group's range
// there), the follower lies outside that `ref`, or the translation
// leaves the sheet (Excel has no such cell). Those are the corrupt-group
// shapes, and the `undefined` is how a consumer tells one from a healthy
// follower.
//
// Structured references pass through verbatim, the way string literals
// and quoted sheet names do: `Table1[A1]` names a column — and a space
// inside a quoted sheet name can hide a reference-shaped word, so
// `'Data Q1'` is no place to be shifting references either. A stored
// formula always carries its table name; an unqualified bracket
// (`[@A1]`) is not a shape a writer produces and translates as plain
// code, like any other non-Excel input.

import type { Cell, Sheet } from "../_types"
import { colToLetter, isInRange, letterToCol, parseRange, replaceA1Refs } from "../cell-utils"

/**
 * One A1 reference as handed to the shift: `$A$1`, `B$2`, `C3` — either
 * case of letters, since a hand-authored file can spell a reference `a1`
 * the same as `A1` (#698).
 */
const REF_PARTS = /^(\$?)([A-Za-z]{1,3})(\$?)([0-9]+)$/

/** The sheet is 1048576 rows by 16384 columns; a ref outside it is not a ref. */
const MAX_ROW = 1_048_575
const MAX_COL = 16_383

/**
 * Shift one A1 reference by a cell distance. Absolute (`$`) parts stay
 * where they were, a lowercase reference keeps its spelling, and a shift
 * that leaves the sheet returns `undefined`, because the group the file
 * describes cannot exist.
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
  const letters =
    colLetters === colLetters.toLowerCase()
      ? colToLetter(nextCol).toLowerCase()
      : colToLetter(nextCol)
  return `${colAbs}${letters}${rowAbs}${nextRow + 1}`
}

/**
 * A whole-column (`A:A`, `$A:$A`, either end absolute on its own) or
 * whole-row (`1:1`, `$1:$1`) reference, as matched inside a formula.
 * The boundary rules are `A1_REF_TOKEN`'s — a capture rather than a
 * lookbehind, because Safari < 16.4 throws on lookbehind at module load
 * (#591); a preceding identifier character or apostrophe rejects the
 * match, and so does a following one. A following `!` or `.` rejects
 * it as well: `A:B!A1` is a 3-D span of sheets named A and B, not a
 * whole-column range, and neither separator ever follows a real one
 * (#698). A cell reference never matches: its digits sit before the `:`.
 */
const WHOLE_COLUMN_TOKEN =
  /(^|[^A-Za-z0-9_$'])(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![A-Za-z0-9_(!.])/g
const WHOLE_ROW_TOKEN = /(^|[^A-Za-z0-9_$'])(\$?)(\d+):(\$?)(\d+)(?![A-Za-z0-9_(!.])/g

/**
 * A structured reference's opening — a table name and its `[`. The name
 * is an identifier (the same class the other tokens reject as a
 * boundary), and the leading prefix group rejects a preceding one, so
 * only a name that stands on its own starts a span. `(` after the name
 * would be a function call and never matches; the bracket is required.
 */
const STRUCTURED_REF_START = /(^|[^A-Za-z0-9_$'.!])([A-Za-z_\\][A-Za-z0-9_.\\]*\[)/g

/**
 * `letterToCol` reads both cases; this writes the same case back, so a
 * hand-authored `a:a` stays lowercase (#698).
 */
function shiftColEnd(abs: string, letters: string, colDelta: number): string | undefined {
  if (abs) return `${abs}${letters}`
  const next = letterToCol(letters) + colDelta
  if (next < 0 || next > MAX_COL) return undefined
  return letters === letters.toLowerCase()
    ? `${abs}${colToLetter(next).toLowerCase()}`
    : `${abs}${colToLetter(next)}`
}

/** Whole-row references are 1-based, like the row numbers they name. */
function shiftRowEnd(abs: string, digits: string, rowDelta: number): string | undefined {
  if (abs) return `${abs}${digits}`
  const next = Number(digits) - 1 + rowDelta
  if (next < 0 || next > MAX_ROW) return undefined
  return `${abs}${next + 1}`
}

/**
 * Shift the whole-column and whole-row references in a formula by the
 * fill distance: a whole-column reference moves only when the group
 * moves across columns, a whole-row one only when it moves down rows,
 * and an absolute end stays put. String literals are split out first,
 * the way `replaceA1Refs` does it. Returns the shifted text and whether
 * any shift left the sheet, which fails the whole translation.
 */
function shiftWholeRefs(
  formula: string,
  rowDelta: number,
  colDelta: number,
): { text: string; offSheet: boolean } {
  let offSheet = false
  const parts = formula.split(/("(?:[^"]|"")*")/)
  for (let i = 0; i < parts.length; i += 2) {
    parts[i] = parts[i]!.replace(
      WHOLE_COLUMN_TOKEN,
      (_m, pre: string, abs1: string, a: string, abs2: string, b: string) => {
        const first = shiftColEnd(abs1, a, colDelta)
        const second = shiftColEnd(abs2, b, colDelta)
        if (!first || !second) {
          offSheet = true
          return `${pre}${abs1}${a}:${abs2}${b}`
        }
        return `${pre}${first}:${second}`
      },
    ).replace(
      WHOLE_ROW_TOKEN,
      (_m, pre: string, abs1: string, a: string, abs2: string, b: string) => {
        const first = shiftRowEnd(abs1, a, rowDelta)
        const second = shiftRowEnd(abs2, b, rowDelta)
        if (!first || !second) {
          offSheet = true
          return `${pre}${abs1}${a}:${abs2}${b}`
        }
        return `${pre}${first}:${second}`
      },
    )
  }
  return { text: parts.join(""), offSheet }
}

/**
 * One stretch of a master's formula: translatable code, or a stretch the
 * translation must return verbatim.
 */
interface FormulaPart {
  text: string
  /** A string literal or a structured reference — never translated. */
  verbatim: boolean
}

/**
 * Split a formula into {@link FormulaPart}s. String literals and quoted
 * sheet names are verbatim spans — a single quote in Excel formula text
 * only ever quotes a sheet name, so a space inside the quotes can hide
 * a reference-shaped word (`'Data Q1'`), and the `!`/`.` after the name
 * stays translatable. A structured reference — `TableName[...]`, nested
 * brackets included — is found in the code spans between them by
 * scanning to its matching `]`: the brackets name columns and items,
 * not cells, and a column can be headed `A1` or a column range spelled
 * `A:B`, so a fill must not shift either. A `[` that never closes is not
 * a reference Excel can have written; the code after it stays
 * translatable.
 */
function splitFormulaParts(formula: string): FormulaPart[] {
  const parts: FormulaPart[] = []
  const spans = formula.split(/("(?:[^"]|"")*"|'(?:[^']|'')*'(?=[.!]))/)
  for (let i = 0; i < spans.length; i++) {
    if (i % 2 === 1) {
      parts.push({ text: spans[i]!, verbatim: true })
      continue
    }
    const code = spans[i]!
    let plain = ""
    let at = 0
    STRUCTURED_REF_START.lastIndex = 0
    for (let m = STRUCTURED_REF_START.exec(code); m; m = STRUCTURED_REF_START.exec(code)) {
      const nameStart = m.index + m[1]!.length
      let depth = 0
      let close = -1
      for (let j = nameStart + m[2]!.length - 1; j < code.length; j++) {
        if (code[j] === "[") depth++
        else if (code[j] === "]") {
          depth--
          if (depth === 0) {
            close = j
            break
          }
        }
      }
      if (close < 0) {
        // Unbalanced: not a span — keep scanning after the bracket.
        STRUCTURED_REF_START.lastIndex = m.index + m[0].length
        continue
      }
      plain += code.slice(at, nameStart)
      if (plain) parts.push({ text: plain, verbatim: false })
      plain = ""
      parts.push({ text: code.slice(nameStart, close + 1), verbatim: true })
      at = close + 1
      STRUCTURED_REF_START.lastIndex = at
    }
    plain += code.slice(at)
    if (plain) parts.push({ text: plain, verbatim: false })
  }
  return parts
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

  // The master's `ref` is the group's own statement of its range, and
  // the format puts it there: a text-carrying shared cell without one
  // is not a group Excel can have written, and a follower outside it
  // means the file is wrong about its own group. Both are corrupt-group
  // shapes — the reader's leniency stays, but the pairing cannot be
  // established.
  if (!master.formulaRef) return undefined
  // A ref has at most two components; a third (`B1:B2:Z99`) is not a
  // range the format can have written, and dropping it would guess at
  // the group's shape.
  if (master.formulaRef.split(":").length > 2) return undefined
  const range = parseRange(master.formulaRef)
  if (!isInRange(row, col, range)) return undefined

  // Relative references shift by the distance between the cells;
  // absolute ones stay. Whole-column and whole-row references shift on
  // their own axis only. String literals and structured references
  // (`Table1[A1]` — the brackets name columns, not cells) are split out
  // first, and `replaceA1Refs` leaves function names (LOG10, ATAN2) and
  // embedded identifiers alone. Any reference whose shift leaves the
  // sheet fails the whole translation rather than emitting a ref Excel
  // cannot have.
  const rowDelta = row - masterRow
  const colDelta = col - masterCol
  let offSheet = false
  let translated = ""
  for (const part of splitFormulaParts(master.formula)) {
    if (part.verbatim) {
      translated += part.text
      continue
    }
    const whole = shiftWholeRefs(part.text, rowDelta, colDelta)
    if (whole.offSheet) offSheet = true
    translated += replaceA1Refs(whole.text, (ref) => {
      const shifted = shiftRef(ref, rowDelta, colDelta)
      if (shifted === undefined) offSheet = true
      return shifted ?? ref
    })
  }
  return offSheet ? undefined : translated
}
