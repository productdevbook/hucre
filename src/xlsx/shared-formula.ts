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
// and quoted sheet names do: `Table1[A1]` names a column — escapes and
// all, a doubled apostrophe and a `'` before a bracket being part of
// the header — and a space inside a quoted sheet name can hide a
// reference-shaped word, so `'Data Q1'` is no place to be shifting
// references either. An unqualified bracket (`[@A1]`) translates as
// plain code: without its table there is no column it could name.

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
 * A table name followed by its opening bracket, matched stickily at a
 * known position. The name is an identifier (the same class the other
 * tokens reject as a boundary); a `(` after the name would be a
 * function call and never matches, because the bracket is required.
 */
const NAME_BRACKET = /[A-Za-z_\\][A-Za-z0-9_.\\]*\[/y

/**
 * The character classes that make the previous one an identifier or a
 * qualifier: a name directly after one of these is part of it, or of a
 * sheet reference, and does not start a span.
 */
const PRE_NAME = /[A-Za-z0-9_$'.!]/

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
  /** A string literal, a structured reference or a quoted sheet name — never translated. */
  verbatim: boolean
}

/**
 * Split a formula into {@link FormulaPart}s by scanning it in context:
 * a string literal, a structured reference or a quoted sheet name is
 * taken whole and verbatim, and only the code between them translates.
 * Scanning in context is the point — the patterns interact. A doubled
 * apostrophe inside a column name (`O''.A1`, the writer's own escape
 * for a column headed "O'.A1") would read as a quoted sheet name to a
 * blind split; an escaped bracket (`A1']B1]`, a column headed "A1]B1")
 * would end the span early.
 *
 * A structured reference's brackets are matched by depth, with every
 * apostrophe escape — a doubled apostrophe, a `'` before a bracket —
 * counted as content, not structure. The brackets name columns and
 * items, not cells, and a column can be headed `A1` or a column range
 * spelled `A:B`, so a fill must not shift either. A `[` that never
 * closes is not a reference Excel can have written; the code after it
 * stays translatable. A single quote in Excel formula text only ever
 * quotes a sheet name — a space inside can hide a reference-shaped word
 * (`'Data Q1'`) — and the `!`/`.` after the name stays translatable; a
 * quote that closes on anything else is a stray and stays plain.
 */
function splitFormulaParts(formula: string): FormulaPart[] {
  const parts: FormulaPart[] = []
  let plain = ""
  const pushPlain = () => {
    if (plain) {
      parts.push({ text: plain, verbatim: false })
      plain = ""
    }
  }
  let i = 0
  while (i < formula.length) {
    // String literal: `"` … `"` with `""` doubling.
    if (formula[i] === '"') {
      let j = i + 1
      let closed = false
      while (j < formula.length) {
        if (formula[j] === '"') {
          if (formula[j + 1] === '"') {
            j += 2
            continue
          }
          closed = true
          break
        }
        j++
      }
      if (closed) {
        pushPlain()
        parts.push({ text: formula.slice(i, j + 1), verbatim: true })
        i = j + 1
        continue
      }
      // Unterminated: not a literal; the quote stays plain code.
      plain += formula[i]
      i++
      continue
    }

    // Structured reference: a name that stands on its own, then a
    // bracketed span closed by depth, apostrophe escapes included.
    NAME_BRACKET.lastIndex = i
    if (NAME_BRACKET.test(formula) && (i === 0 || !PRE_NAME.test(formula[i - 1]!))) {
      let depth = 1
      let j = NAME_BRACKET.lastIndex
      while (j < formula.length) {
        if (formula[j] === "'") {
          // An escape: the next character is content, not structure.
          j += 2
          continue
        }
        if (formula[j] === "[") depth++
        else if (formula[j] === "]") {
          depth--
          if (depth === 0) break
        }
        j++
      }
      if (j < formula.length) {
        pushPlain()
        parts.push({ text: formula.slice(i, j + 1), verbatim: true })
        i = j + 1
        continue
      }
      // Unbalanced: not a span — the name and bracket stay plain, and
      // the scan continues inside them.
      plain += formula[i]
      i++
      continue
    }

    // Quoted sheet name: `'…'` before `!` or the dot-dialect separator.
    if (formula[i] === "'") {
      let j = i + 1
      let closed = false
      while (j < formula.length) {
        if (formula[j] === "'") {
          if (formula[j + 1] === "'") {
            j += 2
            continue
          }
          closed = true
          break
        }
        j++
      }
      if (closed && (formula[j + 1] === "!" || formula[j + 1] === ".")) {
        pushPlain()
        parts.push({ text: formula.slice(i, j + 1), verbatim: true })
        i = j + 1
        continue
      }
      // A stray or unterminated quote stays plain code.
      plain += formula[i]
      i++
      continue
    }

    plain += formula[i]
    i++
  }
  pushPlain()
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
  // Each endpoint must name a cell the sheet can hold: `XFE2` is past
  // the last column and row 1048577 past the last row, and row 0 does
  // not exist — reading it as -1 would widen the group below the
  // sheet. None is a range the format can have written.
  for (const endpoint of master.formulaRef.split(":")) {
    const parts = REF_PARTS.exec(endpoint)
    if (!parts) return undefined
    const endRow = Number(parts[4])
    if (endRow < 1 || endRow - 1 > MAX_ROW || letterToCol(parts[2]!) > MAX_COL) return undefined
  }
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
