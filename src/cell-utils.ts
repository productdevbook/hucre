// ── Cell & Range Utility Functions ──────────────────────────────────
// Re-exports existing utilities and adds new ones.

import { parseCellColumn, parseRange as parseBounds } from "./_cell-ref"
import { colToLetter } from "./_cell-address"

// Re-export existing functions
export { parseCellRef } from "./_cell-ref"
export { colToLetter, cellRef, rangeRef } from "./_cell-address"

const nameChars = "\\p{L}\\p{M}\\p{N}_.\\\\?"
export const SHEET_NAME: string = `(?:'(?:[^']|'')*'|[${nameChars}]+)`
export const QUALIFIER: string = `(?:\\$?${SHEET_NAME}[.!])?`
export function a1Range(columns: string): string {
  const part = `(${QUALIFIER})(\\$?${columns}{1,3}\\$?\\d+)`
  return `${part}(?::${part})?`
}
export const NAME_END: string = `(?![${nameChars}(!])`
export const NON_REFERENCE: string = `"[^"]*"?|'(?:[^']|'')*'?|[${nameChars}$!]+`

const ranges = new RegExp(`${a1Range("[A-Z]")}${NAME_END}|${NON_REFERENCE}`, "gu")

/** One A1 reference or range matched by {@link replaceA1Ranges}. */
export interface A1RangeMatch {
  /** Sheet qualifier of the first ref, separator stripped — `undefined` when the ref is local. */
  sheet1?: string
  ref1: string
  /** Sheet qualifier of the second ref; only a 3-D range such as `Sheet1!A1:Sheet3!B2` has one. */
  sheet2?: string
  /** Present only for a range. */
  ref2?: string
}

function normalizeQualifier(raw: string): string | undefined {
  return raw ? raw.slice(raw[0] === "$" ? 1 : 0, -1) : undefined
}

export function replaceA1Ranges(
  formula: string,
  replacer: (match: A1RangeMatch) => string,
): string {
  return formula.replace(ranges, (match, q, ref1, tail, ref2) =>
    ref1
      ? replacer({ sheet1: normalizeQualifier(q), ref1, sheet2: normalizeQualifier(tail), ref2 })
      : match,
  )
}

export function replaceA1Refs(formula: string, replacer: (ref: string) => string): string {
  return formula.replace(ranges, (match, q, first, tail, last, at) =>
    first && !(match[0] === "$" && /\d/.test(formula[at - 1]))
      ? q + replacer(first) + (last ? ":" + tail + replacer(last) : "")
      : match,
  )
}

/**
 * Convert a column letter (e.g. "A", "Z", "AA") to a 0-based column index.
 * This is the inverse of `colToLetter`.
 *
 *   "A" → 0, "Z" → 25, "AA" → 26, "ZZ" → 701
 */
export function letterToCol(letter: string): number {
  return parseCellColumn(letter)
}

/**
 * Parse a range string like "A1:D10" into 0-based coordinates.
 */
export function parseRange(range: string): {
  startRow: number
  startCol: number
  endRow: number
  endCol: number
} {
  return parseBounds(range)
}

/**
 * Check if a cell (0-based row and col) falls within a range.
 */
export function isInRange(
  cellRow: number,
  cellCol: number,
  range: { startRow: number; startCol: number; endRow: number; endCol: number },
): boolean {
  return (
    cellRow >= range.startRow &&
    cellRow <= range.endRow &&
    cellCol >= range.startCol &&
    cellCol <= range.endCol
  )
}

// ── R1C1 Notation ────────────────────────────────────────────────

/**
 * Convert an R1C1-style formula reference to A1-style.
 *
 * - Absolute: `R2C3` → `$C$2`
 * - Relative: `R[1]C[-1]` (from row 5, col 5) → `D6`
 * - Mixed: `R2C[1]` → (absolute row 2, relative col)
 *
 * Replaces all R1C1 references in the formula string.
 */
export function r1c1ToA1(formula: string, currentRow: number, currentCol: number): string {
  // Match R1C1 patterns: R[n]C[n], RnCn, R[n]Cn, RnC[n]
  return formula.replace(
    /R(\[-?\d+\]|\d+)C(\[-?\d+\]|\d+)/g,
    (_match, rowPart: string, colPart: string) => {
      let row: number
      let col: number
      let rowAbs = true
      let colAbs = true

      if (rowPart.startsWith("[")) {
        // Relative row
        row = currentRow + parseInt(rowPart.slice(1, -1), 10)
        rowAbs = false
      } else {
        row = parseInt(rowPart, 10) - 1 // R1C1 is 1-based
      }

      if (colPart.startsWith("[")) {
        // Relative col
        col = currentCol + parseInt(colPart.slice(1, -1), 10)
        colAbs = false
      } else {
        col = parseInt(colPart, 10) - 1 // R1C1 is 1-based
      }

      const letter = colToLetter(col)
      const colStr = colAbs ? `$${letter}` : letter
      const rowStr = rowAbs ? `$${row + 1}` : `${row + 1}`
      return `${colStr}${rowStr}`
    },
  )
}

/**
 * Convert an A1-style cell reference to R1C1-style.
 *
 * - `$C$2` → `R2C3` (absolute)
 * - `D6` (from row 5, col 5) → `R[1]C[-1]` (relative)
 * - Mixed: `$C6` (from row 5) → `R[1]C3`
 *
 * Replaces all A1 references in the formula string.
 */
export function a1ToR1C1(formula: string, currentRow?: number, currentCol?: number): string {
  // Match A1 patterns: $A$1, A1, $A1, A$1, AA100 — but skip refs inside
  // function names ("LOG10") and string literals ("AB1").
  return replaceA1Refs(formula, (ref) => {
    const m = /(\$?)([A-Z]{1,3})(\$?)(\d+)/.exec(ref)!
    const colDollar = m[1]
    const colLetters = m[2]
    const rowDollar = m[3]
    const rowDigits = m[4]
    {
      const col = letterToCol(colLetters) // 0-based
      const row = parseInt(rowDigits, 10) - 1 // 0-based
      const colAbs = colDollar === "$"
      const rowAbs = rowDollar === "$"

      let rowPart: string
      if (rowAbs || currentRow === undefined) {
        rowPart = `${row + 1}` // 1-based absolute
      } else {
        const diff = row - currentRow
        rowPart = `[${diff}]`
      }

      let colPart: string
      if (colAbs || currentCol === undefined) {
        colPart = `${col + 1}` // 1-based absolute
      } else {
        const diff = col - currentCol
        colPart = `[${diff}]`
      }

      return `R${rowPart}C${colPart}`
    }
  })
}

// ── Range normalisation ─────────────────────────────────────────────

/**
 * A rectangular range, either way of writing one.
 *
 * Ranges arrive as A1 strings in half the API — `DataValidation.range`,
 * `ConditionalRule.range`, `AutoFilter.range`, `TableDefinition.range`,
 * `NamedRange.range`, `PageSetup.printArea`, `ReadOptions.range` — and as
 * coordinate objects in the other half. There was no rule to hold in your
 * head about which form a field wanted, and both directions show up
 * constantly in user code. The authoring surfaces now take either. See
 * #474.
 */
export type RangeLike =
  | string
  | { startRow: number; startCol: number; endRow: number; endCol: number }

/** Normalise a {@link RangeLike} to coordinates. */
export function toRange(range: RangeLike): {
  startRow: number
  startCol: number
  endRow: number
  endCol: number
} {
  return typeof range === "string" ? parseRange(range) : range
}

/** Normalise a list of {@link RangeLike}, or `undefined` for an absent one. */
export function toRanges(
  ranges: RangeLike[] | undefined,
): Array<{ startRow: number; startCol: number; endRow: number; endCol: number }> | undefined {
  if (!ranges) return undefined
  // Nothing to normalise is the common case; do not allocate for it.
  return ranges.some((r) => typeof r === "string")
    ? ranges.map(toRange)
    : (ranges as Array<{ startRow: number; startCol: number; endRow: number; endCol: number }>)
}
