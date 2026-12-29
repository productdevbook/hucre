import { ParseError } from "./errors"
import { MAX_COL_INDEX, MAX_ROW_INDEX } from "./limits"

// ── Cell Reference Parsing ───────────────────────────────────────────

/** The stream already has the row index. Skip parsing the suffix and
 * allocating a coordinate pair when only the column is needed. */
export function parseCellColumn(ref: string): number
export function parseCellColumn(ref: string, withRow: true): { row: number; col: number }
export function parseCellColumn(
  ref: string,
  withRow = false,
): number | { row: number; col: number } {
  let col = 0
  let i = 0
  for (; i < ref.length; i++) {
    // Fold ASCII A-Z onto a-z. Only letters contribute a base-26 digit.
    const code = ref.charCodeAt(i) | 32
    if (code < 97 || code > 122) break
    col = col * 26 + (code - 96)
  }
  col--
  return withRow ? { row: Number(ref.slice(i)) - 1, col } : col
}

/** Parse an A1 reference into zero-based row and column indices. */
export function parseCellRef(ref: string): { row: number; col: number } {
  return parseCellColumn(ref, true)
}

export interface RangeFilter {
  startRow: number
  endRow: number
  startCol: number
  endCol: number
}

/** Keep worksheet-authored endpoints in their original order for merges and hyperlinks. */
export function parseRange(ref: string): RangeFilter {
  const parts = ref.split(":", 2)
  const start = parseCellRef(parts[0]!)
  const end = parts.length > 1 ? parseCellRef(parts[1]!) : start
  return { startRow: start.row, startCol: start.col, endRow: end.row, endCol: end.col }
}

/** A caller's read filter must be a complete A1 reference, in either direction.
 * Keep strict option validation separate from file recovery. */
export function parseRangeFilter(ref: string): RangeFilter {
  if (!/^[a-z]{1,3}[1-9]\d{0,6}(?::[a-z]{1,3}[1-9]\d{0,6})?$/i.test(ref)) {
    throw new ParseError(`Invalid range reference: "${ref}"`)
  }
  const bounds = parseRange(ref)
  if (bounds.startRow > bounds.endRow)
    [bounds.startRow, bounds.endRow] = [bounds.endRow, bounds.startRow]
  if (bounds.startCol > bounds.endCol)
    [bounds.startCol, bounds.endCol] = [bounds.endCol, bounds.startCol]
  if (bounds.endCol > MAX_COL_INDEX || bounds.endRow > MAX_ROW_INDEX) {
    throw new ParseError("Range exceeds the supported sheet width or height")
  }
  return bounds
}
