import { ParseError } from "./errors"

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

/** Preserve worksheet-authored endpoints in merges and hyperlinks.
 * A caller's read filter can start at any corner of its rectangle. */
export function parseRange(ref: string, filter = false): RangeFilter {
  const parts = ref.split(":")
  if (filter && parts.length > 2) throw new ParseError(`Invalid range reference: "${ref}"`)
  const start = parseCellRef(parts[0]!)
  const end = parts.length > 1 ? parseCellRef(parts[1]!) : start
  let { row: startRow, col: startCol } = start
  let { row: endRow, col: endCol } = end
  if (filter) {
    if (startRow > endRow) [startRow, endRow] = [endRow, startRow]
    if (startCol > endCol) [startCol, endCol] = [endCol, startCol]
  }
  return { startRow, startCol, endRow, endCol }
}

export function parseRangeFilter(ref: string): RangeFilter {
  return parseRange(ref, true)
}
