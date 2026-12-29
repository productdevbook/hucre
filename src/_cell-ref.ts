import { ParseError } from "./errors"

// ── Cell Reference Parsing ───────────────────────────────────────────

/**
 * Parse a cell reference like "A1", "Z1", "AA1", "AZ1", "AAA1"
 * into 0-based { row, col }.
 */
export function parseCellRef(ref: string): { row: number; col: number } {
  let i = 0
  let col = 0

  // Parse column letters
  while (i < ref.length) {
    const code = ref.charCodeAt(i)
    if (code >= 65 && code <= 90) {
      // A-Z
      col = col * 26 + (code - 64)
      i++
    } else if (code >= 97 && code <= 122) {
      // a-z
      col = col * 26 + (code - 96)
      i++
    } else {
      break
    }
  }

  col-- // Convert to 0-based

  // Parse row number
  const row = Number(ref.slice(i)) - 1 // Convert to 0-based

  return { row, col }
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
