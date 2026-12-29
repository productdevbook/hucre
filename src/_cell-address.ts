import { validateColumnIndex } from "./_validate"

export function colToLetter(col: number): string {
  // Memoising this was tried and measured: it is 10 ms of a 2,814 ms
  // write, 0.36%, and the change did not show above run-to-run noise. A
  // cache that cannot be measured is complexity for nothing. See #472.
  //
  // Pure arithmetic on an unchecked number produced references no reader
  // can parse — "@" for -1, a NUL character for NaN, "XFE" one past the
  // last column. See #364.
  validateColumnIndex(col)
  let result = ""
  let c = col
  do {
    result = String.fromCharCode(65 + (c % 26)) + result
    c = Math.floor(c / 26) - 1
  } while (c >= 0)
  return result
}

/** Build a cell reference like "A1" from 0-based row and col */
export function cellRef(row: number, col: number): string {
  return colToLetter(col) + (row + 1)
}

/** Build a range reference like "A1:D10" from 0-based coordinates */
export function rangeRef(
  startRow: number,
  startCol: number,
  endRow: number,
  endCol: number,
): string {
  return `${cellRef(startRow, startCol)}:${cellRef(endRow, endCol)}`
}
