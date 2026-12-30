import { A1_REF, SHEET_QUALIFIER, colToLetter, letterToCol } from "../cell-utils"
import { MAX_COL_INDEX, MAX_ROW_INDEX } from "../limits"
import { quoteSheetName } from "../xlsx/sheet-name"

export interface Shift {
  axis: "row" | "col"
  at: number
  delta: number
  // Moves reinsert a deletion at its post-cut index.
  to?: number
  order?: (row: number) => number
}

export function limit(axis: Shift["axis"]): number {
  return axis === "row" ? MAX_ROW_INDEX : MAX_COL_INDEX
}

export function point(i: number, { at, delta, to, axis, order }: Shift): number | undefined {
  if (order) return order(i)
  if (i >= at) {
    if (i < at - delta) return to === undefined ? undefined : to + i - at
    i += delta
  }
  if (to !== undefined && i >= to) i -= delta
  return i > limit(axis) ? undefined : i
}

export function span(start: number, end: number, s: Shift): [number, number] | undefined {
  if (start > end) {
    const moved = span(end, start, s)
    return moved && [moved[1], moved[0]]
  }
  if (start === end) {
    const i = point(start, s)
    return i === undefined ? undefined : [i, i]
  }
  const { at, delta, to, order } = s
  if (order) return [start, end]
  if (to !== undefined) {
    if (start >= at && end < at - delta) return [to + start - at, to + end - at]
    if (start <= Math.min(at, to) && end >= Math.max(at, to) - delta - 1) return [start, end]
  }
  if (delta < 0) {
    if (start >= at) start = Math.max(at, start + delta)
    if (end >= at) end = Math.max(at - 1, end + delta)
    if (end < start) return
    if (to === undefined) return [start, end]
  }
  const insert = to ?? at,
    count = Math.abs(delta)
  if (start >= insert) start += count
  if (end >= insert) end += count
  if (start <= limit(s.axis)) return [start, Math.min(end, limit(s.axis))]
}

const whole = String.raw`(?:\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+)`
const token = new RegExp(
  String.raw`"(?:[^"]|"")*"|\[[^\]]*\](?:[\w.]+!${A1_REF}(?::${A1_REF})?)?|(^|[^A-Z0-9_$.!\]])(${SHEET_QUALIFIER})(?:(${A1_REF})(?::(${SHEET_QUALIFIER})(${A1_REF}))?|(${whole}))(?![A-Z0-9_(])`,
  "gi",
)

export type Rewrite = (text: string) => string

function coordinate(ref: string) {
  const [, ca, col, ra, row] = /^(\$?)([a-z]*)(\$?)(\d*)$/i.exec(ref)!
  return {
    colAbs: col ? ca : "",
    col: col ? letterToCol(col) : -1,
    rowAbs: col ? ra : ca,
    row: row ? Number(row) - 1 : -1,
  }
}
type Ref = ReturnType<typeof coordinate>

function format(r: Ref) {
  return (
    (r.col < 0 ? "" : r.colAbs + colToLetter(r.col)) + (r.row < 0 ? "" : r.rowAbs + (r.row + 1))
  )
}

function offset(r: Ref, dr: number, dc: number) {
  if (r.row >= 0 && !r.rowAbs && (r.row += dr) < 0) return false
  if (r.col >= 0 && !r.colAbs && (r.col += dc) < 0) return false
  return r.row <= MAX_ROW_INDEX && r.col <= MAX_COL_INDEX
}

function sheetName(q: string) {
  return q.slice(0, -1).replace(/^\$/, "").replace(/^'|'$/g, "").replace(/''/g, "'").toLowerCase()
}

export function references(name: string, local: boolean, edit?: Shift | string): Rewrite {
  const lower = name.toLowerCase()
  return (text) => rewrite(text, edit, lower, local)
}

export function translate(text: string, dr: number, dc: number): string {
  return dr || dc ? rewrite(text, { dr, dc }) : text
}

function rewrite(
  text: string,
  edit: Shift | string | { dr: number; dc: number } | undefined,
  name?: string,
  local = false,
): string {
  return text.replace(token, (match, pre, q, first, tail, last, axisRange) => {
    if (pre === undefined) return match
    if (
      name !== undefined &&
      ((q ? sheetName(q) !== name : !local) || (tail && sheetName(tail) !== name))
    )
      return match
    if (axisRange) [first, last] = axisRange.split(":")
    const a = coordinate(first)
    const b = last ? coordinate(last) : a
    if (
      a.col > MAX_COL_INDEX ||
      b.col > MAX_COL_INDEX ||
      a.row > MAX_ROW_INDEX ||
      b.row > MAX_ROW_INDEX ||
      (a.row < 0 && first.endsWith("0")) ||
      (last && b.row < 0 && last.endsWith("0"))
    )
      return match
    if (edit === undefined) return pre + "#REF!"
    if (typeof edit === "string") {
      q = quoteSheetName(edit) + "!"
      if (tail) tail = q
    } else if ("dr" in edit) {
      if (!offset(a, edit.dr, edit.dc) || (last && !offset(b, edit.dr, edit.dc)))
        return pre + "#REF!"
    } else {
      const { axis } = edit
      if (a[axis] === -1) return match
      const moved = span(a[axis], b[axis], edit)
      if (!moved) return pre + "#REF!"
      ;[a[axis], b[axis]] = moved
    }
    return pre + q + format(a) + (last ? ":" + (tail ?? "") + format(b) : "")
  })
}
