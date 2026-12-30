import type { Cell, Sheet, RowDef, ColumnDef } from "../_types"
import { InvalidArgumentError } from "../errors"
import { point, limit, translate, type Shift, type Rewrite } from "./shift"

function refuse({ axis, at, delta }: Shift): never {
  const kind = axis === "row" ? "row" : "column"
  throw new InvalidArgumentError(
    `Cannot insert ${delta} ${kind}${delta === 1 ? "" : "s"} at index ${at}: nonblank cells would shift off the sheet (Excel allows 0..${limit(axis)})`,
  )
}

export function checkGrid({ rows }: Sheet, s: Shift): void {
  const { axis, at, delta } = s
  if (delta <= 0) return
  const max = limit(axis)
  if (at > max + 1) {
    const kind = axis === "row" ? "rows" : "columns"
    throw new InvalidArgumentError(
      `Cannot insert ${kind} at index ${at}: the sheet only has ${kind} 0..${max}`,
    )
  }
  const first = Math.max(0, at, max + 1 - delta)
  if (axis === "row") {
    for (let i = first; i < rows.length; i++) if (rows[i].some((v) => v != null)) refuse(s)
  } else {
    for (const row of rows) for (let i = first; i < row.length; i++) if (row[i] != null) refuse(s)
  }
}

function splice<T>(values: T[], s: Shift, blank: () => T): void {
  const { at, delta, to, axis } = s
  if (delta < 0) {
    const removed = values.splice(at, -delta)
    if (to !== undefined)
      for (let i = 0; i < removed.length; i += 8192)
        values.splice(to + i, 0, ...removed.slice(i, i + 8192))
    return
  }
  if (axis === "col") while (values.length < at) values.push(blank())
  if (delta === 1) {
    values.splice(at, 0, blank())
    if (values.length > limit(axis) + 1) values.length = limit(axis) + 1
    return
  }
  const start = at < 0 ? Math.max(0, values.length + at) : Math.min(at, values.length)
  const length = Math.min(limit(axis) + 1, values.length + delta)
  values.length = length
  values.copyWithin(start + delta, start)
  for (let i = start; i < Math.min(start + delta, length); i++) values[i] = blank()
}

export function shiftRows(sheet: Sheet, s: Shift): void {
  const { rows } = sheet
  if (s.order) {
    const sorted: Sheet["rows"] = []
    sorted.length = rows.length
    for (let i = 0; i < rows.length; i++) sorted[s.order(i)] = rows[i]
    sheet.rows = sorted
  } else if (s.axis === "row") {
    if (!rows.length && sheet.cells?.size) return
    let width = sheet.columns?.length ?? 0
    if (s.delta > 0) for (const row of rows) width = Math.max(width, row.length)
    splice(rows, s, () => Array(width).fill(null))
  } else {
    for (const row of rows) splice(row, s, () => null)
  }
}

export function shiftColumns(sheet: Sheet, s: Shift): void {
  if (s.axis !== "col") return
  const columns = sheet.columns!
  while (s.delta > 0 && columns.length < s.at) columns.push(columnAt(sheet, columns.length))
  splice(columns, s, () => columnAt(sheet, s.at, true))
}

export function columnAt(sheet: Sheet, index: number, insert = false): ColumnDef {
  const range = sheet.columnRanges?.find(
    (r) => r.start <= index && (!insert || r.start < index) && r.end >= index,
  )
  if (!range) return {}
  const { start: _start, end: _end, ...column } = range
  return column
}

export function shiftDefs(sheet: Sheet, s: Shift): void {
  if (s.axis !== "row") return
  const defs = new Map<number, RowDef>()
  for (const [i, def] of sheet.rowDefs!) {
    const next = point(i, s)
    if (next !== undefined) defs.set(next, def)
  }
  sheet.rowDefs = s.to !== undefined && !defs.size ? undefined : defs
}

export interface Master {
  formula: string
  row: number
  col: number
}
export function masters(cells: Map<string, Cell>): Map<number, Master> {
  const result = new Map<number, Master>()
  for (const [key, c] of cells)
    if (c.formulaType === "shared" && c.formula) {
      const [row, col] = key.split(",").map(Number)
      result.set(c.formulaSharedIndex!, { formula: c.formula, row, col })
    }
  return result
}
export function unshare(c: Cell, key: string, master: Master): void {
  const [row, col] = key.split(",").map(Number)
  c.formula = translate(master.formula, row - master.row, col - master.col)
  delete c.formulaType
  delete c.formulaSharedIndex
  delete c.formulaRef
}
export function expandShared(cells: Map<string, Cell>, group?: number): void {
  const index = masters(cells)
  for (const [key, c] of cells) {
    if (c.formulaType !== "shared" || (group !== undefined && c.formulaSharedIndex !== group))
      continue
    const master = index.get(c.formulaSharedIndex!)
    if (master) unshare(c, key, master)
  }
}
export function shiftCells(sheet: Sheet, s: Shift): void {
  const cells = sheet.cells!
  const moved = new Map<string, Cell>()
  const rows = s.axis === "row"
  let expand = false
  cells.forEach((cell, key) => {
    const comma = key.indexOf(",")
    const i = rows ? parseInt(key, 10) : Number(key.slice(comma + 1))
    const next = point(i, s)
    if (
      cell.formulaType === "shared" &&
      (s.order || s.to !== undefined || (next === undefined && cell.formula))
    )
      expand = true
    if (next === undefined) {
      if (s.delta > 0) refuse(s)
      return
    }
    moved.set(
      next === i ? key : rows ? next + key.slice(comma) : key.slice(0, comma + 1) + next,
      cell,
    )
  })
  if (expand) expandShared(cells)
  if (s.order) {
    for (const [key, cell] of cells) {
      if (!cell.formula && !cell.formulaRef) continue
      const row = parseInt(key, 10)
      offsetFormula(cell, s.order(row) - row, 0)
    }
  }
  sheet.cells = s.to !== undefined && !moved.size ? undefined : moved
}

export function offsetFormula(cell: Cell, dr: number, dc: number): void {
  if (cell.formula) cell.formula = translate(cell.formula, dr, dc)
  if (cell.formulaRef) cell.formulaRef = translate(cell.formulaRef, dr, dc)
  if (cell.formulaDataTable) inputs(cell, (text) => translate(text, dr, dc))
}

function inputs(cell: Cell, change: Rewrite) {
  const table = cell.formulaDataTable!
  for (const field of ["r1", "r2"] as const) {
    if (!table[field]) continue
    const next = change(table[field])
    if (next === "#REF!") {
      delete table[field]
      table[field === "r1" ? "del1" : "del2"] = true
    } else table[field] = next
  }
}

export function cellReferences(sheet: Sheet, change: Rewrite, s?: Shift): void {
  for (const cell of sheet.cells!.values()) {
    if (!s?.order) {
      if (cell.formula) cell.formula = change(cell.formula)
      if (cell.formulaRef) cell.formulaRef = change(cell.formulaRef)
      if (cell.formulaDataTable) inputs(cell, change)
    }
    const link = cell.hyperlink
    if (!link) continue
    if (link.location && (!link.target || link.target === link.location)) {
      link.location = change(link.location)
      if (link.target) link.target = link.location
    } else if (link.target.startsWith("#")) link.target = "#" + change(link.target.slice(1))
    else if (!link.location && /^(?:'([^']|'')*'|[\w]+)!/.test(link.target))
      link.target = change(link.target)
  }
}
