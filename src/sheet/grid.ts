import type { Cell, Sheet, RowDef } from "../_types"
import { SHEET_NAME } from "../cell-utils"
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
  if (axis === "row") mutable(rows)
  else for (const row of rows) mutable(row)
  if (delta <= 0) return
  const max = limit(axis)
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
  const start = Math.min(at, values.length)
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
    const { length } = rows
    if (s.to !== undefined) while (rows.length < Math.max(s.at, s.to) - s.delta) rows.push([])
    splice(rows, s, () => Array(width).fill(null))
    while (s.to !== undefined && rows.length > length && !rows.at(-1)!.length) rows.pop()
  } else {
    for (const row of rows) splice(row, s, () => null)
  }
}

export function shiftColumns(sheet: Sheet, s: Shift): void {
  if (s.axis !== "col") return
  if (s.delta > 0) fillColumns(sheet, s.at)
  const range = s.delta > 0 && sheet.columnRanges?.find((r) => r.start < s.at && s.at <= r.end)
  const { start: _start, end: _end, ...column } = range || { start: 0, end: 0 }
  splice(sheet.columns!, s, () => ({ ...column }))
}

export function fillColumns(sheet: Sheet, length: number): void {
  const columns = (sheet.columns ??= [])
  const first = columns.length
  if (first >= length) return
  if (sheet.columnRanges?.length) {
    // Earlier ranges own overlaps. Skip runs already assigned, even for unsorted ranges.
    const next = new Uint16Array(length - first)
    function free(i: number) {
      let j = i
      while (next[j - first]) {
        const k = next[j - first]
        next[j - first] = next[k - first] || k
        j = k
      }
      if (j !== i) next[i - first] = j
      return j
    }
    for (const { start, end, ...column } of sheet.columnRanges) {
      for (let i = free(Math.max(first, start)); i <= end && i < length; i = free(i + 1)) {
        columns[i] = { ...column }
        next[i - first] = free(i + 1)
      }
    }
  }
  for (let i = first; i < length; i++) columns[i] ??= {}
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
  shifted?: string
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
function derived(key: string, master: Master) {
  const [row, col] = key.split(",").map(Number)
  return translate(master.formula, row - master.row, col - master.col)
}

export function unshare(c: Cell, key: string, master: Master): void {
  c.formula = derived(key, master)
  detach(c)
}

function detach(c: Cell) {
  delete c.formulaType
  delete c.formulaSharedIndex
  delete c.formulaRef
}
function splitGroups(cells: Map<string, Cell>, change: Rewrite, s?: Shift) {
  const index = masters(cells)
  if (!s?.order && s?.to === undefined) {
    const split = new Set<number>()
    for (const [key, c] of cells) {
      if (c.formulaType !== "shared") continue
      const id = c.formulaSharedIndex!
      const master = index.get(id)
      if (!master || split.has(id)) continue
      const [row, col] = key.split(",").map(Number)
      const dr = row - master.row,
        dc = col - master.col
      if (s) {
        const original = master[s.axis]
        const i = s.axis === "row" ? row : col
        const moved = point(original, s)
        if (moved === undefined || point(i, s) !== moved + i - original) {
          split.add(id)
          continue
        }
      }
      if (!dr && !dc) continue
      master.shifted ??= change(master.formula)
      if (change(translate(master.formula, dr, dc)) !== translate(master.shifted, dr, dc))
        split.add(id)
    }
    for (const id of index.keys()) if (!split.has(id)) index.delete(id)
  }
  return index
}

export function mutable(value: object): void {
  if (
    !Object.isExtensible(value) ||
    (!Array.isArray(value) &&
      Object.keys(value).some((key) => !Object.getOwnPropertyDescriptor(value, key)?.writable))
  )
    throw new InvalidArgumentError("Cannot edit a read-only sheet value")
}

const internal = new RegExp(`^${SHEET_NAME}!`, "u")

export function prepareCells(
  sheet: Sheet,
  change: Rewrite,
  s?: Shift,
  structural = false,
): () => void {
  const cells = sheet.cells!
  const moved = s && new Map<string, Cell>()
  const rows = s?.axis === "row"
  const formulas: Cell[] = [],
    values: string[] = []
  const pending: (() => void)[] = []
  let groups: Map<number, Master> | undefined
  function plan(cell: Cell, key: string) {
    mutable(cell)
    let formula = cell.formula
    let ref = cell.formulaRef
    if (structural && cell.formulaType === "shared") {
      groups ??= splitGroups(cells, change, s)
      const master = groups.get(cell.formulaSharedIndex!)
      if (master) {
        formula = derived(key, master)
        ref = undefined
        pending.push(() => detach(cell))
      }
    }
    const row = s?.order ? parseInt(key, 10) : 0
    const update = s?.order ? (text: string) => translate(text, s.order!(row) - row, 0) : change
    if (formula) {
      const next = update(formula)
      if (next !== cell.formula) {
        formulas.push(cell)
        values.push(next)
      }
    }
    if (ref) {
      const next = update(ref)
      pending.push(() => {
        cell.formulaRef = next
      })
    }
    if (cell.formulaDataTable) {
      const copy = { ...cell, formulaDataTable: { ...cell.formulaDataTable } }
      inputs(copy, update)
      pending.push(() => {
        cell.formulaDataTable = copy.formulaDataTable
      })
    }
    const link = cell.hyperlink
    if (!link) return
    mutable(link)
    if (link.location && (!link.target || link.target === link.location)) {
      const next = change(link.location)
      pending.push(() => {
        link.location = next
        if (link.target) link.target = next
      })
    } else if (link.target.startsWith("#")) {
      const next = "#" + change(link.target.slice(1))
      pending.push(() => {
        link.target = next
      })
    } else if (!link.location && internal.test(link.target)) {
      const next = change(link.target)
      pending.push(() => {
        link.target = next
      })
    }
  }
  cells.forEach((cell, key) => {
    if (s) {
      const comma = key.indexOf(",")
      const end = rows ? comma : key.length
      let i = 0
      for (let j = rows ? 0 : comma + 1; j < end; j++) i = i * 10 + (key.charCodeAt(j) - 48)
      const next = point(i, s)
      if (next === undefined) {
        if (s.delta > 0) refuse(s)
        return
      }
      moved!.set(
        next === i ? key : rows ? next + key.slice(comma) : key.slice(0, comma + 1) + next,
        cell,
      )
    }
    if (
      !cell.formula &&
      !cell.formulaType &&
      !cell.formulaRef &&
      !cell.formulaDataTable &&
      !cell.hyperlink
    )
      return
    plan(cell, key)
  })
  return () => {
    for (let i = 0; i < formulas.length; i++) formulas[i].formula = values[i]
    for (const write of pending) write()
    if (moved) sheet.cells = s!.to !== undefined && !moved.size ? undefined : moved
  }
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
