import type { Sheet, Workbook, CellValue } from "./_types"
import type { RangeLike } from "./cell-utils"
import { InvalidArgumentError } from "./errors"
import { features } from "./sheet/features"
import { limit, references, type Shift, type Rewrite } from "./sheet/shift"
import { checkGrid, fillColumns, mutable, prepareCells, shiftRows } from "./sheet/grid"
import { cloneGrid, pasteBounds, pasteCells } from "./sheet/copy"

const fields = Object.keys(features) as (keyof Sheet)[]

function prepare(sheet: Sheet, change: Rewrite, s?: Shift, structural = false) {
  mutable(sheet)
  const draft = { ...sheet }
  const cells = sheet.cells && prepareCells(draft, change, s, structural)
  for (const field of fields) {
    const feature = features[field]
    if (sheet[field] === undefined || (!feature?.refs && !(s && feature?.shift))) continue
    if (field === "images")
      draft.images = sheet.images!.map((i) => ({ ...i, anchor: structuredClone(i.anchor) }))
    else if (field === "columns") draft.columns = sheet.columns!.slice()
    else if (field !== "rowDefs") Object.assign(draft, { [field]: structuredClone(sheet[field]) })
    if (s) feature.shift?.(draft, s, change)
    if (draft[field] !== undefined) feature.refs?.(draft, change, s)
  }
  return () => {
    if (s) shiftRows(draft, s)
    cells?.()
    Object.assign(sheet, draft)
  }
}

function dependents(book: Workbook, sheet: Sheet, s?: Shift) {
  mutable(book)
  const { name } = sheet
  const qualified = references(name, false, s)
  const local = references(name, true, s)
  const pending = book.sheets
    .filter((other) => other !== sheet)
    .map((other) => prepare(other, qualified, undefined, !!s))
  const names = book.namedRanges
    ?.filter((n) => s || n.scope !== name)
    .map((n) => {
      const change = n.scope === name ? local : qualified
      const copy = { ...n, range: change(n.range) }
      if (n.baseCell) copy.baseCell = change(n.baseCell)
      return copy
    })
  const caches = book.pivotCaches?.map((cache) => {
    if (!cache.sourceRef || (cache.sourceType && cache.sourceType !== "worksheet")) return cache
    return {
      ...cache,
      sourceRef: (cache.sourceSheet === name ? local : qualified)(cache.sourceRef),
    }
  })
  return () => {
    for (const commit of pending) commit()
    if (names) book.namedRanges = names
    if (caches) book.pivotCaches = caches
  }
}

function apply(sheet: Sheet, s: Shift, book?: Workbook) {
  checkGrid(sheet, s)
  const commit = prepare(sheet, references(sheet.name, true, s), s, true)
  const others = book && dependents(book, sheet, s)
  commit()
  others?.()
}

function valid(start: number, count: number, length: number) {
  if (
    !Number.isInteger(start) ||
    !Number.isInteger(count) ||
    start < 0 ||
    count < 0 ||
    start + count > length
  )
    throw new InvalidArgumentError(`Invalid index ${start} or count ${count} for length ${length}`)
}

function resize(
  sheet: Sheet,
  axis: Shift["axis"],
  at: number,
  count: number,
  insert: boolean,
  book?: Workbook,
) {
  const max = limit(axis)
  if (insert && at > max)
    throw new InvalidArgumentError(
      `Cannot insert at index ${at}: the sheet only has ${axis === "row" ? "rows" : "columns"} 0..${max}`,
    )
  valid(at, count, max + 1)
  if (count) apply(sheet, { axis, at, delta: insert ? count : -count }, book)
}

export function insertRows(
  sheet: Sheet,
  rowIndex: number,
  count: number,
  workbook?: Workbook,
): void {
  resize(sheet, "row", rowIndex, count, true, workbook)
}

export function deleteRows(
  sheet: Sheet,
  rowIndex: number,
  count: number,
  workbook?: Workbook,
): void {
  resize(sheet, "row", rowIndex, count, false, workbook)
}

export function insertColumns(
  sheet: Sheet,
  colIndex: number,
  count: number,
  workbook?: Workbook,
): void {
  resize(sheet, "col", colIndex, count, true, workbook)
}

export function deleteColumns(
  sheet: Sheet,
  colIndex: number,
  count: number,
  workbook?: Workbook,
): void {
  if (Number.isInteger(count) && count < 0) return
  resize(sheet, "col", colIndex, count, false, workbook)
}

// toIndex is in the original, pre-cut coordinate space.
export function moveRows(
  sheet: Sheet,
  fromIndex: number,
  count: number,
  toIndex: number,
  workbook?: Workbook,
): void {
  let length = sheet.rows.length || (sheet.cells?.size ? limit("row") + 1 : 0)
  if (sheet.cells)
    for (const key of sheet.cells.keys()) length = Math.max(length, parseInt(key) + 1)
  if (sheet.rowDefs) for (const row of sheet.rowDefs.keys()) length = Math.max(length, row + 1)
  valid(fromIndex, count, length)
  valid(toIndex, 0, length)
  if (count === 0 || (fromIndex <= toIndex && toIndex <= fromIndex + count)) return
  const to = toIndex > fromIndex ? toIndex - count : toIndex
  apply(sheet, { axis: "row", at: fromIndex, delta: -count, to }, workbook)
}

export function sortRows(sheet: Sheet, colIndex: number, order?: "asc" | "desc"): void {
  valid(colIndex, 1, limit("col") + 1)
  if (sheet.merges?.some((m) => m.endRow > m.startRow)) {
    throw new InvalidArgumentError(
      "Cannot sort rows: the sheet has a merged range spanning more than one row, and no ordering can keep both the sort and the merge. Remove the merge first.",
    )
  }
  const rows = sheet.rows
  const desc = order === "desc"
  if (!rows.length && sheet.cells) {
    const keyed = new Map<number, CellValue>()
    for (const [key, cell] of sheet.cells)
      if (cell.value !== null && key.endsWith("," + colIndex))
        keyed.set(parseInt(key, 10), cell.value)
    if (!keyed.size) return
    const occupied = [...keyed.keys()].sort((a, b) => a - b)
    const sorted = occupied
      .slice()
      .sort((a, b) => compareCellValues(keyed.get(a)!, keyed.get(b)!, desc))
    const positions = new Map(sorted.map((row, i) => [row, i]))
    apply(sheet, {
      axis: "row",
      at: 0,
      delta: 0,
      order(row) {
        const i = positions.get(row)
        if (i !== undefined) return i
        // Blank keys follow the sorted values and retain their relative order.
        let lo = 0,
          hi = occupied.length
        while (lo < hi) {
          const mid = (lo + hi) >>> 1
          if (occupied[mid] < row) lo = mid + 1
          else hi = mid
        }
        return row + occupied.length - lo
      },
    })
    return
  }
  const indices = rows.map((_, i) => i)
  indices.sort((a, b) =>
    compareCellValues(rows[a][colIndex] ?? null, rows[b][colIndex] ?? null, desc),
  )
  const positions = new Uint32Array(indices.length)
  for (let i = 0; i < indices.length; i++) positions[indices[i]] = i
  apply(sheet, { axis: "row", at: 0, delta: 0, order: (row) => positions[row] ?? row })
}

function compareCellValues(a: CellValue, b: CellValue, desc = false): number {
  if (a === null && b === null) return 0
  if (a === null) return 1
  if (b === null) return -1

  return desc ? -compareNonNull(a, b) : compareNonNull(a, b)
}

function compareNonNull(a: CellValue, b: CellValue): number {
  const ta = typeRank(a)
  const tb = typeRank(b)
  if (ta !== tb) return ta - tb

  if (typeof a === "number" && typeof b === "number") return a - b
  if (typeof a === "string" && typeof b === "string") return a.localeCompare(b)
  if (typeof a === "boolean" && typeof b === "boolean") return (a ? 1 : 0) - (b ? 1 : 0)
  if (a instanceof Date && b instanceof Date) return a.getTime() - b.getTime()
  return 0
}

function typeRank(v: CellValue): number {
  if (v === null) return 4
  if (typeof v === "number") return 0
  if (v instanceof Date) return 1
  if (typeof v === "string") return 2
  if (typeof v === "boolean") return 3
  return 4
}

export function hideRows(
  sheet: Sheet,
  startRow: number,
  count: number,
  hidden: boolean = true,
): void {
  valid(startRow, count, limit("row") + 1)
  sheet.rowDefs ??= new Map()
  for (let i = startRow; i < startRow + count; i++)
    sheet.rowDefs.set(i, { ...sheet.rowDefs.get(i), hidden })
}

export function groupRows(sheet: Sheet, startRow: number, endRow: number, level: number = 1): void {
  valid(endRow, 1, limit("row") + 1)
  valid(startRow, endRow - startRow + 1, limit("row") + 1)
  sheet.rowDefs ??= new Map()
  for (let i = startRow; i <= endRow; i++)
    sheet.rowDefs.set(i, { ...sheet.rowDefs.get(i), outlineLevel: level })
}

export function hideColumns(
  sheet: Sheet,
  startCol: number,
  count: number,
  hidden: boolean = true,
): void {
  valid(startCol, count, limit("col") + 1)
  if (sheet.columns) {
    mutable(sheet.columns)
    for (let i = startCol; i < Math.min(sheet.columns.length, startCol + count); i++)
      mutable(sheet.columns[i])
  }
  fillColumns(sheet, startCol + count)
  const columns = sheet.columns!
  for (let i = startCol; i < startCol + count; i++) columns[i].hidden = hidden
}

export function copyRange(
  sheet: Sheet,
  sourceRange: RangeLike,
  targetStart: { startRow: number; startCol: number } | string,
): void {
  const paste = pasteBounds(sourceRange, targetStart)
  if (!paste) return
  mutable(sheet)
  const draft = { ...sheet }
  for (const field of fields) {
    const apply = features[field]?.paste
    if (sheet[field] === undefined || !apply) continue
    if (field === "dataValidations" || field === "conditionalRules")
      Object.assign(draft, { [field]: structuredClone(sheet[field]) })
    apply(draft, paste)
  }
  pasteCells(draft, paste)
  Object.assign(sheet, draft)
}

export function cloneSheet(sheet: Sheet, newName: string): Sheet {
  const copy = cloneGrid(sheet, newName)
  for (const field of fields) {
    if (field === "cells" || field in copy || sheet[field] === undefined) continue
    const clone = features[field]?.clone
    if (clone) clone(sheet, copy)
    else Object.assign(copy, { [field]: structuredClone(sheet[field]) })
  }
  if (sheet.name !== newName) prepare(copy, references(sheet.name, false, newName))()
  return copy
}

export function copySheetToWorkbook(
  sourceSheet: Sheet,
  targetWorkbook: Workbook,
  newName?: string,
): void {
  targetWorkbook.sheets.push(cloneSheet(sourceSheet, newName ?? sourceSheet.name))
}

export function moveSheet(workbook: Workbook, fromIndex: number, toIndex: number): void {
  mutable(workbook)
  mutable(workbook.sheets)
  valid(fromIndex, 1, workbook.sheets.length)
  valid(toIndex, 1, workbook.sheets.length)
  if (fromIndex === toIndex) return
  const { sheets, activeSheet } = workbook
  const active = activeSheet === undefined ? undefined : sheets[activeSheet]
  const [sheet] = sheets.splice(fromIndex, 1)
  sheets.splice(toIndex, 0, sheet)
  if (active) workbook.activeSheet = sheets.indexOf(active)
}

export function removeSheet(workbook: Workbook, index: number): void {
  mutable(workbook.sheets)
  valid(index, 1, workbook.sheets.length)
  dependents(workbook, workbook.sheets[index])()
  workbook.sheets.splice(index, 1)
  if (workbook.activeSheet === index)
    workbook.activeSheet = Math.max(0, Math.min(index, workbook.sheets.length - 1))
  else if (workbook.activeSheet !== undefined && workbook.activeSheet > index)
    workbook.activeSheet--
}

type Predicate = CellValue | RegExp | ((value: CellValue, row: number, col: number) => boolean)
type Hit = { row: number; col: number; value: CellValue }

function matches(
  sheet: Sheet,
  find: Predicate,
  visit: (value: CellValue, row: number, col: number) => void,
): void {
  function test(value: CellValue, row: number, col: number) {
    if (find instanceof RegExp) {
      find.lastIndex = 0
      if (typeof value !== "string" || !find.test(value)) return
      find.lastIndex = 0
    } else if (typeof find === "function" ? !find(value, row, col) : value !== find) return
    visit(value, row, col)
  }
  if (!sheet.rows.length && sheet.cells) {
    for (const [key, cell] of sheet.cells) {
      const comma = key.indexOf(",")
      test(cell.value, Number(key.slice(0, comma)), Number(key.slice(comma + 1)))
    }
  } else {
    for (let r = 0; r < sheet.rows.length; r++) {
      const row = sheet.rows[r]
      for (let c = 0; c < row.length; c++) test(row[c] ?? null, r, c)
    }
  }
}

export function findCells(sheet: Sheet, predicate: Predicate): Hit[] {
  const result: Hit[] = []
  matches(sheet, predicate, (value, row, col) => result.push({ row, col, value }))
  return result
}

export function replaceCells(sheet: Sheet, find: CellValue | RegExp, replace: CellValue): number {
  let count = 0
  matches(sheet, find, (value, row, col) => {
    const next =
      find instanceof RegExp && typeof replace === "string"
        ? (value as string).replace(find, replace)
        : replace
    if (sheet.rows.length) sheet.rows[row][col] = next
    const cell = sheet.cells?.get(`${row},${col}`)
    if (cell) cell.value = next
    count++
  })
  return count
}
