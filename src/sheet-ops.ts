import type { Sheet, Workbook, CellValue } from "./_types"
import type { RangeLike } from "./cell-utils"
import { InvalidArgumentError } from "./errors"
import { features } from "./sheet/features"
import { references, type Shift, type Rewrite } from "./sheet/shift"
import { checkGrid, columnAt } from "./sheet/grid"
import { cloneGrid, pasteBounds } from "./sheet/copy"

const fields = Object.keys(features) as (keyof Sheet)[]

function update(sheet: Sheet, change: Rewrite, s?: Shift) {
  for (const field of fields) {
    const feature = features[field]
    if (!feature || sheet[field] === undefined) continue
    if (s) feature.shift?.(sheet, s, change)
    if (sheet[field] !== undefined) feature.refs?.(sheet, change, s)
  }
}

function dependents(book: Workbook, sheet: Sheet, s?: Shift) {
  const { name } = sheet
  const qualified = references(name, false, s)
  const local = references(name, true, s)
  for (const other of book.sheets) if (other !== sheet) update(other, qualified)
  if (!s && book.namedRanges) book.namedRanges = book.namedRanges.filter((n) => n.scope !== name)
  for (const n of book.namedRanges ?? []) {
    const change = n.scope === name ? local : qualified
    n.range = change(n.range)
    if (n.baseCell) n.baseCell = change(n.baseCell)
  }
  for (const cache of book.pivotCaches ?? []) {
    if (cache.sourceRef && (!cache.sourceType || cache.sourceType === "worksheet")) {
      cache.sourceRef = (cache.sourceSheet === name ? local : qualified)(cache.sourceRef)
    }
  }
}

function apply(sheet: Sheet, s: Shift, book?: Workbook) {
  checkGrid(sheet, s)
  update(sheet, references(sheet.name, true, s), s)
  if (book) dependents(book, sheet, s)
}

export function insertRows(
  sheet: Sheet,
  rowIndex: number,
  count: number,
  workbook?: Workbook,
): void {
  if (count > 0) apply(sheet, { axis: "row", at: rowIndex, delta: count }, workbook)
}

export function deleteRows(
  sheet: Sheet,
  rowIndex: number,
  count: number,
  workbook?: Workbook,
): void {
  if (count > 0) apply(sheet, { axis: "row", at: rowIndex, delta: -count }, workbook)
}

export function insertColumns(
  sheet: Sheet,
  colIndex: number,
  count: number,
  workbook?: Workbook,
): void {
  if (count > 0) apply(sheet, { axis: "col", at: colIndex, delta: count }, workbook)
}

export function deleteColumns(
  sheet: Sheet,
  colIndex: number,
  count: number,
  workbook?: Workbook,
): void {
  if (count > 0) apply(sheet, { axis: "col", at: colIndex, delta: -count }, workbook)
}

// toIndex is in the original, pre-cut coordinate space.
export function moveRows(
  sheet: Sheet,
  fromIndex: number,
  count: number,
  toIndex: number,
  workbook?: Workbook,
): void {
  if (count <= 0 || (fromIndex <= toIndex && toIndex <= fromIndex + count)) return
  const to = toIndex > fromIndex ? toIndex - count : toIndex
  apply(sheet, { axis: "row", at: fromIndex, delta: -count, to }, workbook)
}

export function sortRows(sheet: Sheet, colIndex: number, order?: "asc" | "desc"): void {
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
  sheet.rowDefs ??= new Map()
  for (let i = startRow; i < startRow + count; i++)
    sheet.rowDefs.set(i, { ...sheet.rowDefs.get(i), hidden })
}

export function groupRows(sheet: Sheet, startRow: number, endRow: number, level: number = 1): void {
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
  const columns = (sheet.columns ??= [])
  while (columns.length < startCol + count) columns.push(columnAt(sheet, columns.length))
  for (let i = startCol; i < startCol + count; i++) columns[i].hidden = hidden
}

export function copyRange(
  sheet: Sheet,
  sourceRange: RangeLike,
  targetStart: { startRow: number; startCol: number } | string,
): void {
  const paste = pasteBounds(sourceRange, targetStart)
  if (paste)
    for (const field of fields)
      if (sheet[field] !== undefined) features[field]?.paste?.(sheet, paste)
}

export function cloneSheet(sheet: Sheet, newName: string): Sheet {
  const copy = cloneGrid(sheet, newName)
  for (const field of fields) {
    if (field === "cells" || field in copy || sheet[field] === undefined) continue
    const clone = features[field]?.clone
    if (clone) clone(sheet, copy)
    else Object.assign(copy, { [field]: structuredClone(sheet[field]) })
  }
  if (sheet.name !== newName) update(copy, references(sheet.name, false, newName))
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
  if (fromIndex === toIndex) return
  const { sheets, activeSheet } = workbook
  const active = activeSheet === undefined ? undefined : sheets[activeSheet]
  const [sheet] = sheets.splice(fromIndex, 1)
  sheets.splice(toIndex, 0, sheet)
  if (active) workbook.activeSheet = sheets.indexOf(active)
}

export function removeSheet(workbook: Workbook, index: number): void {
  const [sheet] = workbook.sheets.splice(index, 1)
  if (sheet) dependents(workbook, sheet)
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
