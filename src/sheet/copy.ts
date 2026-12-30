import type { Sheet, Cell, CellValue, MergeRange } from "../_types"
import { isInRange, parseCellRef, toRange, type RangeLike } from "../cell-utils"
import { cloneCellStyle } from "../_style"
import { CALC_ALWAYS, type Kept } from "../_kept"
import { carryOpenedValues, rowValueAt } from "../_opened-values"
import { InvalidArgumentError } from "../errors"
import { MAX_COL_INDEX, MAX_ROW_INDEX } from "../limits"
import { mutable, offsetFormula, masters, unshare, type Master } from "./grid"

export interface Paste {
  source: MergeRange
  target: MergeRange
  dr: number
  dc: number
}

function cloneValue(value: CellValue): CellValue {
  return value instanceof Date ? new Date(value.getTime()) : value
}

function cloneCell(
  cell: Cell,
  rowValue: CellValue | undefined,
  rowCopy: CellValue | undefined,
): Cell {
  const value =
    rowCopy instanceof Date && cell.value === rowValue ? rowCopy : cloneValue(cell.value)
  const result: Cell = { value, type: cell.type }
  if (cell.style) result.style = cloneCellStyle(cell.style)
  if ((cell as Kept<Cell>)[CALC_ALWAYS]) (result as Kept<Cell>)[CALC_ALWAYS] = true
  if (cell.checkbox !== undefined) result.checkbox = cell.checkbox
  if (cell.formula !== undefined) result.formula = cell.formula
  if (cell.formulaResult !== undefined) {
    const cache = cell.formulaResult
    if (cache instanceof Date && cache === cell.value) result.formulaResult = value
    else if (rowCopy instanceof Date && cache === rowValue) result.formulaResult = rowCopy
    else result.formulaResult = cloneValue(cache)
  }
  if (cell.formulaResultType !== undefined) result.formulaResultType = cell.formulaResultType
  if (cell.formulaType !== undefined) result.formulaType = cell.formulaType
  if (cell.formulaSharedIndex !== undefined) result.formulaSharedIndex = cell.formulaSharedIndex
  if (cell.formulaRef !== undefined) result.formulaRef = cell.formulaRef
  if (cell.formulaDataTable !== undefined) result.formulaDataTable = { ...cell.formulaDataTable }
  if (cell.formulaDynamic !== undefined) result.formulaDynamic = cell.formulaDynamic
  if (cell.cellImage !== undefined) result.cellImage = cell.cellImage
  if (cell.richText) result.richText = structuredClone(cell.richText)
  if (cell.hyperlink) result.hyperlink = { ...cell.hyperlink }
  if (cell.comment) result.comment = structuredClone(cell.comment)
  carryOpenedValues(cell, rowValue, result)
  return result
}

export function cloneGrid(sheet: Sheet, newName: string): Sheet {
  const rows = sheet.rows.map((row) => row.map(cloneValue))
  const cloned: Sheet = { name: newName, rows }
  if (sheet.cells?.size) {
    cloned.cells = new Map()
    for (const [key, cell] of sheet.cells) {
      const value = rowValueAt(sheet.rows, key)
      cloned.cells.set(
        key,
        cloneCell(cell, value, value instanceof Date ? rowValueAt(rows, key) : undefined),
      )
    }
  }
  return cloned
}

function copyOffset(start: number, end: number, target: number, max: number): number {
  const offset = target - start
  if (
    !Number.isInteger(start) ||
    !Number.isInteger(end) ||
    !Number.isInteger(target) ||
    start < 0 ||
    end < start ||
    end > max ||
    target < 0 ||
    end + offset > max
  ) {
    throw new InvalidArgumentError("Copy source and destination must fit within the sheet grid")
  }
  return offset
}

export function pasteBounds(
  sourceRange: RangeLike,
  targetStart: { startRow: number; startCol: number } | string,
): Paste | undefined {
  const source = toRange(sourceRange)
  const target =
    typeof targetStart === "string"
      ? (({ row, col }) => ({ startRow: row, startCol: col }))(parseCellRef(targetStart))
      : targetStart

  const dr = copyOffset(source.startRow, source.endRow, target.startRow, MAX_ROW_INDEX)
  const dc = copyOffset(source.startCol, source.endCol, target.startCol, MAX_COL_INDEX)

  if (!dr && !dc) return
  return {
    source,
    target: { ...target, endRow: source.endRow + dr, endCol: source.endCol + dc },
    dr,
    dc,
  }
}

export function pasteCells(sheet: Sheet, paste: Paste): void {
  const { rows, cells } = sheet
  if (!cells) return copyGridCells(sheet, paste)
  const { source, target, dr, dc } = paste
  const copies = new Map<string, Cell>()
  const removed: string[] = []
  const overwritten = new Set<number>()
  let index: Map<number, Master> | undefined
  let dates: Map<string, Date> | undefined
  function remove(key: string, cell: Cell) {
    removed.push(key)
    if (cell.formulaType === "shared") overwritten.add(cell.formulaSharedIndex!)
  }
  function copy(key: string, cell: Cell, row: number, col: number) {
    const dest = `${row + dr},${col + dc}`
    const value = rows[row]?.[col]
    const date = value instanceof Date ? new Date(value.getTime()) : undefined
    if (date) (dates ??= new Map()).set(dest, date)
    const next = cloneCell(cell, value, date)
    if (next.formulaType === "shared") {
      const master = (index ??= masters(cells!)).get(next.formulaSharedIndex!)
      if (master) unshare(next, key, master)
    }
    offsetFormula(next, dr, dc)
    copies.set(dest, next)
  }
  if ((source.endRow - source.startRow + 1) * (source.endCol - source.startCol + 1) <= cells.size) {
    for (let row = source.startRow; row <= source.endRow; row++)
      for (let col = source.startCol; col <= source.endCol; col++) {
        const key = `${row},${col}`,
          dest = `${row + dr},${col + dc}`
        const src = cells.get(key),
          dst = cells.get(dest)
        if (src) copy(key, src, row, col)
        if (dst) remove(dest, dst)
      }
  } else {
    for (const [key, cell] of cells) {
      const comma = key.indexOf(",")
      const row = Number(key.slice(0, comma)),
        col = Number(key.slice(comma + 1))
      if (isInRange(row, col, source)) copy(key, cell, row, col)
      if (isInRange(row, col, target)) remove(key, cell)
    }
  }
  if (overwritten.size && removed.length < cells.size) {
    for (const [key, cell] of cells) {
      if (cell.formulaType !== "shared" || !overwritten.has(cell.formulaSharedIndex!)) continue
      const comma = key.indexOf(",")
      if (isInRange(parseInt(key, 10), Number(key.slice(comma + 1)), target)) continue
      const master = (index ??= masters(cells)).get(cell.formulaSharedIndex!)
      if (!master) continue
      mutable(cell)
      const next = { ...cell }
      unshare(next, key, master)
      carryOpenedValues(cell, rowValueAt(rows, key), next)
      copies.set(key, next)
    }
  }
  if (rows.length) copyGridCells(sheet, paste, dates)
  for (const key of removed) cells.delete(key)
  for (const [key, cell] of copies) cells.set(key, cell)
}

export function pasteMerges(sheet: Sheet, { source, target, dr, dc }: Paste): void {
  if (sheet.merges?.length) {
    const single = source.startRow === source.endRow && source.startCol === source.endCol
    const kept: MergeRange[] = []
    const copies: MergeRange[] = []
    for (const merge of sheet.merges) {
      if (
        merge.endRow < target.startRow ||
        merge.startRow > source.endRow + dr ||
        merge.endCol < target.startCol ||
        merge.startCol > source.endCol + dc ||
        (single && merge.startRow === target.startRow && merge.startCol === target.startCol)
      )
        kept.push(merge)
      if (
        merge.startRow >= source.startRow &&
        merge.endRow <= source.endRow &&
        merge.startCol >= source.startCol &&
        merge.endCol <= source.endCol
      ) {
        copies.push({
          startRow: merge.startRow + dr,
          startCol: merge.startCol + dc,
          endRow: merge.endRow + dr,
          endCol: merge.endCol + dc,
        })
      }
    }
    sheet.merges = kept.concat(copies)
  }
}

function copyGridCells(sheet: Sheet, paste: Paste, dates?: Map<string, Date>): void {
  const { source, target } = paste
  const rowCount = source.endRow - source.startRow + 1
  const colCount = source.endCol - source.startCol + 1

  const { rows } = sheet
  mutable(rows)
  for (let i = target.startRow; i <= target.endRow && i < rows.length; i++)
    if (rows[i]) mutable(rows[i])
  const targetEndRow = target.startRow + rowCount - 1
  const targetEndCol = target.startCol + colCount - 1

  const seen = new Set<CellValue[]>()
  for (let r = source.startRow; r <= source.endRow && r < rows.length; r++) {
    if (r < target.startRow || r > targetEndRow) seen.add(rows[r])
  }
  for (let r = target.startRow; r <= targetEndRow && r < rows.length; r++) {
    const row = rows[r]
    if (!row) rows[r] = []
    else if (seen.has(row)) rows[r] = row.slice()
    else seen.add(row)
  }
  while (rows.length <= targetEndRow) rows.push([])

  const down = target.startRow > source.startRow
  const right = target.startCol > source.startCol
  for (let i = 0; i < rowCount; i++) {
    const r = down ? rowCount - 1 - i : i
    const srcRow = source.startRow + r
    const tgtRow = target.startRow + r
    const from = rows[srcRow]
    const to = rows[tgtRow]
    while (to.length <= targetEndCol) to.push(null)
    for (let j = 0; j < colCount; j++) {
      const c = right ? colCount - 1 - j : j
      const srcCol = source.startCol + c
      const tgtCol = target.startCol + c
      const value = from && srcCol < from.length ? from[srcCol] : null
      to[tgtCol] = dates?.get(`${tgtRow},${tgtCol}`) ?? cloneValue(value)
    }
  }
}
