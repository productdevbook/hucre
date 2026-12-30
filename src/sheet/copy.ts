import type { Sheet, Cell, CellValue, MergeRange } from "../_types"
import { isInRange, parseCellRef, toRange, type RangeLike } from "../cell-utils"
import { cloneCellStyle } from "../_style"
import { carryOpenedValues, rowValueAt } from "../_opened-values"
import { InvalidArgumentError } from "../errors"
import { MAX_COL_INDEX, MAX_ROW_INDEX } from "../limits"
import { expandShared, offsetFormula, masters, unshare, type Master } from "./grid"

export interface Paste {
  source: MergeRange
  masters?: Map<number, Master>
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
  if (sheet.cells && !sheet.rows.length) copySparseCells(sheet.cells, paste)
  else copyGridCells(sheet, paste)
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

function pasteCell(
  cells: Map<string, Cell>,
  paste: Paste,
  src: string,
  dst: string,
  value?: CellValue,
  copied?: CellValue,
): void {
  const previous = cells.get(dst)
  if (previous?.formulaType === "shared") expandShared(cells, previous.formulaSharedIndex)
  const cell = cells.get(src)
  if (cell) cells.set(dst, translatedCell(cells, paste, src, cell, value, copied))
  else cells.delete(dst)
}

function translatedCell(
  cells: Map<string, Cell>,
  paste: Paste,
  src: string,
  cell: Cell,
  value?: CellValue,
  copied?: CellValue,
): Cell {
  const copy = cloneCell(cell, value, copied)
  if (copy.formulaType === "shared") {
    const index = (paste.masters ??= masters(cells))
    const master = index.get(copy.formulaSharedIndex!)
    if (master) unshare(copy, src, master)
  }
  offsetFormula(copy, paste.dr, paste.dc)
  return copy
}

function copySparseCells(cells: Map<string, Cell>, paste: Paste): void {
  const { source, dr, dc } = paste
  const height = source.endRow - source.startRow + 1
  const width = source.endCol - source.startCol + 1
  if (height * width <= cells.size) {
    for (let i = 0; i < height; i++) {
      const row = dr > 0 ? source.endRow - i : source.startRow + i
      for (let j = 0; j < width; j++) {
        const col = dc > 0 ? source.endCol - j : source.startCol + j
        const key = `${row + dr},${col + dc}`
        pasteCell(cells, paste, `${row},${col}`, key)
      }
    }
    return
  }

  const copies = new Map<string, Cell>()
  for (const [key, cell] of cells) {
    const comma = key.indexOf(",")
    const row = Number(key.slice(0, comma))
    const col = Number(key.slice(comma + 1))
    if (isInRange(row, col, source)) {
      const dest = `${row + dr},${col + dc}`
      copies.set(dest, translatedCell(cells, paste, key, cell))
    }
    if (isInRange(row - dr, col - dc, source)) {
      if (cell.formulaType === "shared") expandShared(cells, cell.formulaSharedIndex)
      cells.delete(key)
    }
  }
  for (const [key, copy] of copies) cells.set(key, copy)
}

function copyGridCells(sheet: Sheet, paste: Paste): void {
  const { source, target } = paste
  const rowCount = source.endRow - source.startRow + 1
  const colCount = source.endCol - source.startCol + 1

  const { rows, cells } = sheet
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
      const copied = cloneValue(value)
      to[tgtCol] = copied
      if (!cells) continue
      const key = `${tgtRow},${tgtCol}`
      pasteCell(cells, paste, `${srcRow},${srcCol}`, key, value, copied)
    }
  }
}
