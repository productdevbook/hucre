import { reconcileRowEdit } from "../_opened-values"
import { EXCEL_ERRORS } from "./worksheet-codes"
import type {
  Cell,
  CellType,
  CellValue,
  CellStyle,
  ColumnDef,
  ColumnRange,
  DataTableFormula,
  Hyperlink,
  HyperlinkValue,
  RichTextRun,
  RowDef,
  WriteSheet,
} from "../_types"
import { validateRowIndex } from "../_validate"
import { AUTO_HEIGHT, CALC_ALWAYS, type Kept } from "../_kept"
import { isHyperlinkValue } from "./hyperlink"
import { overrideRows } from "./cell-overrides"
import { toCellValue } from "../_inline-cells"
import { computeTableRange } from "./derived-ranges"
import { totalRowCells, type TotalRowCell } from "./table-writer"

// ── Resolved Cell Data ─────────────────────────────────────────────

/**
 * One cell, with everything the serializer needs already worked out.
 *
 * The streaming writers use this shape too.
 */
export interface ResolvedCell {
  value: CellValue
  /**
   * `"string"` writes a string equal to an error token as text. Any other
   * type, or none, leaves that string an error cell.
   */
  type?: CellType
  style?: CellStyle
  checkbox?: boolean
  formula?: string
  formulaResult?: CellValue
  formulaResultType?: "error"
  formulaType?: "shared" | "array" | "dataTable"
  formulaSharedIndex?: number
  formulaRef?: string
  formulaDataTable?: DataTableFormula
  formulaDynamic?: boolean
  [CALC_ALWAYS]?: true
  richText?: RichTextRun[]
  hyperlink?: Hyperlink
}

// ── Rich data-row values ───────────────────────────────────────────

/** Convert a {@link HyperlinkValue} to the internal {@link Hyperlink} shape. */
function toHyperlink(hv: HyperlinkValue): Hyperlink {
  const internal = hv.hyperlink.startsWith("#")
  const h: Hyperlink = internal
    ? { target: "", location: hv.hyperlink.slice(1), display: hv.text }
    : { target: hv.hyperlink, display: hv.text }
  if (hv.tooltip !== undefined) h.tooltip = hv.tooltip
  return h
}

/**
 * The default cell style of a column, for a cell with no style of its own and
 * no row format. An entry of `columns` decides its column; otherwise the
 * first range covering it does. `columns` is read on every call, so an edit to
 * it shows; only the range result is cached, by interval and not expanded per
 * column. See #651.
 */
export function columnStyleLookup(
  columns: ColumnDef[] | undefined,
  ranges: ColumnRange[] | undefined,
): (col: number) => CellStyle | undefined {
  if (!ranges || ranges.length === 0) return (col) => columnCellStyle(columns?.[col])
  const cache = new Map<number, CellStyle | undefined>()
  return (col) => {
    const def = columns?.[col]
    if (def) return columnCellStyle(def)
    if (!cache.has(col)) {
      cache.set(col, ranges.find((r) => r.start <= col && col <= r.end)?.style)
    }
    return cache.get(col)
  }
}

/** True when a row definition asks for anything at all. */
export function hasRowAttributes(rowDef?: RowDef): boolean {
  return (
    rowDef !== undefined &&
    (rowDef.height !== undefined ||
      Boolean(rowDef.hidden) ||
      Boolean(rowDef.outlineLevel) ||
      Boolean(rowDef.collapsed) ||
      rowDef.style !== undefined ||
      (rowDef as Kept<RowDef>)[AUTO_HEIGHT] !== undefined)
  )
}

// ── Row Resolution ─────────────────────────────────────────────────

/**
 * The default cell style a column contributes to every cell beneath it.
 * `numFmt` is folded into the style object, but an explicit
 * `style.numFmt` wins — it is the more specific of the two spellings.
 *
 * A cell's own style *replaces* this (and a row's) as a whole; it is never
 * layered over it. In a file a cell's `xf` is complete and self-contained,
 * so a bold cell in a currency column is a third xf that holds both, and a
 * caller who wants both says both. `writeXlsx` and `writeXlsxStream` both
 * resolve a cell as own, else row, else this, so one input gives one xf in
 * either. The stream writer used to graft the column's `numFmt` onto an
 * own style that had none. See #616.
 */
export function columnCellStyle(col: ColumnDef | undefined): CellStyle | undefined {
  if (!col) return undefined
  if (col.numFmt && !col.style?.numFmt) return { ...col.style, numFmt: col.numFmt }
  return col.style
}

function cellTypeOf(value: CellValue): CellType {
  if (value === null) return "empty"
  if (value instanceof Date) return "date"
  if (typeof value === "string") return EXCEL_ERRORS.has(value) ? "error" : "string"
  return typeof value === "number" ? "number" : "boolean"
}

interface ResolvedRow {
  index: number
  row?: Array<ResolvedCell | null>
}

/** Index only the exceptions to the row source. In particular a single
 * override in A1048576 must not allocate a million intermediate arrays. */
export function* resolveRows(sheet: WriteSheet): Generator<ResolvedRow> {
  const columnStyle = columnStyleLookup(sheet.columns, sheet.columnRanges)
  const columns = sheet.columns ?? []
  const data = sheet.columns && sheet.data
  const keys = data ? columns.map((col) => col.key) : []
  const header = data && columns.some((col) => col.header) ? 1 : 0
  const count = data ? data.length + header : (sheet.rows?.length ?? 0)

  if (count) validateRowIndex(count - 1)
  const overrides = overrideRows(sheet.cells)
  let next = overrides.next().value
  const totals = new Map<number, TotalRowCell[]>()
  const trailing = new Set<number>()
  for (const table of sheet.tables ?? []) {
    const range = table.range ?? computeTableRange(table, sheet)
    for (const total of totalRowCells(table, range)) {
      if (!totals.has(total.row)) totals.set(total.row, [])
      totals.get(total.row)!.push(total)
      if (total.row >= count) trailing.add(total.row)
    }
  }
  if (sheet.rowDefs) {
    for (const [r, def] of sheet.rowDefs) {
      validateRowIndex(r)
      if (r >= count && hasRowAttributes(def)) trailing.add(r)
    }
  }

  function resolve(r: number): ResolvedRow {
    const edits = next?.index === r ? next.edits : undefined
    if (edits) next = overrides.next().value
    const rowFormat = sheet.rowDefs?.get(r)?.style
    const row: Array<ResolvedCell | null> = []
    if (r >= count) {
      if (!edits && !totals.has(r)) return { index: r }
    } else if (r < header) {
      for (const col of columns) {
        row.push({ value: col.header ?? col.key ?? null, style: rowFormat ?? col.style })
      }
    } else if (data) {
      const obj = data[r - header]
      for (let c = 0; c < keys.length; c++) {
        const key = keys[c]
        const raw = key !== undefined ? (obj[key] ?? null) : null
        const style = rowFormat ?? columnStyle(c)
        row.push(
          isHyperlinkValue(raw)
            ? { value: raw.text, style, hyperlink: toHyperlink(raw) }
            : { value: raw, style },
        )
      }
    } else {
      const values = sheet.rows![r]
      for (let c = 0; c < values.length; c++) {
        const value = toCellValue(values[c]!)
        const style = rowFormat ?? columnStyle(c)
        row.push(style ? { value, style } : { value })
      }
    }

    if (edits) {
      for (const { col: c, cell: source } of edits) {
        const existing = row[c]
        const cellOverride = reconcileRowEdit(source, existing?.value)
        row[c] = {
          value: cellOverride.value ?? existing?.value ?? null,
          type: cellOverride.type ?? existing?.type,
          style: cellOverride.style ?? existing?.style ?? rowFormat,
          checkbox: cellOverride.checkbox ?? existing?.checkbox,
          formula: cellOverride.formula ?? existing?.formula,
          formulaResult: cellOverride.formulaResult ?? existing?.formulaResult,
          formulaResultType: cellOverride.formulaResultType ?? existing?.formulaResultType,
          formulaType: cellOverride.formulaType ?? existing?.formulaType,
          formulaSharedIndex: cellOverride.formulaSharedIndex ?? existing?.formulaSharedIndex,
          formulaRef: cellOverride.formulaRef ?? existing?.formulaRef,
          formulaDataTable: cellOverride.formulaDataTable ?? existing?.formulaDataTable,
          formulaDynamic: cellOverride.formulaDynamic ?? existing?.formulaDynamic,
          [CALC_ALWAYS]: (cellOverride as Kept<Cell>)[CALC_ALWAYS],
          richText: cellOverride.richText ?? existing?.richText,
          hyperlink: cellOverride.hyperlink ?? existing?.hyperlink,
        }
        if (cellOverride !== source) {
          // An explicit clear must not fall back to the row's old value.
          if (cellOverride.value === null) row[c].value = null
          if (cellOverride.value !== source.value) row[c].type = cellTypeOf(cellOverride.value!)
        }
      }
    }
    // A total formula must not replace a caller's value or a cached result
    // from an edited workbook. Explicit overrides have already been applied.
    const totalCells = totals.get(r)
    if (totalCells) {
      for (const total of totalCells) {
        const existing = row[total.col]
        if (
          existing &&
          (existing.value != null || existing.formula !== undefined || existing.richText)
        ) {
          continue
        }
        row[total.col] = { ...existing, value: total.value ?? null, formula: total.formula }
      }
    }
    return { index: r, row }
  }

  for (let r = 0; r < count; r++) yield resolve(r)
  // Merge metadata-only rows and overrides without materializing gaps.
  for (const r of [...trailing].sort((a, b) => a - b)) {
    while (next && next.index < r) yield resolve(next.index)
    yield resolve(r)
  }
  while (next) yield resolve(next.index)
}
