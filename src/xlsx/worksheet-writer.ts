// ── Worksheet XML Writer ─────────────────────────────────────────────
// Generates xl/worksheets/sheetN.xml for an XLSX package.

import { toRanges } from "../cell-utils"
import type {
  AutoFilter,
  AutoFilterColumn,
  RowDef,
  WriteSheet,
  CellType,
  CellValue,
  CellStyle,
  ColumnDef,
  ColumnRange,
  ConditionalRule,
  DataValidation,
  SheetProtection,
  PageSetup,
  PageMargins,
  HeaderFooter,
  PaperSize,
  PaperSizeName,
  RichTextRun,
  FontStyle,
  Color,
  Sparkline,
  Hyperlink,
  HyperlinkValue,
  DataTableFormula,
} from "../_types"
import type { StylesCollector } from "./styles-writer"
import { dateToSerial } from "../_date"
import { isHyperlinkValue } from "./hyperlink"
import { xmlDocument, xmlElement, xmlSelfClose, xmlEscape, xmlTextElement } from "../xml/writer"
import { calculateColumnWidth } from "./auto-width"
import { DYNAMIC_ARRAY_CM } from "./metadata"
import { addFuturePrefixes } from "./formula-prefix"
import { writePasswordDigest } from "./password"
import { validateColumnIndex } from "../_validate"
import { toCellValue } from "../_inline-cells"
import { InvalidArgumentError } from "../errors"
import { computeTableRange } from "./derived-ranges"
import { totalRowCells } from "./table-writer"

// ── Column Width ──────────────────────────────────────────────────

/**
 * The `<col width>` for a column that has a `<col>` but no width of its
 * own: Windows Excel's default for Calibri 11, 8.43 characters shown.
 *
 * `width` is optional in the schema, but Excel reads a `<col>` without it
 * as zero wide, so a column given only a style or an outline level came
 * out hidden. Excel itself always writes one, even for a column that only
 * has a format. See #603.
 */
export const DEFAULT_COL_WIDTH = 9.140625

// ── Hyperlink Relationship ────────────────────────────────────────

export interface HyperlinkRelationship {
  id: string
  target: string
}

export interface WorksheetResult {
  xml: string
  /**
   * Character offset in {@link xml} where a `<drawing>` element belongs.
   *
   * The roundtrip has to insert one for a drawing it preserves rather
   * than generates, and the worksheet body is serialized before the rId
   * is known. This is the writer saying where, exactly, instead of the
   * caller searching the finished string for a tag to sit in front of.
   * See #474.
   */
  drawingInsertOffset: number
  hyperlinkRelationships: HyperlinkRelationship[]
  /** The rId used for the drawing reference (if sheet has images) */
  drawingRId: string | null
  /** The rId used for legacy drawing (VML) reference (if sheet has comments) */
  legacyDrawingRId: string | null
  /** The rId used for the comments file reference (if sheet has comments) */
  commentsRId: string | null
  /** Whether this sheet has comments */
  hasComments: boolean
  /** Table parts info: rId and global table index for each table */
  tables: Array<{ rId: string; globalTableIndex: number }>
  /** The rId used for the background image (picture) reference */
  pictureRId: string | null
  /**
   * Pivot table relationships emitted in the host sheet's rels file.
   * `globalPivotIndex` is the 1-based number used in the
   * `xl/pivotTables/pivotTableN.xml` path.
   */
  pivotTables: Array<{ rId: string; globalPivotIndex: number }>
  /**
   * Whether any cell was written with `cm`. The package must then ship
   * xl/metadata.xml, or the index points at nothing — see ./metadata.ts.
   */
  hasDynamicArray: boolean
}

const NS_SPREADSHEET = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
const NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

// ── Column Letter Conversion ───────────────────────────────────────

/** Convert a 0-based column index to an Excel column letter (A, B, ... Z, AA, AB, ...) */
/** One column's `<col>` attributes, minus `min`/`max`. */
export interface ColumnRun {
  index: number
  attrs: Record<string, string | number | boolean>
}

/**
 * Serialize per-column attributes as `<col>` elements, merging adjacent
 * columns whose attributes are identical into one `<col min max>`.
 *
 * The reader expands a range into one ColumnDef per column, so a template
 * with `<col min="2" max="16384" hidden="1"/>` came back out as 16,383
 * elements (#622). Merging also helps callers who set the same width on a
 * hundred columns. Only adjacent columns merge, and only when every
 * attribute matches, so what Excel sees is unchanged.
 */
export function coalesceColumns(runs: ColumnRun[]): string[] {
  return columnSpans(runs).map(spanElement)
}

/** A `<col>` as it will be written: 1-based `min`/`max` and the attributes after them. */
interface ColumnSpan {
  min: number
  max: number
  attrs: Record<string, string | number | boolean>
}

function spanElement(span: ColumnSpan): string {
  return xmlSelfClose("col", { min: span.min, max: span.max, ...span.attrs })
}

function columnSpans(runs: ColumnRun[]): ColumnSpan[] {
  const out: ColumnSpan[] = []
  let i = 0
  while (i < runs.length) {
    const first = runs[i]!
    const key = JSON.stringify(first.attrs)
    let last = first.index
    let j = i + 1
    while (
      j < runs.length &&
      runs[j]!.index === last + 1 &&
      JSON.stringify(runs[j]!.attrs) === key
    ) {
      last = runs[j]!.index
      j++
    }
    out.push({ min: first.index + 1, max: last + 1, attrs: first.attrs })
    i = j
  }
  return out
}

/** The parts of `min..max` that no interval in `taken` covers. */
function freeIntervals(min: number, max: number, taken: Array<[number, number]>) {
  const out: Array<[number, number]> = []
  let from = min
  for (const [a, b] of taken.sort((x, y) => x[0] - y[0])) {
    if (b < from) continue
    if (a > max) break
    if (a > from) out.push([from, a - 1])
    from = Math.max(from, b + 1)
    if (from > max) break
  }
  if (from <= max) out.push([from, max])
  return out
}

/**
 * Serialize `<col>` elements for per-column definitions and column ranges.
 * A column the per-column definitions emit wins over a range, which is split
 * around it, and the earlier of two ranges wins: Excel rejects a file whose
 * `<col>` elements overlap. See #651.
 */
export function serializeColumns(
  runs: ColumnRun[],
  ranges: ColumnRange[] | undefined,
  columns: ColumnDef[] | undefined,
  styles: StylesCollector,
  defaultColWidth?: number,
): string[] {
  const spans = columnSpans(runs)
  if (ranges && ranges.length > 0) {
    const taken = spans.map((s): [number, number] => [s.min, s.max])
    // An entry of `columns` claims its column even when it emits no <col>
    // (`{ hidden: false }`), the same way columnStyleLookup resolves it.
    columns?.forEach((def, i) => {
      if (def) taken.push([i + 1, i + 1])
    })
    for (const range of ranges) {
      validateColumnIndex(range.start)
      validateColumnIndex(range.end)
      if (range.end < range.start) {
        throw new InvalidArgumentError(
          `Column range ${range.start}..${range.end} ends before it starts`,
        )
      }
      const free = freeIntervals(range.start + 1, range.end + 1, taken)
      if (free.length === 0) continue
      for (const interval of free) taken.push(interval)
      const attrs = rangeAttributes(range, styles, defaultColWidth)
      if (!attrs) continue
      for (const [min, max] of free) spans.push({ min, max, attrs })
    }
    spans.sort((a, b) => a.min - b.min)
  }
  return spans.map(spanElement)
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

function rangeAttributes(
  range: ColumnRange,
  styles: StylesCollector,
  defaultColWidth: number | undefined,
): Record<string, string | number | boolean> | undefined {
  const styleId = range.style ? styles.addStyle(range.style) : 0
  if (
    range.width === undefined &&
    !range.hidden &&
    !range.outlineLevel &&
    !range.collapsed &&
    !range.autoWidth &&
    styleId === 0
  ) {
    return undefined
  }
  const attrs: Record<string, string | number | boolean> = {}
  if (range.width !== undefined) {
    attrs["width"] = range.width
    attrs["customWidth"] = true
  } else {
    attrs["width"] = defaultColWidth ?? DEFAULT_COL_WIDTH
  }
  if (styleId !== 0) attrs["style"] = styleId
  if (range.hidden) attrs["hidden"] = true
  if (range.outlineLevel) attrs["outlineLevel"] = range.outlineLevel
  if (range.collapsed) attrs["collapsed"] = true
  if (range.autoWidth) attrs["bestFit"] = true
  return attrs
}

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
/**
 * The `<row>` attributes a row definition asks for. Shared with the streaming
 * writers so a `RowDef` means the same thing whichever writer serialises it.
 */
export function rowAttributes(
  rowIndex: number,
  rowDef: RowDef | undefined,
  styles: StylesCollector,
): Record<string, string | number | boolean> {
  const attrs: Record<string, string | number | boolean> = { r: rowIndex + 1 }
  if (rowDef?.height !== undefined) {
    attrs["ht"] = rowDef.height
    attrs["customHeight"] = 1
  }
  if (rowDef?.hidden) attrs["hidden"] = 1
  if (rowDef?.outlineLevel) attrs["outlineLevel"] = rowDef.outlineLevel
  if (rowDef?.collapsed) attrs["collapsed"] = 1
  // §18.3.1.73: `s` is the row's format only when `customFormat` is 1 —
  // without it Excel ignores `s`. Index 0 is the default xf and needs
  // neither, as on `<col style>`; a row with no style is unchanged. See #601.
  if (rowDef?.style) {
    const styleId = styles.addStyle(rowDef.style)
    if (styleId !== 0) {
      attrs["s"] = styleId
      attrs["customFormat"] = 1
    }
  }
  return attrs
}

/** True when a row definition asks for anything at all. */
export function hasRowAttributes(rowDef?: RowDef): boolean {
  return (
    rowDef !== undefined &&
    (rowDef.height !== undefined ||
      Boolean(rowDef.hidden) ||
      Boolean(rowDef.outlineLevel) ||
      Boolean(rowDef.collapsed) ||
      rowDef.style !== undefined)
  )
}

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

// ── Shared Strings Collector ───────────────────────────────────────

export interface SharedStringsCollector {
  /** Get or add a string, return its index */
  add(value: string): number
  /** Get or add a rich string, return its index */
  addRich(runs: RichTextRun[]): number
  /** Get all strings in order. A rich string is its runs' text joined. */
  getAll(): string[]
  /** The `<r>` runs of each rich string, by index */
  getRich(): ReadonlyMap<number, string>
  /** Get count */
  count(): number
}

export function createSharedStrings(): SharedStringsCollector {
  const strings: string[] = []
  const indexMap = new Map<string, number>()
  // Rich strings are keyed by their serialized runs, in a map of their
  // own: "Bold normal" in bold and the plain "Bold normal" are different
  // entries, while two cells with equal runs share one. See #602.
  const richIndexMap = new Map<string, number>()
  const richXml = new Map<number, string>()

  function add(value: string): number {
    const existing = indexMap.get(value)
    if (existing !== undefined) return existing

    const idx = strings.length
    strings.push(value)
    indexMap.set(value, idx)
    return idx
  }

  function addRich(runs: RichTextRun[]): number {
    const xml = serializeRichTextRuns(runs).join("")
    const existing = richIndexMap.get(xml)
    if (existing !== undefined) return existing

    const idx = strings.length
    strings.push(runs.map((run) => run.text).join(""))
    richIndexMap.set(xml, idx)
    richXml.set(idx, xml)
    return idx
  }

  function getAll(): string[] {
    return strings
  }

  function getRich(): ReadonlyMap<number, string> {
    return richXml
  }

  function count(): number {
    return strings.length
  }

  return { add, addRich, getAll, getRich, count }
}

/** Generate xl/sharedStrings.xml */
export function writeSharedStringsXml(sharedStrings: SharedStringsCollector): string {
  const strings = sharedStrings.getAll()
  const count = strings.length

  if (count === 0) {
    return xmlDocument("sst", { xmlns: NS_SPREADSHEET, count: 0, uniqueCount: 0 }, "")
  }

  const rich = sharedStrings.getRich()
  const children: string[] = []
  for (let i = 0; i < count; i++) {
    // A rich `<si>` holds the same `<r>` runs as an inline `<is>`
    // (§18.4.8, §18.3.1.53).
    const runs = rich.get(i)
    children.push(xmlElement("si", undefined, runs ?? [xmlTextElement(strings[i])]))
  }

  return xmlDocument("sst", { xmlns: NS_SPREADSHEET, count, uniqueCount: count }, children)
}

// ── Resolved Cell Data ─────────────────────────────────────────────

/**
 * One cell, with everything the serializer needs already worked out.
 *
 * Exported because the streaming writers build these too — see
 * {@link serializeCell}.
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

// ── Default date format ────────────────────────────────────────────

const DEFAULT_DATE_FORMAT = "yyyy-mm-dd"

/**
 * The style a bare `Date` gets, as one object rather than one per cell.
 *
 * `serializeCell` used to build `{ ...style, numFmt: DEFAULT_DATE_FORMAT }`
 * fresh for every date cell, which defeated the xf identity cache #435
 * added: measured on the 100,000 x 12 benchmark, `registerXf` was called
 * 400,000 times — exactly the date-cell count — with **zero** identity
 * hits, to produce one xf. Every one of those paid for an object, a
 * seven-element key array, a join and a Map lookup.
 *
 * Sharing one frozen object makes the cache hit on the second date cell
 * and every one after it. See #472.
 */
const BARE_DATE_STYLE: CellStyle = Object.freeze({ numFmt: DEFAULT_DATE_FORMAT })

/**
 * Derived date styles for cells that *do* carry a style, keyed by that
 * style's identity — same reasoning, one step further out. A `WeakMap`
 * so a style object the caller drops does not keep an entry alive.
 */
const DATE_STYLE_CACHE = /* @__PURE__ */ new WeakMap<CellStyle, CellStyle>()

/**
 * Known Excel error value strings.
 *
 * The first eight are the ST_CellType `e` values ECMA-376 enumerates.
 * `#SPILL!` and `#CALC!` are the two errors dynamic arrays introduced —
 * they are not in the standard's list, but Excel stores them the same
 * way (`t="e"` with the literal text in `<v>`), and without them a
 * `#SPILL!` read out of a real workbook came back as a *shared string*
 * on the way in again, losing its error type entirely (#423).
 */
export const EXCEL_ERRORS: ReadonlySet<string> = new Set([
  "#VALUE!",
  "#REF!",
  "#N/A",
  "#NAME?",
  "#NULL!",
  "#DIV/0!",
  "#NUM!",
  "#GETTING_DATA",
  "#SPILL!",
  "#CALC!",
])

/**
 * Error tokens Excel stores with `t="e"` in a formula's cached result but
 * that are not in `EXCEL_ERRORS`. That set also decides whether a plain
 * string *value* is an error, so widening it would turn a cell holding the
 * text "#FIELD!" into an error cell; a cached result is already known to be
 * an error by `formulaResultType`, so it only needs the token to be valid.
 */
const EXTRA_CACHED_ERRORS = new Set([
  "#FIELD!",
  "#BLOCKED!",
  "#CONNECT!",
  "#UNKNOWN!",
  "#BUSY!",
  "#PYTHON!",
])

// ── Worksheet Writer ───────────────────────────────────────────────

/** Generate xl/worksheets/sheetN.xml along with any hyperlink relationships */
export function writeWorksheetXml(
  sheet: WriteSheet,
  styles: StylesCollector,
  sharedStrings: SharedStringsCollector,
  dateSystem?: "1900" | "1904",
  globalTableStartIndex?: number,
  inlineStrings?: boolean,
  globalPivotStartIndex?: number,
): WorksheetResult {
  const is1904 = dateSystem === "1904"

  // Resolve rows from data or rows
  const resolvedRows = resolveRows(sheet)
  const rowCount = resolvedRows.length

  // Calculate max column count
  let maxCols = 0
  for (const row of resolvedRows) {
    if (row.length > maxCols) maxCols = row.length
  }
  if (sheet.columns && sheet.columns.length > maxCols) {
    maxCols = sheet.columns.length
  }

  const parts: string[] = []

  // ── SheetPr (tab color, outlinePr, etc.) — must come first per OOXML spec ──
  {
    const sheetPrChildren: string[] = []
    if (sheet.view?.tabColor) {
      sheetPrChildren.push(xmlSelfClose("tabColor", serializeColorAttrs(sheet.view.tabColor)))
    }
    if (sheet.outlineProperties) {
      const outlineAttrs: Record<string, string | number | boolean> = {}
      if (sheet.outlineProperties.summaryBelow !== undefined) {
        outlineAttrs["summaryBelow"] = sheet.outlineProperties.summaryBelow ? 1 : 0
      }
      if (sheet.outlineProperties.summaryRight !== undefined) {
        outlineAttrs["summaryRight"] = sheet.outlineProperties.summaryRight ? 1 : 0
      }
      sheetPrChildren.push(xmlSelfClose("outlinePr", outlineAttrs))
    }
    // `<pageSetup fitToWidth>` alone does nothing in Excel — the scaling
    // mode is switched by this flag, and the fit counts are read only
    // once it is on. It also carries `fitToPage: true` on its own, which
    // previously emitted no XML whatsoever. See #407. Either count also
    // implies the flag; see `isFitToPage` (#596).
    if (sheet.pageSetup && isFitToPage(sheet.pageSetup)) {
      sheetPrChildren.push(xmlSelfClose("pageSetUpPr", { fitToPage: 1 }))
    }
    if (sheetPrChildren.length > 0) {
      parts.push(xmlElement("sheetPr", undefined, sheetPrChildren))
    }
  }

  // ── Dimension (OOXML spec: after sheetPr, before sheetViews) ──
  if (rowCount > 0 || maxCols > 0) {
    const endRow = rowCount > 0 ? rowCount - 1 : 0
    const endCol = maxCols > 0 ? maxCols - 1 : 0
    parts.push(xmlSelfClose("dimension", { ref: rangeRef(0, 0, endRow, endCol) }))
  }

  // ── SheetViews (freeze panes, view settings) ──
  const sheetViewParts: string[] = []

  if (sheet.freezePane) {
    const fp = sheet.freezePane
    const topLeftCell = cellRef(fp.rows ?? 0, fp.columns ?? 0)
    const paneAttrs: Record<string, string | number> = {}

    if (fp.columns && fp.columns > 0) {
      paneAttrs["xSplit"] = fp.columns
    }
    if (fp.rows && fp.rows > 0) {
      paneAttrs["ySplit"] = fp.rows
    }
    paneAttrs["topLeftCell"] = topLeftCell
    paneAttrs["state"] = "frozen"

    // Determine active pane
    const hasXSplit = fp.columns && fp.columns > 0
    const hasYSplit = fp.rows && fp.rows > 0

    if (hasXSplit && hasYSplit) {
      paneAttrs["activePane"] = "bottomRight"
    } else if (hasXSplit) {
      paneAttrs["activePane"] = "topRight"
    } else {
      paneAttrs["activePane"] = "bottomLeft"
    }

    sheetViewParts.push(xmlSelfClose("pane", paneAttrs))
  } else if (sheet.splitPane) {
    const sp = sheet.splitPane
    const paneAttrs: Record<string, string | number> = {}

    const hasXSplit = sp.xSplit !== undefined && sp.xSplit > 0
    const hasYSplit = sp.ySplit !== undefined && sp.ySplit > 0

    if (hasXSplit) {
      paneAttrs["xSplit"] = sp.xSplit!
    }
    if (hasYSplit) {
      paneAttrs["ySplit"] = sp.ySplit!
    }
    paneAttrs["topLeftCell"] = "A1"
    paneAttrs["state"] = "split"

    if (hasXSplit && hasYSplit) {
      paneAttrs["activePane"] = "bottomRight"
    } else if (hasXSplit) {
      paneAttrs["activePane"] = "topRight"
    } else {
      paneAttrs["activePane"] = "bottomLeft"
    }

    sheetViewParts.push(xmlSelfClose("pane", paneAttrs))
  }

  const viewAttrs: Record<string, string | number> = {
    workbookViewId: 0,
  }

  if (sheet.view) {
    if (sheet.view.showGridLines === false) viewAttrs["showGridLines"] = 0
    if (sheet.view.showRowColHeaders === false) viewAttrs["showRowColHeaders"] = 0
    if (sheet.view.zoomScale !== undefined) viewAttrs["zoomScale"] = sheet.view.zoomScale
    if (sheet.view.rightToLeft) viewAttrs["rightToLeft"] = 1
  }

  parts.push(
    xmlElement("sheetViews", undefined, [
      sheetViewParts.length > 0
        ? xmlElement("sheetView", viewAttrs, sheetViewParts)
        : xmlSelfClose("sheetView", viewAttrs),
    ]),
  )

  // ── SheetFormatPr ──
  // `defaultRowHeight` is required by the schema, so 15 — Excel's own
  // default — stands in when the sheet does not say. It used to be
  // hard-coded, which meant a file whose default was 24 lost it on the way
  // through. See #439 §X.
  const formatPrAttrs: Record<string, string | number> = {
    defaultRowHeight: sheet.defaultRowHeight ?? 15,
  }
  if (sheet.defaultRowHeight !== undefined) formatPrAttrs["customHeight"] = 1
  if (sheet.defaultColWidth !== undefined) formatPrAttrs["defaultColWidth"] = sheet.defaultColWidth
  parts.push(xmlSelfClose("sheetFormatPr", formatPrAttrs))

  // ── Columns ──
  if (
    (sheet.columns && sheet.columns.length > 0) ||
    (sheet.columnRanges && sheet.columnRanges.length > 0)
  ) {
    const colRuns: ColumnRun[] = []
    const columns = sheet.columns ?? []
    for (let i = 0; i < columns.length; i++) {
      const col = columns[i]

      // Calculate auto-width if requested and no explicit width is set
      let effectiveWidth = col.width
      if (col.autoWidth && effectiveWidth === undefined) {
        const columnValues: CellValue[] = []
        for (const row of resolvedRows) {
          if (row && i < row.length && row[i]) {
            columnValues.push(row[i]!.value)
          }
        }
        effectiveWidth = calculateColumnWidth(columnValues, {
          font: col.style?.font,
          numFmt: col.numFmt ?? col.style?.numFmt,
        })
      }

      // A column format has to land on `<col style="N">` as well as on the
      // cells. Stamping the cells alone made it look right for the rows
      // hucre wrote and nowhere else: in Excel a column format applies to
      // every cell in the column including ones nobody has typed in yet,
      // so a "currency" column stopped being one the moment the user
      // added a row. It also meant the format vanished on read, since the
      // reader has only `<col>` to look at. See #439 §W.
      const columnStyle: CellStyle | undefined =
        col.numFmt && !col.style?.numFmt
          ? { ...col.style, numFmt: col.numFmt }
          : (col.style ?? undefined)
      const columnStyleId = columnStyle ? styles.addStyle(columnStyle) : 0

      if (
        effectiveWidth !== undefined ||
        col.hidden ||
        col.outlineLevel ||
        col.collapsed ||
        columnStyleId !== 0
      ) {
        const colAttrs: Record<string, string | number | boolean> = {}
        if (effectiveWidth !== undefined) {
          colAttrs["width"] = effectiveWidth
          colAttrs["customWidth"] = true
        } else {
          colAttrs["width"] = sheet.defaultColWidth ?? DEFAULT_COL_WIDTH
        }
        if (columnStyleId !== 0) {
          colAttrs["style"] = columnStyleId
        }
        if (col.hidden) {
          colAttrs["hidden"] = true
        }
        if (col.outlineLevel) {
          colAttrs["outlineLevel"] = col.outlineLevel
        }
        if (col.collapsed) {
          colAttrs["collapsed"] = true
        }
        colRuns.push({ index: i, attrs: colAttrs })
      }
    }
    const colElements = serializeColumns(
      colRuns,
      sheet.columnRanges,
      sheet.columns,
      styles,
      sheet.defaultColWidth,
    )
    if (colElements.length > 0) {
      parts.push(xmlElement("cols", undefined, colElements))
    }
  }

  // ── Sheet Data ──
  const rowElements: string[] = []
  let hasDynamicArray = false

  for (let r = 0; r < rowCount; r++) {
    const row = resolvedRows[r]
    const rowDef = sheet.rowDefs?.get(r)
    const hasRowDef = hasRowAttributes(rowDef)

    if ((!row || row.length === 0) && !hasRowDef) continue

    const cellElements: string[] = []
    let hasAnyCells = false

    if (row) {
      for (let c = 0; c < row.length; c++) {
        const resolved = row[c]
        if (!resolved) continue

        // Mirrors the condition serializeCell applies below: `cm` only
        // goes out on a cell that actually carries a formula.
        if (
          resolved.formulaDynamic &&
          resolved.formula !== undefined &&
          resolved.formula !== null
        ) {
          hasDynamicArray = true
        }

        const cellXml = serializeCell(r, c, resolved, styles, sharedStrings, is1904, inlineStrings)
        if (cellXml) {
          cellElements.push(cellXml)
          hasAnyCells = true
        }
      }
    }

    if (hasAnyCells || hasRowDef) {
      // Emitting `<row r="N">` directly for the common no-rowDef case was
      // tried and measured: over ten alternating benchmark pairs it won
      // six and moved the mean 1.8%, which is inside this machine's noise
      // floor. The cell fast path below it pays because there are 1.2M
      // cells to a sheet's 100k rows — a twelfth of the allocations is a
      // twelfth of the prize. See #472.
      const rowAttrs = rowAttributes(r, rowDef, styles)
      if (hasAnyCells) {
        rowElements.push(xmlElement("row", rowAttrs, cellElements))
      } else {
        rowElements.push(xmlSelfClose("row", rowAttrs))
      }
    }
  }

  // A row definition past the last row of data — a formatted row below a
  // table, or a sheet with only `rowDefs` — has no cells to carry it, and
  // the loop above stops at the data. It still needs its `<row>`, or its
  // format, height or hidden flag never reaches the file. Only the
  // definitions are visited, so a far-away row costs nothing in between.
  if (sheet.rowDefs) {
    const trailing = [...sheet.rowDefs.keys()]
      .filter((r) => r >= rowCount && hasRowAttributes(sheet.rowDefs!.get(r)))
      .sort((a, b) => a - b)
    for (const r of trailing) {
      rowElements.push(xmlSelfClose("row", rowAttributes(r, sheet.rowDefs.get(r), styles)))
    }
  }

  parts.push(xmlElement("sheetData", undefined, rowElements.length > 0 ? rowElements : ""))

  // ── SheetProtection (OOXML: after sheetData, before autoFilter) ──
  if (sheet.protection) {
    parts.push(serializeSheetProtection(sheet.protection))
  }

  // ── Auto Filter (OOXML: after sheetProtection, before mergeCells) ──
  if (sheet.autoFilter) {
    parts.push(serializeAutoFilter(sheet.autoFilter))
  }

  // ── Merge Cells ──
  // A merge may be given as an A1 string; both forms mean the same
  // rectangle and the file only knows one of them. See #474.
  const merges = toRanges(sheet.merges)
  if (merges && merges.length > 0) {
    const mergeElements = merges.map((m) =>
      xmlSelfClose("mergeCell", {
        ref: rangeRef(m.startRow, m.startCol, m.endRow, m.endCol),
      }),
    )
    parts.push(xmlElement("mergeCells", { count: merges.length }, mergeElements))
  }

  // ── Conditional Formatting ──
  if (sheet.conditionalRules && sheet.conditionalRules.length > 0) {
    parts.push(...serializeConditionalFormatting(sheet.conditionalRules, styles))
  }

  // ── Data Validations ──
  if (sheet.dataValidations && sheet.dataValidations.length > 0) {
    parts.push(serializeDataValidations(sheet.dataValidations))
  }

  // ── Hyperlinks ──
  const { xml: hyperlinksXml, relationships: hyperlinkRelationships } = collectHyperlinks(
    sheet,
    resolvedRows,
  )
  if (hyperlinksXml) {
    parts.push(hyperlinksXml)
  }

  // ── Print Options ──
  // Per ECMA-376 these four live on <printOptions>, not <pageSetup>, and
  // every attribute defaults to false — so the element is emitted only
  // when something is actually non-default. It used to be written
  // unconditionally with hardcoded zeros whenever any pageSetup existed,
  // which meant setting a page margin silently turned off printed
  // gridlines and headings. See #360.
  const printOptionsXml = serializePrintOptions(sheet.pageSetup)
  if (printOptionsXml) {
    parts.push(printOptionsXml)
  }

  // ── Page Margins ──
  parts.push(serializePageMargins(sheet.pageSetup?.margins))

  // ── Page Setup ──
  if (sheet.pageSetup) {
    parts.push(serializePageSetup(sheet.pageSetup))
  }

  // ── Header/Footer ──
  if (sheet.headerFooter) {
    parts.push(serializeHeaderFooter(sheet.headerFooter))
  }

  // ── Row Breaks ──
  if (sheet.rowBreaks && sheet.rowBreaks.length > 0) {
    const sorted = [...sheet.rowBreaks].sort((a, b) => a - b)
    const brkElements = sorted.map((row) =>
      xmlSelfClose("brk", { id: row + 1, max: 16383, man: 1 }),
    )
    parts.push(
      xmlElement(
        "rowBreaks",
        { count: sorted.length, manualBreakCount: sorted.length },
        brkElements,
      ),
    )
  }

  // ── Column Breaks ──
  if (sheet.colBreaks && sheet.colBreaks.length > 0) {
    const sorted = [...sheet.colBreaks].sort((a, b) => a - b)
    const brkElements = sorted.map((col) =>
      xmlSelfClose("brk", { id: col + 1, max: 1048575, man: 1 }),
    )
    parts.push(
      xmlElement(
        "colBreaks",
        { count: sorted.length, manualBreakCount: sorted.length },
        brkElements,
      ),
    )
  }

  // ── Drawing (images, text boxes, and/or charts) ──
  let drawingRId: string | null = null
  let nextRId = hyperlinkRelationships.length + 1
  const hasImages = sheet.images && sheet.images.length > 0
  const hasTextBoxes = sheet.textBoxes && sheet.textBoxes.length > 0
  const hasCharts = sheet.charts && sheet.charts.length > 0
  // Where a `<drawing>` element belongs in CT_Worksheet's element order.
  // Recorded even when this writer emits none, because the roundtrip has
  // to put one here for a drawing it is *preserving* rather than
  // generating — and it used to find the spot by searching the finished
  // string for thirteen candidate successor tags. See #474.
  const drawingSlot = parts.length
  if (hasImages || hasTextBoxes || hasCharts) {
    // Drawing rId comes after all hyperlink rIds
    drawingRId = `rId${nextRId}`
    nextRId++
    parts.push(xmlSelfClose("drawing", { "r:id": drawingRId }))
  }

  // ── Legacy Drawing (VML — for comments) ──
  let legacyDrawingRId: string | null = null
  let commentsRId: string | null = null
  let hasComments = false
  if (sheet.cells) {
    for (const [, cell] of sheet.cells) {
      if (cell.comment) {
        hasComments = true
        break
      }
    }
  }
  if (hasComments) {
    legacyDrawingRId = `rId${nextRId}`
    nextRId++
    commentsRId = `rId${nextRId}`
    nextRId++
    parts.push(xmlSelfClose("legacyDrawing", { "r:id": legacyDrawingRId }))
  }

  // ── Picture (background image) — <picture r:id="..."/> ──
  // CT_Worksheet sequence (§18.3.1.99) places `picture` before
  // `tableParts`, and `extLst` (solid data bars, sparklines) must be strictly
  // LAST. Emit the picture here so a sheet with a background image plus a
  // table and/or sparklines stays schema-valid.
  let pictureRId: string | null = null
  if (sheet.backgroundImage) {
    pictureRId = `rId${nextRId}`
    nextRId++
    parts.push(xmlSelfClose("picture", { "r:id": pictureRId }))
  }

  // ── Table Parts ──
  const tableEntries: Array<{ rId: string; globalTableIndex: number }> = []
  if (sheet.tables && sheet.tables.length > 0 && globalTableStartIndex !== undefined) {
    const tablePartElements: string[] = []
    for (let t = 0; t < sheet.tables.length; t++) {
      const tableRId = `rId${nextRId}`
      nextRId++
      const globalIdx = globalTableStartIndex + t
      tableEntries.push({ rId: tableRId, globalTableIndex: globalIdx })
      tablePartElements.push(xmlSelfClose("tablePart", { "r:id": tableRId }))
    }
    parts.push(xmlElement("tableParts", { count: sheet.tables.length }, tablePartElements))
  }

  // ── extLst (solid data bars, sparklines) — must be the last child of the worksheet ──
  const extElements: string[] = []
  const dataBarExt = serializeDataBarExt(sheet.conditionalRules)
  if (dataBarExt) extElements.push(dataBarExt)
  if (sheet.sparklines && sheet.sparklines.length > 0) {
    extElements.push(serializeSparklines(sheet.sparklines))
  }
  if (extElements.length > 0) {
    parts.push(xmlElement("extLst", undefined, extElements))
  }

  // ── Pivot Tables ── relationship-only; the worksheet body has no
  // corresponding element. We allocate rIds here so writer.ts can wire
  // them into `xl/worksheets/_rels/sheetN.xml.rels`.
  const pivotEntries: Array<{ rId: string; globalPivotIndex: number }> = []
  if (sheet.pivotTables && sheet.pivotTables.length > 0 && globalPivotStartIndex !== undefined) {
    for (let p = 0; p < sheet.pivotTables.length; p++) {
      const rId = `rId${nextRId}`
      nextRId++
      pivotEntries.push({ rId, globalPivotIndex: globalPivotStartIndex + p })
    }
  }

  const xml = xmlDocument("worksheet", { xmlns: NS_SPREADSHEET, "xmlns:r": NS_R }, parts)

  return {
    xml,
    drawingInsertOffset: offsetOfPart(xml, parts, drawingSlot),
    hyperlinkRelationships,
    drawingRId,
    legacyDrawingRId,
    commentsRId,
    hasComments,
    tables: tableEntries,
    pictureRId,
    pivotTables: pivotEntries,
    hasDynamicArray,
  }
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

function resolveRows(sheet: WriteSheet): Array<Array<ResolvedCell | null>> {
  const resolved: Array<Array<ResolvedCell | null>> = []
  const columnStyle = columnStyleLookup(sheet.columns, sheet.columnRanges)

  // A row format goes on the cells as well as on `<row s>`, the way a
  // column format does — Excel writes the row's `s` onto every cell
  // already in it, and a reader that looks only at the cells should see
  // the format too. It wins over the column's where both cover a cell
  // that has no style of its own, `numFmt` included: a cell's own format
  // first, then its row's, then its column's. Excel for Mac showed the
  // same order for an empty cell where a formatted row crosses a formatted
  // column. A cell read back with `style: {}` was left at the default
  // format by the file, and keeps it: `{}` is its own style. See #601.
  const rowStyle = (r: number): CellStyle | undefined => sheet.rowDefs?.get(r)?.style

  if (sheet.data && sheet.columns) {
    // Object-based data with column keys
    const keys = sheet.columns.map((col) => col.key)

    // Add header row if columns have headers
    const hasHeaders = sheet.columns.some((col) => col.header)
    if (hasHeaders) {
      const headerRow: Array<ResolvedCell | null> = []
      const rowFormat = rowStyle(0)
      for (let c = 0; c < sheet.columns.length; c++) {
        const col = sheet.columns[c]
        headerRow.push({
          value: col.header ?? col.key ?? null,
          style: rowFormat ?? col.style,
        })
      }
      resolved.push(headerRow)
    }

    for (const obj of sheet.data) {
      const row: Array<ResolvedCell | null> = []
      const rowFormat = rowStyle(resolved.length)
      for (let c = 0; c < keys.length; c++) {
        const key = keys[c]
        const raw = key !== undefined ? (obj[key] ?? null) : null
        const cell: ResolvedCell = {
          value: isHyperlinkValue(raw) ? raw.text : raw,
          style: rowFormat ?? columnStyle(c),
        }
        if (isHyperlinkValue(raw)) cell.hyperlink = toHyperlink(raw)
        row.push(cell)
      }
      resolved.push(row)
    }
  } else if (sheet.rows) {
    // Array-based rows. `columns` means the same thing here as on the
    // `data[]` path: its style and numFmt are the column's default
    // formatting. They used to apply only to `data[]`, so the same
    // `columns` array meant two different things depending on which row
    // source you picked (#407). Unlike `data[]` there is no header row to
    // exempt — hucre cannot tell which of the caller's rows is one.
    for (const row of sheet.rows) {
      const resolvedRow: Array<ResolvedCell | null> = []
      const rowFormat = rowStyle(resolved.length)
      for (let c = 0; c < row.length; c++) {
        // `writeXlsx` lifts an inline cell object into `cells` before this
        // runs, so the entry is a value by then. Reading it through
        // `toCellValue` keeps `resolveRows` correct for a caller that
        // reached it another way, rather than emitting `[object Object]`.
        const value = toCellValue(row[c]!)
        const style = rowFormat ?? columnStyle(c)
        resolvedRow.push(style ? { value, style } : { value })
      }
      resolved.push(resolvedRow)
    }
  }

  // Apply cell overrides
  if (sheet.cells) {
    for (const [key, cellOverride] of sheet.cells) {
      const [rowStr, colStr] = key.split(",")
      const r = parseInt(rowStr, 10)
      const c = parseInt(colStr, 10)

      // Ensure row exists
      while (resolved.length <= r) {
        resolved.push([])
      }
      const row = resolved[r]
      while (row.length <= c) {
        row.push(null)
      }

      const existing = row[c]
      row[c] = {
        value: cellOverride.value ?? existing?.value ?? null,
        type: cellOverride.type ?? existing?.type,
        style: cellOverride.style ?? existing?.style ?? rowStyle(r),
        checkbox: cellOverride.checkbox ?? existing?.checkbox,
        formula: cellOverride.formula ?? existing?.formula,
        formulaResult: cellOverride.formulaResult ?? existing?.formulaResult,
        formulaResultType: cellOverride.formulaResultType ?? existing?.formulaResultType,
        formulaType: cellOverride.formulaType ?? existing?.formulaType,
        formulaSharedIndex: cellOverride.formulaSharedIndex ?? existing?.formulaSharedIndex,
        formulaRef: cellOverride.formulaRef ?? existing?.formulaRef,
        formulaDataTable: cellOverride.formulaDataTable ?? existing?.formulaDataTable,
        formulaDynamic: cellOverride.formulaDynamic ?? existing?.formulaDynamic,
        richText: cellOverride.richText ?? existing?.richText,
        hyperlink: cellOverride.hyperlink ?? existing?.hyperlink,
      }
    }
  }

  // Table total rows. The table part only describes them; Excel reads the
  // label and the SUBTOTAL from cells. A cell the caller already filled is
  // theirs: a workbook read back from Excel carries these cells with their
  // cached results, and rewriting them would only lose those. See #604.
  if (sheet.tables) {
    for (const table of sheet.tables) {
      const range = table.range ?? computeTableRange(table, sheet)
      for (const total of totalRowCells(table, range)) {
        while (resolved.length <= total.row) resolved.push([])
        const row = resolved[total.row]!
        while (row.length <= total.col) row.push(null)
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
  }

  return resolved
}

// ── Cell Serialization ─────────────────────────────────────────────

/**
 * Serialize one `<c>`.
 *
 * The single implementation. There used to be a second one inside
 * `stream-writer`'s `RowSerializer`, and the two had drifted in both
 * directions: the streaming copy could not write an error value, rich
 * text, a checkbox xf, a shared or array formula, or the dynamic-array
 * `cm`, while this one was the copy that forgot `xml:space="preserve"`.
 * Every feature added to one had to be re-derived in the other, and #436
 * had to do exactly that for formula-result typing and the non-finite
 * guard. See #439 §B.
 */
/**
 * The cell shapes that make up essentially all of a data sheet, emitted
 * straight into a string.
 *
 * `xmlElement` is the right tool for the document's structure — a hundred
 * elements built once each — and the wrong one for the two million built
 * here. Per cell it allocated an attrs object literal, a children array,
 * a joined string, and then the element; profiling `writeXlsx` at
 * 100,000 x 12 put `xmlElement` at 16.6% of on-CPU time and the garbage
 * collector at 20.3%. See #472.
 *
 * The attribute order — `r`, then `t`, then `s` — is the order the object
 * literals produced, and the output is byte-identical. The formula and
 * rich-text paths still go through `xmlElement`: they are a small
 * fraction of any real sheet and they are the shapes worth keeping
 * readable.
 */
function simpleCell(ref: string, styleIdx: number, type: string, content: string): string {
  if (styleIdx === 0) {
    return type === ""
      ? `<c r="${ref}"><v>${content}</v></c>`
      : `<c r="${ref}" t="${type}"><v>${content}</v></c>`
  }
  return type === ""
    ? `<c r="${ref}" s="${styleIdx}"><v>${content}</v></c>`
    : `<c r="${ref}" t="${type}" s="${styleIdx}"><v>${content}</v></c>`
}

export function serializeCell(
  row: number,
  col: number,
  resolved: ResolvedCell,
  styles: StylesCollector,
  sharedStrings: SharedStringsCollector,
  is1904: boolean,
  inlineStrings?: boolean,
): string | null {
  const {
    value,
    style,
    formula,
    formulaResult,
    formulaResultType,
    formulaType,
    formulaSharedIndex,
    formulaRef,
    formulaDataTable,
    formulaDynamic,
    richText,
    type,
  } = resolved

  // Determine style index
  let styleIdx = 0
  let effectiveStyle = style

  // If value is Date and no numFmt specified, add default date format.
  // Both branches reuse one object per distinct input so the xf identity
  // cache can hit; building a fresh one per cell is what made this the
  // hottest thing in the writer. See #472.
  if (value instanceof Date && (!effectiveStyle || !effectiveStyle.numFmt)) {
    if (!effectiveStyle) {
      effectiveStyle = BARE_DATE_STYLE
    } else {
      const cached = DATE_STYLE_CACHE.get(effectiveStyle)
      if (cached) {
        effectiveStyle = cached
      } else {
        const derived: CellStyle = { ...effectiveStyle, numFmt: DEFAULT_DATE_FORMAT }
        DATE_STYLE_CACHE.set(effectiveStyle, derived)
        effectiveStyle = derived
      }
    }
  }

  if (resolved.checkbox) {
    // Excel 2024 checkboxes are tied to the xf, not the cell. The xf is
    // tagged with the FeaturePropertyBag complement and cells reference it
    // via `s="N"`. Style is preserved if provided.
    styleIdx = styles.addCheckboxStyle(effectiveStyle)
  } else if (effectiveStyle) {
    styleIdx = styles.addStyle(effectiveStyle)
  }

  const ref = cellRef(row, col)

  // Rich text cell. It follows `stringMode` like plain text: it used to be
  // inline whatever the mode, so tools that only read the shared string
  // table never saw it, and Excel itself puts rich text there. See #602.
  if (richText && richText.length > 0) {
    if (!inlineStrings) {
      return simpleCell(ref, styleIdx, "s", String(sharedStrings.addRich(richText)))
    }
    const cellAttrs: Record<string, string | number> = { r: ref, t: "inlineStr" }
    if (styleIdx !== 0) cellAttrs["s"] = styleIdx
    const isContent = serializeRichTextRuns(richText)
    return xmlElement("c", cellAttrs, [xmlElement("is", undefined, isContent)])
  }

  // Formula cell (including shared formula slave cells with empty formula text)
  if (formula !== undefined && formula !== null) {
    const cellAttrs: Record<string, string | number> = { r: ref }
    if (styleIdx !== 0) cellAttrs["s"] = styleIdx
    // `cm` is a CT_Cell attribute (§18.3.1.4) — hucre used to write it on
    // `<f>`, where the schema has no such attribute, so Excel ignored it
    // and the flag survived only because hucre also read it back from
    // there (#423). The index is one-based into xl/metadata.xml's
    // cellMetadata collection; see ./metadata.ts for the part itself.
    if (formulaDynamic) cellAttrs["cm"] = DYNAMIC_ARRAY_CM

    // Functions newer than Excel 2007 are stored as `_xlfn.XLOOKUP` and
    // the like; written bare they compute `#NAME?` (#597). The streaming
    // writers come through here too.
    const fText = xmlEscape(addFuturePrefixes(formula))

    // Build <f> element with appropriate attributes
    let fElement: string
    if (formulaType === "shared") {
      const fAttrs: Record<string, string | number> = { t: "shared" }
      if (formulaSharedIndex !== undefined) fAttrs["si"] = formulaSharedIndex
      if (formulaRef) fAttrs["ref"] = formulaRef
      // Shared slave cell: no formula text → self-closing <f/>
      if (formula === "") {
        fElement = xmlSelfClose("f", fAttrs)
      } else {
        fElement = xmlElement("f", fAttrs, fText)
      }
    } else if (formulaType === "array") {
      const fAttrs: Record<string, string | number> = { t: "array" }
      if (formulaRef) fAttrs["ref"] = formulaRef
      fElement = xmlElement("f", fAttrs, fText)
    } else if (formulaType === "dataTable") {
      const fAttrs: Record<string, string | number> = { t: "dataTable" }
      if (formulaRef) fAttrs["ref"] = formulaRef
      if (formulaDataTable?.dt2D) fAttrs["dt2D"] = 1
      if (formulaDataTable?.dtr) fAttrs["dtr"] = 1
      if (formulaDataTable?.del1) fAttrs["del1"] = 1
      if (formulaDataTable?.del2) fAttrs["del2"] = 1
      if (formulaDataTable?.r1 !== undefined) fAttrs["r1"] = formulaDataTable.r1
      if (formulaDataTable?.r2 !== undefined) fAttrs["r2"] = formulaDataTable.r2
      fElement = xmlSelfClose("f", fAttrs)
    } else {
      // Normal formula. `formulaDynamic` used to be honoured only inside
      // the `t="array"` branch above, so a spilling function written
      // without `formulaType: "array"` silently lost the flag (#407); it
      // now lands on `<c>` for both shapes.
      fElement = xmlElement("f", undefined, fText)
    }

    const children: string[] = [fElement]

    // Cached formula result. A bare <v> reads back as a number, so text
    // and booleans need their `t`.
    if (formulaResult !== undefined && formulaResult !== null) {
      if (typeof formulaResult === "string") {
        // An error result is a string too, and written as `t="str"` it
        // became a formula that returned that *text* (#599). Which one
        // it is comes from `formulaResultType`, never from the token: a
        // formula can return the text "#DIV/0!" as well.
        //
        // The flag is honoured only for a string that is an error token.
        // It survives an edit: a cell read with a cached `#N/A` and then
        // given `formulaResult: "hello"` would otherwise be written as
        // `<c t="e"><v>hello</v>`, which is not a valid error value.
        const isError =
          formulaResultType === "error" &&
          (EXCEL_ERRORS.has(formulaResult) || EXTRA_CACHED_ERRORS.has(formulaResult))
        cellAttrs["t"] = isError ? "e" : "str"
        children.push(xmlElement("v", undefined, xmlEscape(formulaResult)))
      } else if (typeof formulaResult === "boolean") {
        cellAttrs["t"] = "b"
        children.push(xmlElement("v", undefined, formulaResult ? "1" : "0"))
      } else if (typeof formulaResult === "number") {
        // Same guard as the plain numeric branch below: NaN and the
        // infinities have no OOXML representation, so the cache is
        // dropped rather than written as something no reader can parse.
        // #436 added this to the streaming copy of the serializer; this
        // one never had it, and merging the two is what surfaced that.
        if (Number.isFinite(formulaResult)) {
          children.push(xmlElement("v", undefined, String(formulaResult)))
        }
      } else if (formulaResult instanceof Date) {
        children.push(xmlElement("v", undefined, String(dateToSerial(formulaResult, is1904))))
      }
    }

    return xmlElement("c", cellAttrs, children)
  }

  // Null/undefined — skip if no style, otherwise emit empty cell with style
  if (value === null || value === undefined) {
    if (styleIdx !== 0) {
      return xmlSelfClose("c", { r: ref, s: styleIdx })
    }
    return null
  }

  // Error value (e.g. #VALUE!, #REF!, #N/A, #NAME?, #NULL!, #DIV/0!, #NUM!)
  if (typeof value === "string" && type !== "string" && EXCEL_ERRORS.has(value)) {
    return simpleCell(ref, styleIdx, "e", value)
  }

  // String value
  if (typeof value === "string") {
    if (inlineStrings) {
      // Inline string: <c t="inlineStr"><is><t>value</t></is></c>
      // `writeXlsxStream` defaults to this path, so it is as hot as the
      // shared-string one and gets the same treatment. `xmlTextElement`
      // still decides `xml:space`; only the wrappers are inlined.
      const inner = `<is>${xmlTextElement(value)}</is>`
      return styleIdx === 0
        ? `<c r="${ref}" t="inlineStr">${inner}</c>`
        : `<c r="${ref}" t="inlineStr" s="${styleIdx}">${inner}</c>`
    }
    return simpleCell(ref, styleIdx, "s", String(sharedStrings.add(value)))
  }

  // Number value
  if (typeof value === "number") {
    // Infinity, -Infinity, and NaN cannot be represented in OOXML — emit as empty cell
    if (!Number.isFinite(value)) {
      if (styleIdx !== 0) {
        return xmlSelfClose("c", { r: ref, s: styleIdx })
      }
      return null
    }
    return simpleCell(ref, styleIdx, "", String(value))
  }

  // Boolean value
  if (typeof value === "boolean") {
    return simpleCell(ref, styleIdx, "b", value ? "1" : "0")
  }

  // Date value
  if (value instanceof Date) {
    return simpleCell(ref, styleIdx, "", String(dateToSerial(value, is1904)))
  }

  return null
}

// ── Sheet Protection Serialization ────────────────────────────────

/**
 * Serialize a SheetProtection object into a `<sheetProtection>` XML element.
 *
 * XLSX attribute semantics:
 * - `sheet="1"` means the sheet IS protected
 * - `objects="1"` means objects ARE protected
 * - `scenarios="1"` means scenarios ARE protected
 * - All other boolean attrs (selectLockedCells, formatCells, etc.) use "1" to mean
 *   the action is PROHIBITED (not allowed).
 *
 * Our API uses intuitive "allow" booleans: `true` means the user CAN do it.
 * So we invert them when writing to XML: allow=true → attr="0" (not prohibited).
 */
function serializeSheetProtection(protection: SheetProtection): string {
  const attrs: Record<string, string | number> = {}

  // Password hash
  // Plaintext wins over a digest carried from a read file (#622).
  writePasswordDigest(attrs, "", protection.password, protection.digest)

  // sheet, objects, scenarios: true means protected → "1"
  if (protection.sheet !== false) {
    // Default to protected when protection object exists
    attrs["sheet"] = 1
  }
  if (protection.objects) {
    attrs["objects"] = 1
  }
  if (protection.scenarios) {
    attrs["scenarios"] = 1
  }

  // All other options: our API = "allow" booleans.
  // In XLSX, "1" = prohibited. So allow=true → "0", allow=false → "1".
  // We only emit the attribute if the user explicitly set it.
  const allowOptions: Array<[keyof SheetProtection, string]> = [
    ["selectLockedCells", "selectLockedCells"],
    ["selectUnlockedCells", "selectUnlockedCells"],
    ["formatCells", "formatCells"],
    ["formatColumns", "formatColumns"],
    ["formatRows", "formatRows"],
    ["insertColumns", "insertColumns"],
    ["insertRows", "insertRows"],
    ["insertHyperlinks", "insertHyperlinks"],
    ["deleteColumns", "deleteColumns"],
    ["deleteRows", "deleteRows"],
    ["sort", "sort"],
    ["autoFilter", "autoFilter"],
    ["pivotTables", "pivotTables"],
  ]

  for (const [prop, attr] of allowOptions) {
    const val = protection[prop]
    if (val !== undefined && typeof val === "boolean") {
      // true (allowed) → "0" (not prohibited), false (disallowed) → "1" (prohibited)
      attrs[attr] = val ? 0 : 1
    }
  }

  return xmlSelfClose("sheetProtection", attrs)
}

// ── Data Validation Serialization ─────────────────────────────────

/** Serialize data validations into a `<dataValidations>` XML block */
function serializeDataValidations(validations: DataValidation[]): string {
  const dvElements: string[] = []

  for (const dv of validations) {
    // "none" is the schema default, so it is left off, as Excel does (#622).
    const attrs: Record<string, string | number> = {}
    if (dv.type !== "none") attrs["type"] = dv.type
    attrs["sqref"] = dv.range

    if (dv.operator) {
      attrs["operator"] = dv.operator
    }
    if (dv.allowBlank) {
      attrs["allowBlank"] = 1
    }
    if (dv.showInputMessage) {
      attrs["showInputMessage"] = 1
    }
    if (dv.showErrorMessage) {
      attrs["showErrorMessage"] = 1
    }
    if (dv.errorStyle) {
      attrs["errorStyle"] = dv.errorStyle
    }
    if (dv.inputTitle) {
      attrs["promptTitle"] = dv.inputTitle
    }
    if (dv.inputMessage) {
      attrs["prompt"] = dv.inputMessage
    }
    if (dv.errorTitle) {
      attrs["errorTitle"] = dv.errorTitle
    }
    if (dv.errorMessage) {
      attrs["error"] = dv.errorMessage
    }

    // Build formula children
    const children: string[] = []

    if (dv.type === "list" && dv.values && dv.values.length > 0) {
      // List with explicit values: formula1 is quoted, comma-separated
      const quotedList = `"${dv.values.join(",")}"`
      children.push(xmlElement("formula1", undefined, xmlEscape(quotedList)))
    } else if (dv.formula1 !== undefined) {
      // Same stored form as a cell formula: `_xlfn.` on newer functions (#597).
      children.push(xmlElement("formula1", undefined, xmlEscape(addFuturePrefixes(dv.formula1))))
    }

    if (dv.formula2 !== undefined) {
      children.push(xmlElement("formula2", undefined, xmlEscape(addFuturePrefixes(dv.formula2))))
    }

    if (children.length > 0) {
      dvElements.push(xmlElement("dataValidation", attrs, children))
    } else {
      dvElements.push(xmlSelfClose("dataValidation", attrs))
    }
  }

  return xmlElement("dataValidations", { count: validations.length }, dvElements)
}

// ── Hyperlink Collection ──────────────────────────────────────────

/**
 * Collect hyperlinks from the sheet's cell overrides and generate
 * the `<hyperlinks>` XML section plus external relationship entries.
 */
export function collectHyperlinks(
  sheet: WriteSheet,
  preResolved?: Array<Array<ResolvedCell | null>>,
): {
  xml: string
  relationships: HyperlinkRelationship[]
} {
  // Resolve the full grid so links from both inline `data` values and the
  // `cells` override map are collected from a single source, in row-major order.
  // `writeWorksheetXml` has already paid for that grid, so it hands it over
  // rather than making us rebuild every cell of the sheet a second time.
  const resolved = preResolved ?? resolveRows(sheet)

  const hyperlinkElements: string[] = []
  const relationships: HyperlinkRelationship[] = []
  let rIdCounter = 1

  for (let r = 0; r < resolved.length; r++) {
    const row = resolved[r]
    for (let c = 0; c < row.length; c++) {
      const hl = row[c]?.hyperlink
      if (!hl) continue

      const ref = cellRef(r, c)
      const attrs: Record<string, string> = { ref }

      if (hl.location) {
        // Internal hyperlink — uses location attribute directly, no relationship needed
        attrs["location"] = hl.location
      } else if (hl.target) {
        // External hyperlink — needs a relationship entry
        const rId = `rId${rIdCounter++}`
        attrs["r:id"] = rId
        relationships.push({ id: rId, target: hl.target })
      }

      if (hl.tooltip) {
        attrs["tooltip"] = hl.tooltip
      }
      if (hl.display) {
        attrs["display"] = hl.display
      }

      hyperlinkElements.push(xmlSelfClose("hyperlink", attrs))
    }
  }

  if (hyperlinkElements.length === 0) {
    return { xml: "", relationships: [] }
  }

  return {
    xml: xmlElement("hyperlinks", undefined, hyperlinkElements),
    relationships,
  }
}

// ── Paper Size Map ──────────────────────────────────────────────────

/**
 * Named paper sizes → the OOXML `paperSize` code (ECMA-376 §18.3.1.63).
 *
 * A code with no name here is still writable and readable — `PaperSize`
 * admits a raw number — so the nine names this used to hold are no longer
 * the whole of what a sheet can say. See #439 §Q.
 */
export const PAPER_SIZE_MAP: Record<PaperSizeName, number> = {
  letter: 1,
  letterSmall: 2,
  tabloid: 3,
  ledger: 4,
  legal: 5,
  statement: 6,
  executive: 7,
  a3: 8,
  a4: 9,
  a4Small: 10,
  a5: 11,
  b4: 12,
  b5: 13,
  folio: 14,
  quarto: 15,
  note: 18,
  envelope9: 19,
  envelope10: 20,
  envelope11: 21,
  envelope12: 22,
  envelope14: 23,
  cSheet: 24,
  dSheet: 25,
  eSheet: 26,
  envelopeDL: 27,
  envelopeC5: 28,
  envelopeC3: 29,
  envelopeC4: 30,
  envelopeC6: 31,
  envelopeC65: 32,
  envelopeB4: 33,
  envelopeB5: 34,
  envelopeB6: 35,
  envelopeItaly: 36,
  envelopeMonarch: 37,
  envelopePersonal: 38,
  fanfoldUS: 39,
  fanfoldGermanStd: 40,
  fanfoldGermanLegal: 41,
  a6: 70,
  japanesePostcard: 43,
  japaneseDoublePostcard: 69,
}

/** Reverse map: OOXML paper size code → the name, when there is one. */
export const PAPER_SIZE_REVERSE: Record<number, PaperSizeName> = {}
for (const [name, num] of Object.entries(PAPER_SIZE_MAP)) {
  PAPER_SIZE_REVERSE[num] = name as PaperSizeName
}

/** Resolve a `PaperSize` to the code that goes in the file. */
export function paperSizeCode(size: PaperSize): number | undefined {
  if (typeof size === "number") {
    return Number.isInteger(size) && size > 0 ? size : undefined
  }
  return PAPER_SIZE_MAP[size as PaperSizeName]
}

// ── Page Margins Serialization ──────────────────────────────────────

/** Default Excel margins (in inches) */
const DEFAULT_MARGINS: Required<PageMargins> = {
  left: 0.7,
  right: 0.7,
  top: 0.75,
  bottom: 0.75,
  header: 0.3,
  footer: 0.3,
}

/** Serialize page margins. Always emits (Excel expects it). */
function serializePageMargins(margins?: PageMargins): string {
  const m = margins ?? {}
  return xmlSelfClose("pageMargins", {
    left: m.left ?? DEFAULT_MARGINS.left,
    right: m.right ?? DEFAULT_MARGINS.right,
    top: m.top ?? DEFAULT_MARGINS.top,
    bottom: m.bottom ?? DEFAULT_MARGINS.bottom,
    header: m.header ?? DEFAULT_MARGINS.header,
    footer: m.footer ?? DEFAULT_MARGINS.footer,
  })
}

// ── Print Options Serialization ──────────────────────────────────────

/**
 * Serialize `<printOptions>`, or return `""` when everything is at its
 * OOXML default.
 *
 * `gridLines` and `headings` control what appears on *paper*, and both
 * default to false. `horizontalCentered` / `verticalCentered` belong here
 * too — hucre used to read and write them on `<pageSetup>`, which
 * round-tripped through hucre only because it was consistently wrong in
 * both directions; Excel ignored them entirely.
 */
function serializePrintOptions(ps: PageSetup | undefined): string {
  if (!ps) return ""

  const attrs: Record<string, string | number> = {}
  if (ps.showGridLines) attrs["gridLines"] = 1
  if (ps.showRowColHeaders) attrs["headings"] = 1
  if (ps.horizontalCentered) attrs["horizontalCentered"] = 1
  if (ps.verticalCentered) attrs["verticalCentered"] = 1

  if (Object.keys(attrs).length === 0) return ""
  return xmlSelfClose("printOptions", attrs)
}

// ── Page Setup Serialization ─────────────────────────────────────────

/**
 * Whether the sheet prints in fit-to-page mode. The page counts do nothing
 * without the mode, so writing them without it would be a field that looks
 * set and prints at 100% — the counts imply the mode unless the caller
 * says otherwise. The reader already treats either count as turning it on.
 * See #596.
 */
function isFitToPage(ps: PageSetup): boolean {
  return ps.fitToPage ?? (ps.fitToWidth !== undefined || ps.fitToHeight !== undefined)
}

function serializePageSetup(ps: PageSetup): string {
  const attrs: Record<string, string | number> = {}

  if (ps.paperSize !== undefined) {
    const num = paperSizeCode(ps.paperSize)
    if (num !== undefined) {
      attrs["paperSize"] = num
    }
  }

  if (ps.orientation) {
    attrs["orientation"] = ps.orientation
  }

  if (ps.scale !== undefined) {
    attrs["scale"] = ps.scale
  }

  if (isFitToPage(ps)) {
    if (ps.fitToWidth !== undefined) {
      attrs["fitToWidth"] = ps.fitToWidth
    }
    if (ps.fitToHeight !== undefined) {
      attrs["fitToHeight"] = ps.fitToHeight
    }
  }

  // A custom page size, for the sizes that have no code. Excel reads
  // these in preference to `paperSize` when both are present, which is
  // why they are emitted alongside rather than instead. See #470.
  if (ps.paperWidth !== undefined) attrs["paperWidth"] = ps.paperWidth
  if (ps.paperHeight !== undefined) attrs["paperHeight"] = ps.paperHeight

  // `firstPageNumber` on its own does nothing in Excel — the flag is what
  // turns it on. Writing the number without the flag would be a field
  // that looks set and prints 1, so the flag is implied by the number
  // unless the caller says otherwise.
  if (ps.firstPageNumber !== undefined) attrs["firstPageNumber"] = ps.firstPageNumber
  const useFirst = ps.useFirstPageNumber ?? (ps.firstPageNumber !== undefined ? true : undefined)
  if (useFirst !== undefined) attrs["useFirstPageNumber"] = useFirst ? 1 : 0

  // Everything below is written only when it differs from the CT_PageSetup
  // default, so a sheet that sets none of them emits no <pageSetup> at all.
  if (ps.pageOrder !== undefined && ps.pageOrder !== "downThenOver") {
    attrs["pageOrder"] = ps.pageOrder
  }
  if (ps.blackAndWhite) attrs["blackAndWhite"] = 1
  if (ps.draft) attrs["draft"] = 1
  if (ps.cellComments !== undefined && ps.cellComments !== "none") {
    attrs["cellComments"] = ps.cellComments
  }
  if (ps.errors !== undefined && ps.errors !== "displayed") attrs["errors"] = ps.errors
  if (ps.copies !== undefined) attrs["copies"] = ps.copies
  if (ps.horizontalDpi !== undefined) attrs["horizontalDpi"] = ps.horizontalDpi
  if (ps.verticalDpi !== undefined) attrs["verticalDpi"] = ps.verticalDpi
  if (ps.usePrinterDefaults === false) attrs["usePrinterDefaults"] = 0

  // Only emit if there are attributes beyond default
  if (Object.keys(attrs).length === 0) {
    return ""
  }

  return xmlSelfClose("pageSetup", attrs)
}

// ── Header/Footer Serialization ──────────────────────────────────────

function serializeHeaderFooter(hf: HeaderFooter): string {
  const attrs: Record<string, string | number> = {}

  if (hf.differentOddEven) {
    attrs["differentOddEven"] = 1
  }
  if (hf.differentFirst) {
    attrs["differentFirst"] = 1
  }

  const children: string[] = []

  if (hf.oddHeader) {
    children.push(xmlElement("oddHeader", undefined, xmlEscape(hf.oddHeader)))
  }
  if (hf.oddFooter) {
    children.push(xmlElement("oddFooter", undefined, xmlEscape(hf.oddFooter)))
  }
  if (hf.evenHeader) {
    children.push(xmlElement("evenHeader", undefined, xmlEscape(hf.evenHeader)))
  }
  if (hf.evenFooter) {
    children.push(xmlElement("evenFooter", undefined, xmlEscape(hf.evenFooter)))
  }
  if (hf.firstHeader) {
    children.push(xmlElement("firstHeader", undefined, xmlEscape(hf.firstHeader)))
  }
  if (hf.firstFooter) {
    children.push(xmlElement("firstFooter", undefined, xmlEscape(hf.firstFooter)))
  }

  if (children.length === 0) {
    return ""
  }

  return xmlElement("headerFooter", Object.keys(attrs).length > 0 ? attrs : undefined, children)
}

// ── Color Attribute Serialization ──────────────────────────────────────

/**
 * XLSX expects ARGB (8 hex digits); a 6-digit RGB gets an opaque "FF"
 * alpha prefix. Anything else is passed through as given.
 */
function toArgb(rgb: string): string {
  return rgb.length === 6 ? `FF${rgb}` : rgb
}

/** Serialize a Color object into XML attributes for a color element */
function serializeColorAttrs(color: Color): Record<string, string | number> {
  const attrs: Record<string, string | number> = {}
  if (color.rgb !== undefined) {
    attrs["rgb"] = toArgb(color.rgb)
  }
  if (color.theme !== undefined) {
    attrs["theme"] = color.theme
  }
  if (color.tint !== undefined) {
    attrs["tint"] = color.tint
  }
  if (color.indexed !== undefined) {
    attrs["indexed"] = color.indexed
  }
  return attrs
}

// ── Rich Text Serialization ──────────────────────────────────────────

/** Serialize an array of RichTextRun into the `<r>` elements of an `<is>` or a shared `<si>` */
function serializeRichTextRuns(runs: RichTextRun[]): string[] {
  const elements: string[] = []

  for (const run of runs) {
    const runChildren: string[] = []

    // Run properties (<rPr>)
    if (run.font) {
      const rPrParts = serializeFontProps(run.font)
      if (rPrParts.length > 0) {
        runChildren.push(xmlElement("rPr", undefined, rPrParts))
      }
    }

    // Run text (<t>), with xml:space="preserve" when the run needs it.
    runChildren.push(xmlTextElement(run.text))

    elements.push(xmlElement("r", undefined, runChildren))
  }

  return elements
}

/** Serialize FontStyle into individual XML elements for <rPr> */
function serializeFontProps(font: FontStyle): string[] {
  const parts: string[] = []

  if (font.bold) {
    parts.push(xmlSelfClose("b"))
  }
  if (font.italic) {
    parts.push(xmlSelfClose("i"))
  }
  if (font.underline) {
    if (font.underline === true || font.underline === "single") {
      parts.push(xmlSelfClose("u"))
    } else {
      parts.push(xmlSelfClose("u", { val: font.underline }))
    }
  }
  if (font.strikethrough) {
    parts.push(xmlSelfClose("strike"))
  }
  if (font.vertAlign) {
    parts.push(xmlSelfClose("vertAlign", { val: font.vertAlign }))
  }
  if (font.size !== undefined) {
    parts.push(xmlSelfClose("sz", { val: font.size }))
  }
  if (font.color) {
    parts.push(xmlSelfClose("color", serializeColorAttrs(font.color)))
  }
  if (font.name) {
    parts.push(xmlSelfClose("rFont", { val: font.name }))
  }
  if (font.family !== undefined) {
    parts.push(xmlSelfClose("family", { val: font.family }))
  }
  if (font.charset !== undefined) {
    parts.push(xmlSelfClose("charset", { val: font.charset }))
  }
  if (font.scheme) {
    parts.push(xmlSelfClose("scheme", { val: font.scheme }))
  }

  return parts
}

// ── Auto Filter Serialization ────────────────────────────────────

/**
 * Serialize an `<autoFilter>` element, including optional `<filterColumn>` children
 * when column criteria are configured.
 */
export function serializeAutoFilter(autoFilter: AutoFilter): string {
  const filterChildren: string[] = []
  for (const col of autoFilter.columns ?? []) {
    const criterion = serializeFilterCriterion(col)
    const attrs: Record<string, string | number> = { colId: col.colIndex }
    if (col.hiddenButton) attrs.hiddenButton = 1
    if (col.showButton === false) attrs.showButton = 0
    // A column with only a button setting is a valid empty <filterColumn>
    // (the schema's criterion choice is minOccurs=0); one with neither is
    // nothing to write.
    if (criterion === undefined && !col.hiddenButton && col.showButton !== false) continue
    filterChildren.push(
      xmlElement("filterColumn", attrs, criterion === undefined ? undefined : [criterion]),
    )
  }
  if (filterChildren.length > 0) {
    return xmlElement("autoFilter", { ref: autoFilter.range }, filterChildren)
  }
  return xmlSelfClose("autoFilter", { ref: autoFilter.range })
}

/**
 * The single criterion element of a `<filterColumn>` (CT_FilterColumn is a
 * choice, not a sequence). Custom, top-10 and dynamic filters used to be
 * dropped on read and never written, so a sheet filtered on two columns
 * came back with only its value-list column (#565).
 */
function serializeFilterCriterion(col: AutoFilterColumn): string | undefined {
  // CT_FilterColumn takes one criterion. Writing the first and dropping the
  // rest would be a silently discarded field, so refuse (#565).
  const kinds = [
    (col.filters && col.filters.length > 0) || col.blank || col.dateGroups?.length
      ? "filters"
      : undefined,
    col.custom ? "custom" : undefined,
    col.top10 ? "top10" : undefined,
    col.dynamic ? "dynamic" : undefined,
  ].filter((k) => k !== undefined)
  if (kinds.length > 1) {
    throw new InvalidArgumentError(
      `autoFilter column ${col.colIndex} sets more than one criterion (${kinds.join(", ")}); a column takes exactly one`,
    )
  }
  if (col.custom && col.custom.conditions.length > 2) {
    throw new InvalidArgumentError(
      `autoFilter column ${col.colIndex} has ${col.custom.conditions.length} custom conditions; Excel allows at most 2`,
    )
  }
  if ((col.filters && col.filters.length > 0) || col.blank || col.dateGroups?.length) {
    const kids: string[] = (col.filters ?? []).map((v) => xmlSelfClose("filter", { val: v }))
    for (const g of col.dateGroups ?? []) {
      kids.push(
        xmlSelfClose("dateGroupItem", {
          year: g.year,
          month: g.month,
          day: g.day,
          hour: g.hour,
          minute: g.minute,
          second: g.second,
          dateTimeGrouping: g.grouping,
        }),
      )
    }
    return xmlElement(
      "filters",
      { blank: col.blank ? 1 : undefined, calendarType: col.calendarType },
      kids,
    )
  }
  if (col.custom && col.custom.conditions.length > 0) {
    const kids = col.custom.conditions.map((c) =>
      xmlSelfClose("customFilter", { operator: c.operator, val: c.value }),
    )
    return xmlElement("customFilters", col.custom.and ? { and: 1 } : undefined, kids)
  }
  if (col.top10) {
    return xmlSelfClose("top10", {
      top: col.top10.bottom ? 0 : undefined,
      percent: col.top10.percent ? 1 : undefined,
      filterVal: col.top10.filterVal,
      val: col.top10.val,
    })
  }
  if (col.dynamic) {
    return xmlSelfClose("dynamicFilter", {
      type: col.dynamic.type,
      val: col.dynamic.val,
      maxVal: col.dynamic.maxVal,
      valIso: col.dynamic.valIso,
      maxValIso: col.dynamic.maxValIso,
    })
  }
  return undefined
}

// ── Conditional Formatting Serialization ─────────────────────────

/**
 * Serialize conditional formatting rules into `<conditionalFormatting>` XML blocks.
 * Rules are grouped by range (sqref) — multiple rules on the same range go into one element.
 */
export function serializeConditionalFormatting(
  rules: ConditionalRule[],
  styles: StylesCollector,
): string[] {
  // Group rules by range
  const byRange = new Map<string, Array<[rule: ConditionalRule, index: number]>>()
  for (const [index, rule] of rules.entries()) {
    const existing = byRange.get(rule.range)
    if (existing) {
      existing.push([rule, index])
    } else {
      byRange.set(rule.range, [[rule, index]])
    }
  }

  const elements: string[] = []

  for (const [range, rangeRules] of byRange) {
    const cfRuleElements: string[] = []

    for (const [rule, index] of rangeRules) {
      cfRuleElements.push(serializeCfRule(rule, index, styles))
    }

    elements.push(xmlElement("conditionalFormatting", { sqref: range }, cfRuleElements))
  }

  return elements
}

/**
 * Attributes of a `<cfvo>`. A `formula` threshold is formula text like the
 * `<formula>` child, so it takes the same stored form: `_xlfn.` on newer
 * functions (#597). The other types hold a number or a percentage.
 */
function cfvoAttributes(cfvo: { type: string; value?: string }): Record<string, string> {
  const attrs: Record<string, string> = { type: cfvo.type }
  if (cfvo.value !== undefined) {
    attrs["val"] = cfvo.type === "formula" ? addFuturePrefixes(cfvo.value) : cfvo.value
  }
  return attrs
}

/** Serialize a single `<cfRule>` element. `index` is the rule's place in the sheet's rules. */
function serializeCfRule(rule: ConditionalRule, index: number, styles: StylesCollector): string {
  const attrs: Record<string, string | number | boolean> = {
    type: rule.type,
    priority: rule.priority,
  }

  // Register dxf style and set dxfId
  if (rule.style) {
    attrs["dxfId"] = styles.addDxf(rule.style)
  }

  if (rule.operator) {
    attrs["operator"] = rule.operator
  }

  if (rule.stopIfTrue) {
    attrs["stopIfTrue"] = true
  }

  // Text-based rule attributes
  if (rule.text !== undefined) {
    attrs["text"] = rule.text
  }

  const children: string[] = []

  // Formulas
  if (rule.formula !== undefined) {
    const formulas = Array.isArray(rule.formula) ? rule.formula : [rule.formula]
    // Same stored form as a cell formula: `_xlfn.` on newer functions (#597).
    for (const f of formulas) {
      children.push(xmlElement("formula", undefined, xmlEscape(addFuturePrefixes(f))))
    }
  }

  // Color scale
  if (rule.type === "colorScale" && rule.colorScale) {
    const csChildren: string[] = []
    for (const cfvo of rule.colorScale.cfvo) {
      csChildren.push(xmlSelfClose("cfvo", cfvoAttributes(cfvo)))
    }
    // Colour scale and data bar colours used to be written as given, so a
    // 6-digit value — which every other colour field accepts — went out as
    // an invalid `rgb` (CT_Color/@rgb is four bytes). See #595.
    for (const color of rule.colorScale.colors) {
      csChildren.push(xmlSelfClose("color", { rgb: toArgb(color) }))
    }
    children.push(xmlElement("colorScale", undefined, csChildren))
  }

  // Data bar
  if (rule.type === "dataBar" && rule.dataBar) {
    const dbChildren: string[] = []
    for (const cfvo of rule.dataBar.cfvo) {
      dbChildren.push(xmlSelfClose("cfvo", cfvoAttributes(cfvo)))
    }
    dbChildren.push(xmlSelfClose("color", { rgb: toArgb(rule.dataBar.color) }))
    children.push(xmlElement("dataBar", undefined, dbChildren))
  }

  // Icon set
  if (rule.type === "iconSet" && rule.iconSet) {
    const isAttrs: Record<string, string | boolean> = {
      iconSet: rule.iconSet.iconSet,
    }
    if (rule.iconSet.reverse) isAttrs["reverse"] = true
    if (rule.iconSet.showValue === false) isAttrs["showValue"] = false

    const isChildren: string[] = []
    for (const cfvo of rule.iconSet.cfvo) {
      isChildren.push(xmlSelfClose("cfvo", cfvoAttributes(cfvo)))
    }
    children.push(xmlElement("iconSet", isAttrs, isChildren))
  }

  // `extLst` is the last child of CT_CfRule
  if (isSolidDataBar(rule)) {
    children.push(
      xmlElement("extLst", undefined, [
        xmlElement("ext", { uri: DATA_BAR_RULE_EXT_URI, "xmlns:x14": NS_X14 }, [
          xmlElement("x14:id", undefined, dataBarExtId(index)),
        ]),
      ]),
    )
  }

  if (children.length > 0) {
    return xmlElement("cfRule", attrs, children)
  }
  return xmlSelfClose("cfRule", attrs)
}

const NS_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
const NS_XM = "http://schemas.microsoft.com/office/excel/2006/main"
const DATA_BAR_RULE_EXT_URI = "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"
const CONDITIONAL_FORMATTINGS_EXT_URI = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}"

function isSolidDataBar(rule: ConditionalRule): boolean {
  return rule.type === "dataBar" && rule.dataBar?.gradient === false
}

/** Links a `<cfRule>` to its `<x14:cfRule>`. It only has to be unique within the sheet. */
function dataBarExtId(index: number): string {
  return `{00000000-0000-0000-0001-${String(index + 1).padStart(12, "0")}}`
}

/**
 * The worksheet `<ext>` that makes data bars solid, or `undefined` when no
 * rule asks for it. The 2007 `<dataBar>` has no fill attribute and Excel
 * always draws it as a gradient, so a solid bar needs an `<x14:dataBar>`
 * next to it (#696). The lengths are the ones Excel stores for its own data
 * bars; without them the x14 defaults (10 and 90) apply.
 */
export function serializeDataBarExt(rules: ConditionalRule[] | undefined): string | undefined {
  const elements: string[] = []
  for (const [index, rule] of (rules ?? []).entries()) {
    if (!isSolidDataBar(rule)) continue
    const cfvos = rule.dataBar!.cfvo.map((cfvo) => {
      const { type, val } = cfvoAttributes(cfvo)
      // The 2007 spelling allows a `val` on these two, the x14 one allows no formula
      if (val === undefined || type === "min" || type === "max") {
        return xmlSelfClose("x14:cfvo", { type })
      }
      return xmlElement("x14:cfvo", { type }, [xmlElement("xm:f", undefined, xmlEscape(val))])
    })
    elements.push(
      xmlElement("x14:conditionalFormatting", { "xmlns:xm": NS_XM }, [
        xmlElement("x14:cfRule", { type: "dataBar", id: dataBarExtId(index) }, [
          xmlElement("x14:dataBar", { minLength: 0, maxLength: 100, gradient: 0 }, [
            ...cfvos,
            xmlSelfClose("x14:axisColor", { rgb: "FF000000" }),
          ]),
        ]),
        xmlElement("xm:sqref", undefined, xmlEscape(rule.range)),
      ]),
    )
  }
  if (elements.length === 0) return undefined

  return xmlElement("ext", { uri: CONDITIONAL_FORMATTINGS_EXT_URI, "xmlns:x14": NS_X14 }, [
    xmlElement("x14:conditionalFormattings", undefined, elements),
  ])
}

// ── Sparkline Serialization ─────────────────────────────────────────

const NS_XR2 = "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2"
const SPARKLINE_EXT_URI = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"

/**
 * Serialize sparklines into an `<ext>` XML block with `<x14:sparklineGroups>`.
 * Each sparkline gets its own sparklineGroup for simplicity.
 */
function serializeSparklines(sparklines: Sparkline[]): string {
  // Group sparklines by type+color+markers to form sparkline groups
  // For simplicity, each sparkline is its own group (matching Excel behavior for independent sparklines)
  const sparklineGroupElements: string[] = []

  let uidCounter = 1
  for (const sp of sparklines) {
    const groupAttrs: Record<string, string> = {}

    const spType = sp.type ?? "line"
    if (spType !== "line") {
      // "stacked" maps to OOXML "stacked" (win/loss)
      groupAttrs["type"] = spType
    }
    groupAttrs["displayEmptyCellsAs"] = "gap"

    // Generate a UID for this group
    const uid = `{00000000-0000-0000-0000-${String(uidCounter++).padStart(12, "0")}}`
    groupAttrs["xr2:uid"] = uid

    if (sp.markers) {
      groupAttrs["markers"] = "1"
    }

    const groupChildren: string[] = []

    // Color series
    const color = sp.color ?? "376092"
    groupChildren.push(xmlSelfClose("x14:colorSeries", { rgb: toArgb(color) }))

    // Sparkline element
    const sparklineEl = xmlElement("x14:sparkline", undefined, [
      xmlElement("xm:f", undefined, sp.dataRange),
      xmlElement("xm:sqref", undefined, sp.location),
    ])

    groupChildren.push(xmlElement("x14:sparklines", undefined, [sparklineEl]))

    sparklineGroupElements.push(xmlElement("x14:sparklineGroup", groupAttrs, groupChildren))
  }

  const sparklineGroupsEl = xmlElement(
    "x14:sparklineGroups",
    { "xmlns:xm": NS_XM },
    sparklineGroupElements,
  )

  return xmlElement(
    "ext",
    {
      uri: SPARKLINE_EXT_URI,
      "xmlns:x14": NS_X14,
      "xmlns:xr2": NS_XR2,
    },
    [sparklineGroupsEl],
  )
}

/**
 * Character offset in a rendered document at which `parts[index]` starts.
 *
 * `xmlDocument` prepends a declaration and the root open tag, then joins
 * the parts in order — so the offset is that prefix plus the lengths of
 * everything before `index`. Derived from the rendered string rather than
 * assumed, so a change to how the prologue is written cannot silently
 * move it.
 */
function offsetOfPart(xml: string, parts: string[], index: number): number {
  const body = parts.join("")
  const bodyStart = body.length === 0 ? xml.lastIndexOf("</worksheet>") : xml.indexOf(body)
  if (bodyStart < 0) return xml.lastIndexOf("</worksheet>")

  let offset = bodyStart
  for (let i = 0; i < index; i++) offset += parts[i]!.length
  return offset
}
