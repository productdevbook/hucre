// ── ODS Writer ──────────────────────────────────────────────────────
// Generates valid OpenDocument Spreadsheet (.ods) files.

import type {
  WriteOptions,
  WriteOutput,
  CellStyle,
  ColumnDef,
  ColumnRange,
  RowDef,
  CellValue,
  WorkbookProperties,
  WriteSheet,
  Cell,
  MergeRange,
  NamedRange,
  RichTextRun,
} from "../_types"
import { dateToSerial } from "../_date"
import { MAX_COL_INDEX, MAX_ROW_INDEX } from "../limits"
import { isoDate } from "../_iso"
import { reconcileRowEdit } from "../_opened-values"
import { ZipWriter } from "../zip/writer"
import { validPropertyDate, parseCellKey, validateSheetNames } from "../_validate"
import { unwrapCellValue } from "../xlsx/hyperlink"
import {
  dropIllegalXmlChars,
  xmlDeclaration,
  xmlDocument,
  xmlElement,
  xmlEscapeAttr,
  xmlSelfClose,
} from "../xml/writer"
import { XmlChunker } from "../xml/chunker"
import { toRanges } from "../cell-utils"
import { splitInlineCellsInSheets, toCellValues } from "../_inline-cells"

import {
  createStyleCollector,
  getOrCreateStyleName,
  timeKind,
  getOrCreateTextStyleName,
  layoutStyleName,
  odsColor,
  odsEscape,
  type StyleCollector,
} from "./style-writer"
import { lengthFromChars } from "./units"
import { viewSettings } from "./settings"
import { excelFormulaToOds } from "./formula-writer"
import { createValidationWriter, type SheetValidations } from "./validation"
import { colToLetter } from "../_cell-address"
import { fullRange } from "./address"
import { flattenSpan, outlineLevel, outlineTags } from "./outline"
import { databaseRanges } from "./filter"
import { createConditionalWriter, type ConditionalWriter } from "./conditional"
import { protectionAttributes, protectionElement } from "./protection"
import { createPictures, sheetFrames, withFrames, type Pictures } from "./images"
import { masterPageName, printStyles, titleSpan } from "./print"

export { odsEscape }

const encoder = /* @__PURE__ */ new TextEncoder()

// ── ODS Namespaces ──────────────────────────────────────────────────

const NS_OFFICE = "urn:oasis:names:tc:opendocument:xmlns:office:1.0"
const NS_TABLE = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"
const NS_TEXT = "urn:oasis:names:tc:opendocument:xmlns:text:1.0"
const NS_STYLE = "urn:oasis:names:tc:opendocument:xmlns:style:1.0"
const NS_FO = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
const NS_NUMBER = "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0"
const NS_SVG = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
const NS_META = "urn:oasis:names:tc:opendocument:xmlns:meta:1.0"
const NS_DC = "http://purl.org/dc/elements/1.1/"
const NS_XLINK = "http://www.w3.org/1999/xlink"
const NS_DRAW = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
const NS_CALCEXT = "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"
const NS_LOEXT = "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"
const NS_OF = "urn:oasis:names:tc:opendocument:xmlns:of:1.2"

export const MIMETYPE = "application/vnd.oasis.opendocument.spreadsheet"

// ── Helpers ─────────────────────────────────────────────────────────

/**
 * Format a number for display in <text:p>.
 * - Integers (including floats with no fractional part like 12.0) → "12"
 * - Floats → reasonable decimal places, no floating-point artifacts
 */
export function formatNumberDisplay(value: number): string {
  if (Number.isInteger(value)) return String(value)
  // Use toPrecision(15) to avoid floating-point artifacts (JS has ~17 significant digits),
  // then parseFloat to strip trailing zeros
  return String(parseFloat(value.toPrecision(15)))
}

function formatOdsDate(date: Date): string {
  // Preserve milliseconds and four-digit years in every ODS writer.
  // Extended XML years omit the "+" and any padding beyond four digits.
  const full = isoDate(date)
  const iso = full.endsWith(".000Z") ? full.slice(0, -5) + "Z" : full
  const year = date.getUTCFullYear()
  if (year > 9999) return year + iso.slice(7)
  if (year < 0) return "-" + String(-year).padStart(4, "0") + iso.slice(7)
  return iso
}

export function formatOdsDateValue(date: Date): string {
  // Spreadsheet cells store a zone-less UTC value, metadata includes Z.
  return formatOdsDate(date).slice(0, -1)
}

/**
 * Collect named ranges by parent for the optional named-expressions blocks.
 *
 * ODF spells a range `$Sheet1.$A$1:$Sheet1.$B$5` where Excel writes
 * `Sheet1!$A$1:$B$5`: the sheet is prefixed with `$` and joined by a dot,
 * and *both* halves carry it. A name whose range this cannot parse is
 * dropped rather than written malformed — `table:cell-range-address` is
 * required by the grammar, so a half-built one would invalidate the
 * document for the sake of a name nobody can resolve.
 *
 * ODF 1.3 Part 3 §9.4.11 scopes names by their parent element. Group
 * once so each sheet can emit its block without scanning other names.
 */
function groupNamedRanges(ranges: NamedRange[] | undefined) {
  const groups = new Map<string | undefined, string[]>()
  for (const named of ranges ?? []) {
    const owner = named.scope ? rangeLocator(named.scope) : undefined
    const target = excelRangeToOdsAddress(named.range, owner)
    if (!target) continue
    // ODF §19.597.8 requires a base whenever either endpoint is relative.
    // Scope and target may point to different sheets.
    const locator = owner ?? target.locator
    const base =
      named.baseCell && !named.baseCell.includes(":")
        ? excelRangeToOdsAddress(named.baseCell, locator)?.address
        : undefined
    let children = groups.get(named.scope)
    if (!children) {
      children = []
      groups.set(named.scope, children)
    }
    children.push(
      xmlSelfClose("table:named-range", {
        "table:name": named.name,
        "table:cell-range-address": target.address,
        "table:base-cell-address":
          base ?? (owner || target.relative ? `${locator}.$A$1` : undefined),
      }),
    )
  }

  return groups
}

function appendNames(children: string[], names?: string[]): void {
  if (names) children.push(xmlElement("table:named-expressions", undefined, names))
}

/** `Sheet1!$A$1:$B$2` -> `$Sheet1.$A$1:$Sheet1.$B$2`, or undefined. */
function excelRangeToOdsAddress(range: string, owner?: string) {
  const match =
    /^(?:(?:'([^']*(?:''[^']*)*)'|([A-Za-z_][\w.]*))!)?(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?$/.exec(
      range.trim(),
    )
  if (!match) return undefined

  const sheet = match[1] !== undefined ? match[1].replace(/''/g, "'") : match[2]
  const locator = sheet ? rangeLocator(sheet) : owner
  if (!locator) return undefined
  const start = `${locator}.${match[3]}`
  const absolute = /^\$[A-Z]+\$\d+$/
  return {
    address: match[4] ? `${start}:${locator}.${match[4]}` : start,
    locator,
    relative: !absolute.test(match[3]!) || (match[4] !== undefined && !absolute.test(match[4])),
  }
}

function rangeLocator(sheet: string): string {
  // The grammar's own regular expression for `cell-range-address` allows
  // a sheet name to be either a run with no dot, space or apostrophe in
  // it, or a quoted string. `$My Sheet.$A$1` is neither, and jing said so
  // — the round trip did not, because this reader is lenient about it.
  const quoted = /^[^.' ]+$/.test(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`
  return odsSheetLocator(quoted)
}

// ── Formula Conversion ──────────────────────────────────────────────

/**
 * The sheet part of an OpenFormula reference. It lives *inside* the
 * brackets and carries `$` to mark the sheet absolute, the way LibreOffice
 * writes it: `[$Sheet2.A1]`. A local reference has no sheet part at all,
 * just the dot: `[.A1]`.
 */
function odsSheetLocator(sheet: string | undefined): string {
  return sheet ? `$${sheet}` : ""
}

// ── Cell Serialization ──────────────────────────────────────────────

export interface CellContext {
  /** Cell override from sheet.cells */
  cellOverride?: Partial<Cell>
  /** Style name to apply (from style collector) */
  styleName?: string
  /** Name of the content validation covering the cell */
  validation?: string
  /** Write a `Date` value as `office:value-type="time"`. */
  time?: boolean
  /** Merge span attributes */
  colSpan?: number
  rowSpan?: number
}

/** Serialize rich-text runs as `<text:span>`s, styled per run. */
function richTextSpans(runs: RichTextRun[], collector: StyleCollector): string {
  let out = ""
  for (const run of runs) {
    const text = odsEscape(run.text)
    const styleName = run.font ? getOrCreateTextStyleName(collector, run.font) : ""
    out += styleName ? xmlElement("text:span", { "text:style-name": styleName }, text) : text
  }
  return out
}

/**
 * The `<text:p>` holding a cell's visible content: the rich-text runs when
 * the cell has any, otherwise `display`.
 *
 * In ODF the anchor of a hyperlink *is* the cell's text, so a link on a
 * number, a date or a boolean is written exactly like one on a string —
 * the typed value stays in `office:value` / `office:date-value` beside it.
 * `Hyperlink.display` therefore replaces the text rather than sitting next
 * to it as it does in OOXML; a string cell whose display text differs from
 * its value reads back as the display text, because that is the only text
 * the format stores.
 */
function cellTextP(
  display: string,
  ctx: CellContext | undefined,
  collector: StyleCollector,
): string {
  const runs = ctx?.cellOverride?.richText
  const hyperlink = ctx?.cellOverride?.hyperlink
  if (!runs && !hyperlink) {
    return display ? `<text:p>${odsEscape(display)}</text:p>` : "<text:p/>"
  }

  let content = runs && runs.length > 0 ? richTextSpans(runs, collector) : odsEscape(display)
  if (hyperlink) {
    // A display that only repeats the runs must not flatten them.
    const { display: shown } = hyperlink
    const anchor =
      shown === undefined || shown === runs?.map((run) => run.text).join("")
        ? content
        : odsEscape(shown)
    content = xmlElement(
      "text:a",
      { "xlink:href": dropIllegalXmlChars(hyperlink.target), "xlink:type": "simple" },
      anchor,
    )
  }
  return xmlElement("text:p", undefined, content)
}

const TIME_FORMAT = "hh:mm:ss"

/**
 * The style a cell is written with, and whether its `Date` is a time value.
 * Calc counts a `date-value` from 1899-12-30, a day before Excel does below
 * serial 60, so a time must not be written as a date there.
 */
export function odsCellStyle(
  value: CellValue,
  style: CellStyle | undefined,
): { style: CellStyle | undefined; time: boolean } {
  if (!(value instanceof Date)) return { style, time: false }
  const serial = dateToSerial(value)
  const kind = timeKind(style?.numFmt)
  if (kind === "elapsed" || (kind === "clock" && serial < 60)) return { style, time: true }
  if (kind === undefined && serial >= 0 && serial < 1) {
    return { style: { ...style, numFmt: TIME_FORMAT }, time: true }
  }
  return { style, time: false }
}

/** An Excel serial as the `office:time-value` duration and its display text. */
export function formatOdsTime(serial: number): { value: string; text: string } {
  const total = Math.round(Math.abs(serial) * 86_400_000)
  const two = (part: number) => String(part).padStart(2, "0")
  const hours = two(Math.floor(total / 3_600_000))
  const minutes = two(Math.floor(total / 60_000) % 60)
  const ms = total % 1000
  const seconds = two(Math.floor(total / 1000) % 60) + (ms ? `.${String(ms).padStart(3, "0")}` : "")
  const sign = serial < 0 && total ? "-" : ""
  return {
    value: `${sign}PT${hours}H${minutes}M${seconds}S`,
    text: `${sign}${hours}:${minutes}:${seconds}`,
  }
}

export function cellToOds(
  value: CellValue,
  ctx: CellContext | undefined,
  collector: StyleCollector,
): string {
  let attrs = ""

  if (ctx?.styleName) {
    attrs += ` table:style-name="${xmlEscapeAttr(ctx.styleName)}"`
  }
  if (ctx?.validation) {
    attrs += ` table:content-validation-name="${xmlEscapeAttr(ctx.validation)}"`
  }
  if (ctx?.colSpan && ctx.colSpan > 1) {
    attrs += ` table:number-columns-spanned="${ctx.colSpan}"`
  }
  if (ctx?.rowSpan && ctx.rowSpan > 1) {
    attrs += ` table:number-rows-spanned="${ctx.rowSpan}"`
  }

  const formula = ctx?.cellOverride?.formula
  if (formula) {
    const translated = excelFormulaToOds(formula, collector.definedNames)
    if (translated === undefined) value ??= ctx.cellOverride!.formulaResult ?? null
    else attrs += ` table:formula="${xmlEscapeAttr(translated)}"`
  }

  // Hyperlink
  const hyperlink = ctx?.cellOverride?.hyperlink
  const richText = ctx?.cellOverride?.richText

  // A rich-text cell keeps its content in the runs and carries no scalar
  // value, so every branch below would have skipped it and written an empty
  // cell — the text simply vanished from content.xml. The runs win over
  // `value` the same way they do in the XLSX writer. See #405.
  if (richText && richText.length > 0) {
    return textCell(attrs + ' office:value-type="string"', cellTextP("", ctx, collector))
  }

  if (value === null || value === undefined) {
    // A hyperlink with its own display text still has something to show in
    // an otherwise empty cell; a bare target has no anchor text to use.
    if (hyperlink?.display !== undefined) {
      return textCell(attrs + ' office:value-type="string"', cellTextP("", ctx, collector))
    }
    return `<table:table-cell${attrs}/>`
  }

  if (typeof value === "string") {
    return textCell(attrs + ' office:value-type="string"', cellTextP(value, ctx, collector))
  }

  if (typeof value === "number") {
    // NaN / Infinity are not valid ODF floats — office:value="NaN" makes
    // LibreOffice read garbage. The XLSX writer already emits an empty
    // cell for these; ODS never got the same treatment. See #364.
    if (!Number.isFinite(value)) return `<table:table-cell${attrs}/>`
    return textCell(
      `${attrs} office:value-type="float" office:value="${value}"`,
      cellTextP(formatNumberDisplay(value), ctx, collector),
    )
  }

  if (typeof value === "boolean") {
    return textCell(
      `${attrs} office:value-type="boolean" office:boolean-value="${value ? "true" : "false"}"`,
      cellTextP(value ? "TRUE" : "FALSE", ctx, collector),
    )
  }

  if (value instanceof Date) {
    // An unparseable Date produced office:date-value="NaN-NaN-NaNT..."
    // — a corrupt file rather than an error. Emit an empty cell, the same
    // way non-finite numbers are handled. See #364.
    if (Number.isNaN(value.getTime())) return `<table:table-cell${attrs}/>`
    if (ctx?.time) {
      const time = formatOdsTime(dateToSerial(value))
      return textCell(
        `${attrs} office:value-type="time" office:time-value="${time.value}"`,
        cellTextP(time.text, ctx, collector),
      )
    }
    const dateStr = formatOdsDateValue(value)
    return textCell(
      `${attrs} office:value-type="date" office:date-value="${dateStr}"`,
      cellTextP(dateStr, ctx, collector),
    )
  }

  return `<table:table-cell${attrs}/>`
}

function textCell(attrs: string, text: string): string {
  return `<table:table-cell${attrs}>${text}</table:table-cell>`
}

// ── Merge helpers ───────────────────────────────────────────────────

/** Build a set of covered cell positions from merge ranges */
function buildMergeMap(
  merges: MergeRange[] | undefined,
  lastCols: Map<number, number>,
): {
  /** Cells that are the start of a merge: "row,col" → { colSpan, rowSpan } */
  starts: Map<string, { colSpan: number; rowSpan: number }>
  /** Cells covered by a merge (not the start cell) */
  covered: Set<string>
} {
  const starts = new Map<string, { colSpan: number; rowSpan: number }>()
  const covered = new Set<string>()

  if (!merges) return { starts, covered }

  for (const m of merges) {
    const colSpan = m.endCol - m.startCol + 1
    const rowSpan = m.endRow - m.startRow + 1
    starts.set(`${m.startRow},${m.startCol}`, { colSpan, rowSpan })

    for (let r = m.startRow; r <= m.endRow; r++) {
      if (m.endCol > (lastCols.get(r) ?? -1)) lastCols.set(r, m.endCol)
      for (let c = m.startCol; c <= m.endCol; c++) {
        if (r === m.startRow && c === m.startCol) continue
        covered.add(`${r},${c}`)
      }
    }
  }

  return { starts, covered }
}

// ── Columns and rows ────────────────────────────────────────────────

/** `<table:table-column>` runs covering the data and any sized or hidden column. */
function columnElements(
  sheet: WriteSheet,
  dataColumns: number,
  layouts: Map<string, string>,
  titles: [number, number] | undefined,
  collector: StyleCollector,
  styles: Array<CellStyle | undefined>,
): string[] {
  const attrs: Array<Record<string, string>> = []
  const levels = new Map<number, number>()
  const collapsed = new Set<number>()
  const breaks = breaksBefore(sheet.colBreaks, MAX_COL_INDEX)
  const style = (col: number, width: number | undefined) => {
    while (attrs.length <= col) attrs.push({})
    const properties: Record<string, string> = {}
    if (breaks.has(col)) properties["fo:break-before"] = "page"
    const own = width ?? sheet.defaultColWidth
    if (own !== undefined && Number.isFinite(own)) {
      properties["style:column-width"] = lengthFromChars(own)
    }
    if (Object.keys(properties).length) {
      attrs[col]!["table:style-name"] = layoutStyleName(layouts, "table-column", properties)
    }
  }
  const set = (col: number, column: ColumnDef | ColumnRange) => {
    const { width, hidden } = column
    const level = outlineLevel(column.outlineLevel)
    if (column.collapsed) collapsed.add(col)
    const cellStyle = columnStyle(column)
    if (width === undefined && !hidden && !level && !cellStyle) return
    style(col, width)
    const name = cellStyle && getOrCreateStyleName(collector, cellStyle)
    if (name) {
      styles[col] = cellStyle
      attrs[col]!["table:default-cell-style-name"] = name
    }
    if (level) levels.set(col, level)
    if (hidden) attrs[col]!["table:visibility"] = "collapse"
  }
  // As in XLSX: an entry of `columns` claims its column even when it sets
  // nothing, and of two ranges the earlier wins.
  const claimed: boolean[] = []
  const claim = (col: number, column: ColumnDef | ColumnRange) => {
    if (claimed[col]) return
    claimed[col] = true
    set(col, column)
  }
  sheet.columns?.forEach((column, c) => claim(c, column))
  for (const range of sheet.columnRanges ?? []) {
    for (let c = range.start; c <= Math.min(range.end, MAX_COL_INDEX); c++) {
      claim(c, range)
    }
  }
  for (const col of breaks) {
    if (!attrs[col]?.["table:style-name"]) style(col, undefined)
  }
  while (attrs.length < Math.max(dataColumns, titles ? titles[1] + 1 : 0)) attrs.push({})
  if (sheet.defaultColWidth !== undefined) {
    while (attrs.length <= MAX_COL_INDEX) attrs.push({})
    for (let c = 0; c < attrs.length; c++) {
      if (!attrs[c]!["table:style-name"]) style(c, undefined)
    }
  }

  flattenSpan(levels, titles)
  const summaryRight = sheet.outlineProperties?.summaryRight ?? true
  const tags = outlineTags(
    levels,
    "table:table-column-group",
    (col) => collapsed.has(col),
    summaryRight,
  )
  const out: string[] = []
  let titleStart = 0
  for (let c = 0; c < attrs.length;) {
    const groups = tags(c)
    if (groups) out.push(groups)
    if (c === titles?.[0]) titleStart = out.length
    const run = attrs[c]!
    let end = c + 1
    while (
      end < attrs.length &&
      end !== titles?.[0] &&
      end - 1 !== titles?.[1] &&
      levels.get(end) === levels.get(c) &&
      attrs[end]!["table:style-name"] === run["table:style-name"] &&
      attrs[end]!["table:visibility"] === run["table:visibility"] &&
      attrs[end]!["table:default-cell-style-name"] === run["table:default-cell-style-name"]
    ) {
      end++
    }
    if (end - c > 1) run["table:number-columns-repeated"] = String(end - c)
    out.push(xmlSelfClose("table:table-column", run))
    if (end - 1 === titles?.[1]) wrapHeader(out, titleStart, "columns")
    c = end
  }
  const closing = tags(attrs.length)
  if (closing) out.push(closing)
  return out
}

const columnStyle = (column: ColumnDef | ColumnRange): CellStyle | undefined => {
  const numFmt = "numFmt" in column ? column.numFmt : undefined
  return numFmt ? { numFmt, ...column.style } : column.style
}

/** The indices that start a page: the model names the last one of the page before. */
function breaksBefore(breaks: number[] | undefined, last: number): Set<number> {
  const out = new Set<number>()
  for (const index of breaks ?? []) if (index >= 0 && index < last) out.add(index + 1)
  return out
}

/** The `<table:table-row>` attributes of the rows that state more than their cells. */
function rowAttributes(sheet: WriteSheet, layouts: Map<string, string>, collector: StyleCollector) {
  const styles = new Map<number, string>()
  const out = new Map<number, Record<string, string>>()
  const breaks = breaksBefore(sheet.rowBreaks, MAX_ROW_INDEX)
  const add = (row: number, { height = sheet.defaultRowHeight, hidden, style }: RowDef) => {
    const properties: Record<string, string> = {}
    if (breaks.has(row)) properties["fo:break-before"] = "page"
    if (height !== undefined && height > 0 && Number.isFinite(height)) {
      properties["style:row-height"] = `${height}pt`
      properties["style:use-optimal-row-height"] = "false"
    }
    const attrs: Record<string, string> = {}
    if (Object.keys(properties).length) {
      attrs["table:style-name"] = layoutStyleName(layouts, "table-row", properties)
    }
    if (hidden) attrs["table:visibility"] = "collapse"
    const name = style && getOrCreateStyleName(collector, style)
    if (name) styles.set(row, name)
    if (Object.keys(attrs).length) out.set(row, attrs)
  }
  for (const row of breaks) add(row, {})
  for (const [row, def] of sheet.rowDefs ?? []) {
    if (row >= 0 && row <= MAX_ROW_INDEX) add(row, def)
  }
  return { attrs: out, styles }
}

function rowLevels(sheet: WriteSheet): Map<number, number> {
  const out = new Map<number, number>()
  for (const [row, def] of sheet.rowDefs ?? []) {
    const level = outlineLevel(def.outlineLevel)
    if (level && row >= 0 && row <= MAX_ROW_INDEX) out.set(row, level)
  }
  return out
}

// ── Row serialization with merge and cell override support ──────────

const sameRow = (a?: Record<string, string>, b?: Record<string, string>) =>
  a?.["table:style-name"] === b?.["table:style-name"] &&
  a?.["table:visibility"] === b?.["table:visibility"]

const validationAt = (areas: ReturnType<SheetValidations["row"]>, col: number) =>
  areas.find((area) => area.c1 <= col && col <= area.c2)?.name

function rowToOds(
  row: CellValue[],
  rowIndex: number,
  sheet: WriteSheet,
  mergeMap: { starts: Map<string, { colSpan: number; rowSpan: number }>; covered: Set<string> },
  styleCollector: StyleCollector,
  lastExtraCol: number,
  attrs: Record<string, string> | undefined,
  rowStyle: string | undefined,
  areas: ReturnType<SheetValidations["row"]> = [],
  styleNames: Map<CellStyle, string>,
  columnStyles: Array<CellStyle | undefined>,
  frames?: Map<number, string>,
): string {
  let cells = ""
  const merged = mergeMap.starts.size > 0
  const keyed = merged || !!sheet.cells

  // Trim only plain trailing blanks. Overrides and covered cells may
  // extend a row beyond its last value, even on a sheet with no grid.
  let lastMeaningful = row.length - 1
  while (lastMeaningful > lastExtraCol && row[lastMeaningful] == null) lastMeaningful--
  lastMeaningful = Math.max(lastMeaningful, lastExtraCol)
  for (const area of areas) lastMeaningful = Math.max(lastMeaningful, area.c2)

  // Calc misplaces a row's default style, so each cell of the row states it.

  let i = 0
  while (i <= lastMeaningful) {
    const key = keyed ? `${rowIndex},${i}` : ""

    // Check if this cell is covered by a merge
    if (merged && mergeMap.covered.has(key)) {
      const name = validationAt(areas, i)
      let count = 1
      while (
        !frames?.has(i) &&
        !frames?.has(i + count) &&
        i + count <= lastMeaningful &&
        mergeMap.covered.has(`${rowIndex},${i + count}`) &&
        validationAt(areas, i + count) === name
      ) {
        count++
      }
      const covered: Record<string, string> = {}
      if (name) covered["table:content-validation-name"] = name
      if (count > 1) covered["table:number-columns-repeated"] = String(count)
      const element = xmlSelfClose("table:covered-table-cell", covered)
      const pictures = frames?.get(i)
      cells += pictures ? withFrames(element, pictures) : element
      i += count
      continue
    }

    // Get cell override for values, formulas, hyperlinks, styles
    const entry = keyed ? sheet.cells?.get(key) : undefined
    const cellOverride = entry && reconcileRowEdit(entry, row[i])

    // The override's value wins, matching resolveRows in the XLSX writer.
    // Reading only from `row` meant an override past the row's last value
    // serialized as an empty cell even once the grid had been grown to
    // reach it. See #393.
    const cell =
      cellOverride?.value !== undefined ? cellOverride.value : i < row.length ? row[i] : null

    const mergeInfo = merged ? mergeMap.starts.get(key) : undefined
    const validation = areas.length ? validationAt(areas, i) : undefined

    let ctx: CellContext | undefined
    if (cellOverride || mergeInfo) {
      ctx = {
        cellOverride,
        colSpan: mergeInfo?.colSpan,
        rowSpan: mergeInfo?.rowSpan,
      }
    }

    // Only a date or an override can carry a style.
    if (cellOverride?.style || cell instanceof Date) {
      const inherited = sheet.rowDefs?.get(rowIndex)?.style ?? columnStyles[i]
      const { style, time } = odsCellStyle(cell ?? null, cellOverride?.style ?? inherited)
      if (time) (ctx ??= {}).time = true
      if (style) {
        let name = styleNames.get(style)
        if (name === undefined) {
          name = getOrCreateStyleName(styleCollector, style)
          styleNames.set(style, name)
        }
        // A style that shows nothing still replaces the row's and the column's.
        if (name || inherited) (ctx ??= {}).styleName = name || "Default"
      }
    }

    if (cell === null || cell === undefined) {
      if (!ctx && !frames?.has(i)) {
        // Plain empty cell — count consecutive empties
        let count = 1
        // A run of blanks ends where the validation over it changes.
        let end = lastMeaningful
        for (const { c1, c2 } of areas) {
          if (c1 > i) end = Math.min(end, c1 - 1)
          if (c2 >= i) end = Math.min(end, c2)
        }
        while (
          i + count <= end &&
          (i + count >= row.length || row[i + count] === null || row[i + count] === undefined) &&
          !(merged && mergeMap.covered.has(`${rowIndex},${i + count}`)) &&
          !(merged && mergeMap.starts.has(`${rowIndex},${i + count}`)) &&
          !sheet.cells?.has(`${rowIndex},${i + count}`) &&
          !frames?.has(i + count)
        ) {
          count++
        }
        const blank: Record<string, string> = {}
        if (rowStyle) blank["table:style-name"] = rowStyle
        if (validation) blank["table:content-validation-name"] = validation
        if (count > 1) blank["table:number-columns-repeated"] = String(count)
        cells += xmlSelfClose("table:table-cell", blank)
        i += count
        continue
      }
    }

    if (validation) (ctx ??= {}).validation = validation
    if (rowStyle && !ctx?.styleName) (ctx ??= {}).styleName = rowStyle
    const written = cellToOds(cell, ctx, styleCollector)
    const pictures = frames?.get(i)
    cells += pictures ? withFrames(written, pictures) : written
    i++
  }

  if (rowStyle) cells += rowFiller(rowStyle, lastMeaningful + 1)
  // ODF requires at least one cell in a row.
  cells ||= "<table:table-cell/>"
  return attrs
    ? xmlElement("table:table-row", attrs, cells)
    : `<table:table-row>${cells}</table:table-row>`
}

/** The cells from `col` to the edge of the grid, all in the row's style. */
function rowFiller(style: string, col: number): string {
  const count = MAX_COL_INDEX + 1 - col
  return count > 0
    ? xmlSelfClose("table:table-cell", {
        "table:style-name": style,
        "table:number-columns-repeated": String(count),
      })
    : ""
}

// ── content.xml ─────────────────────────────────────────────────────

/** Mark the elements from `start` on as the rows or columns every page repeats. */
function wrapHeader(children: string[], start: number, of: "rows" | "columns"): void {
  const header = children.splice(start)
  children.push(xmlElement(`table:table-header-${of}`, undefined, header))
}

function printRanges(sheet: WriteSheet): string | undefined {
  const locator = rangeLocator(sheet.name)
  const areas = sheet.pageSetup?.printArea
    ?.split(",")
    .map((area) => excelRangeToOdsAddress(fullRange(area.trim()), locator)?.address)
    .filter(Boolean)
  return areas?.length ? areas.join(" ") : undefined
}

/** The table style a sheet needs for being hidden or having a tab colour. */
function tableStyleName(
  sheet: WriteSheet,
  index: number,
  layouts: Map<string, string>,
): string | undefined {
  const properties: Record<string, string> = {}
  if (sheet.hidden || sheet.veryHidden) properties["table:display"] = "false"
  const color = odsColor(sheet.view?.tabColor)
  if (color) properties["table:tab-color"] = color
  if (sheet.view?.rightToLeft) properties["style:writing-mode"] = "rl-tb"
  const master = masterPageName(sheet, index)
  return master || Object.keys(properties).length
    ? layoutStyleName(layouts, "table", properties, master)
    : undefined
}

const operandTranslator = (names: ReadonlySet<string>) => (formula: string) =>
  excelFormulaToOds(formula, names)?.slice("of:=".length)

const definedNames = (options: WriteOptions): ReadonlySet<string> =>
  new Set(options.namedRanges?.map((named) => named.name.toLowerCase()))

const sheetAddress = (range: string, sheet: string) =>
  excelRangeToOdsAddress(fullRange(range), rangeLocator(sheet))?.address

/** content.xml in encoded pieces, so a large sheet is never one string. */
function writeContentXml(
  options: WriteOptions,
  pictures: Pictures,
  conditional: ConditionalWriter,
): Uint8Array[] {
  const { sheets } = options

  const styleCollector = createStyleCollector()
  styleCollector.definedNames = definedNames(options)
  const validations = createValidationWriter(
    operandTranslator(styleCollector.definedNames),
    odsEscape,
  )
  const styleNames = new Map<CellStyle, string>()
  const names = groupNamedRanges(options.namedRanges)
  const layouts = new Map<string, string>()

  // First pass: collect styles and build table XML (deferred because styles go before body)
  const bodies: Array<{ chunks: Uint8Array[]; rest: string }> = []

  for (const sheet of sheets) {
    const chunker = new XmlChunker()
    const body: Uint8Array[] = []
    const emit = (xml: string) => {
      const chunk = chunker.push(xml)
      if (chunk) body.push(chunk)
    }

    // Resolve rows from rows or data
    let rows: CellValue[][] = []
    if (sheet.rows) {
      rows = toCellValues(sheet.rows)
    } else if (sheet.data && sheet.columns) {
      // Generate header row + data rows from objects
      const keys = sheet.columns.map((c) => c.key ?? c.header ?? "")
      const hasHeaders = sheet.columns.some((c) => c.header)

      if (hasHeaders) {
        const headerRow = sheet.columns.map((c) => c.header ?? c.key ?? "")
        rows.push(headerRow)
      }

      for (const item of sheet.data) {
        const row = keys.map((k) => (k in item ? unwrapCellValue(item[k]) : null))
        rows.push(row)
      }
    }

    // Track the last merge or override each row must retain when trimmed.
    // Using the sheet width here misses overrides beyond the grid and
    // makes every short row scan to the end of the widest one.
    const lastCols = new Map<number, number>()
    const merges = toRanges(sheet.merges)
    const mergeMap = buildMergeMap(merges, lastCols)
    let rowCount = rows.length
    let colCount = 0
    for (const row of rows) colCount = Math.max(colCount, row.length)
    for (const merge of merges ?? []) {
      rowCount = Math.max(rowCount, merge.endRow + 1)
      colCount = Math.max(colCount, merge.endCol + 1)
    }
    if (sheet.cells) {
      for (const key of sheet.cells.keys()) {
        const { row: r, col: c } = parseCellKey(key)
        if (rows[r]?.[c] != null) continue
        rowCount = Math.max(rowCount, r + 1)
        colCount = Math.max(colCount, c + 1)
        if (c > (lastCols.get(r) ?? -1)) lastCols.set(r, c)
      }
    }

    const valid = validations.sheet(sheet.name, sheet.dataValidations)
    rowCount = Math.max(rowCount, valid.rowCount)
    colCount = Math.max(colCount, valid.colCount)
    const locator = rangeLocator(sheet.name)
    const frames = sheetFrames(
      pictures,
      sheet,
      (row, col) => `${locator}.${colToLetter(col)}${row + 1}`,
    )
    for (const [r, cols] of frames) {
      rowCount = Math.max(rowCount, r + 1)
      for (const c of cols.keys()) {
        colCount = Math.max(colCount, c + 1)
        if (c > (lastCols.get(r) ?? -1)) lastCols.set(r, c)
      }
    }

    const titleRows = titleSpan(sheet.pageSetup?.printTitlesRow)
    const titleColumns = titleSpan(sheet.pageSetup?.printTitlesColumn)
    if (titleRows) rowCount = Math.max(rowCount, titleRows[1] + 1)
    const columnStyles: Array<CellStyle | undefined> = []
    const columns = columnElements(
      sheet,
      colCount,
      layouts,
      titleColumns,
      styleCollector,
      columnStyles,
    )
    const { attrs: rowAttrs, styles: rowStyles } = rowAttributes(sheet, layouts, styleCollector)
    // What a row without a `rowDefs` entry states.
    const plain: Record<string, string> | undefined =
      sheet.defaultRowHeight === undefined
        ? undefined
        : {
            "table:style-name": layoutStyleName(layouts, "table-row", {
              "style:row-height": `${sheet.defaultRowHeight}pt`,
              "style:use-optimal-row-height": "false",
            }),
          }
    for (const r of rowAttrs.keys()) rowCount = Math.max(rowCount, r + 1)
    for (const r of rowStyles.keys()) rowCount = Math.max(rowCount, r + 1)
    const levels = rowLevels(sheet)
    for (const r of levels.keys()) rowCount = Math.max(rowCount, r + 1)
    flattenSpan(levels, titleRows)
    const groupTags = outlineTags(
      levels,
      "table:table-row-group",
      (row) => sheet.rowDefs?.get(row)?.collapsed === true,
      sheet.outlineProperties?.summaryBelow ?? true,
    )
    // ODF requires both a column and a row once a table has either.
    if (rowCount > 0 || columns.length > 0) {
      rowCount = Math.max(rowCount, 1)
      if (!columns.length) columns.push(xmlSelfClose("table:table-column"))
    }
    const protection = protectionElement(sheet.protection)
    if (protection) emit(protection)
    for (const column of columns) emit(column)
    const isGap = (r: number) => r >= rows.length && !lastCols.has(r)
    const emptyRow: CellValue[] = []
    for (let r = 0; r < rowCount; r++) {
      if (titleRows && r === titleRows[1] + 1) emit("</table:table-header-rows>")
      const groups = groupTags(r)
      if (groups) emit(groups)
      if (r === titleRows?.[0]) emit("<table:table-header-rows>")
      const attrs = rowAttrs.get(r) ?? plain
      // A distant cell can leave a gap of nearly a million rows. Keep
      // their positions without buffering one XML element per empty row.
      if (isGap(r)) {
        const first = r
        while (
          r + 1 < rowCount &&
          isGap(r + 1) &&
          r !== titleRows?.[1] &&
          r + 1 !== titleRows?.[0] &&
          !valid.startsAt(r + 1) &&
          levels.get(r + 1) === levels.get(first) &&
          sameRow(rowAttrs.get(r + 1) ?? plain, attrs) &&
          rowStyles.get(r + 1) === rowStyles.get(first)
        ) {
          r++
        }
        const areas = valid.row(first)
        if (areas.length) {
          const repeated =
            r > first ? { ...attrs, "table:number-rows-repeated": String(r - first + 1) } : attrs
          emit(
            rowToOds(
              emptyRow,
              first,
              sheet,
              mergeMap,
              styleCollector,
              -1,
              repeated,
              rowStyles.get(first),
              areas,
              styleNames,
              columnStyles,
            ),
          )
          continue
        }
        if (r > first) {
          emit(
            xmlElement(
              "table:table-row",
              { ...attrs, "table:number-rows-repeated": String(r - first + 1) },
              rowStyles.has(first)
                ? rowFiller(rowStyles.get(first)!, 0)
                : [xmlSelfClose("table:table-cell")],
            ),
          )
          continue
        }
      }
      const row = rows[r] ?? emptyRow
      const last = lastCols.get(r) ?? -1
      const areas = valid.row(r)
      emit(
        rowToOds(
          row,
          r,
          sheet,
          mergeMap,
          styleCollector,
          last,
          attrs,
          rowStyles.get(r),
          areas,
          styleNames,
          columnStyles,
          frames.get(r),
        ),
      )
    }

    if (titleRows?.[1] === rowCount - 1) emit("</table:table-header-rows>")
    const closing = groupTags(rowCount)
    if (closing) emit(closing)
    if (plain && rowCount > 0 && rowCount <= MAX_ROW_INDEX) {
      const rest = String(MAX_ROW_INDEX + 1 - rowCount)
      const attrs = { ...plain, "table:number-rows-repeated": rest }
      emit(xmlElement("table:table-row", attrs, [xmlSelfClose("table:table-cell")]))
    }

    const sheetNames: string[] = []
    appendNames(sheetNames, names.get(sheet.name))
    for (const xml of sheetNames) emit(xml)
    const formats = conditional.sheet(sheet)
    if (formats) emit(formats)
    bodies.push({ chunks: body, rest: chunker.take() })
  }

  // Now build the final XML with styles collected during serialization
  // Small sheets share pieces: the compressor is slow on thousands of tiny ones.
  const tables: Uint8Array[] = []
  const out = new XmlChunker()
  const add = (xml: string) => {
    const chunk = out.push(xml)
    if (chunk) tables.push(chunk)
  }
  for (let i = 0; i < sheets.length; i++) {
    const open = xmlSelfClose("table:table", {
      "table:name": sheets[i].name,
      "table:style-name": tableStyleName(sheets[i], i, layouts),
      "table:print-ranges": printRanges(sheets[i]),
      ...protectionAttributes(sheets[i].protection),
    })
    const { chunks, rest } = bodies[i]
    if (!chunks.length && !rest) {
      add(open)
      continue
    }
    add(open.slice(0, -2) + ">")
    if (chunks.length) {
      const before = out.flush()
      if (before) tables.push(before)
      for (const chunk of chunks) tables.push(chunk)
    }
    add(rest)
    add("</table:table>")
  }

  // Workbook names follow every table in the spreadsheet epilogue.
  const epilogue: string[] = []
  appendNames(epilogue, names.get(undefined))
  for (const xml of epilogue) add(xml)
  const filters = databaseRanges(sheets, sheetAddress)
  if (filters) add(filters)
  const last = out.flush()
  if (last) tables.push(last)

  // Build automatic styles from collected styles. Per ODS spec the data
  // styles (`<number:*-style>`) MUST appear before any `<style:style>`
  // that references them through `style:data-style-name`.
  const allStyleParts: string[] = [
    ...styleCollector.dataStyleElements.values(),
    ...styleCollector.styleElements.values(),
    ...styleCollector.textStyleElements.values(),
    ...layouts.values(),
  ]
  const styleXml =
    allStyleParts.length > 0
      ? xmlElement("office:automatic-styles", undefined, allStyleParts)
      : xmlElement("office:automatic-styles", undefined, "")

  const root = xmlSelfClose("office:document-content", {
    "xmlns:office": NS_OFFICE,
    "xmlns:table": NS_TABLE,
    "xmlns:text": NS_TEXT,
    "xmlns:style": NS_STYLE,
    "xmlns:fo": NS_FO,
    "xmlns:number": NS_NUMBER,
    "xmlns:svg": NS_SVG,
    "xmlns:xlink": NS_XLINK,
    "xmlns:of": NS_OF,
    "xmlns:draw": NS_DRAW,
    "xmlns:calcext": NS_CALCEXT,
    "xmlns:loext": NS_LOEXT,
    "office:version": "1.3",
  }).slice(0, -2)
  // Sections in ODS spec order: scripts, font-face-decls, automatic-styles, body.
  const head =
    xmlDeclaration() +
    `${root}>` +
    xmlSelfClose("office:scripts") +
    xmlElement("office:font-face-decls", undefined, "") +
    styleXml +
    "<office:body>"

  // The grammar puts the validations before the first table.
  const declared = validations.element()
  if (!declared && !tables.length) {
    return [encoder.encode(head + "<office:spreadsheet/></office:body></office:document-content>")]
  }
  return [
    encoder.encode(head + "<office:spreadsheet>" + declared),
    ...tables,
    encoder.encode("</office:spreadsheet></office:body></office:document-content>"),
  ]
}

// ── meta.xml ────────────────────────────────────────────────────────

export function writeMetaXml(props?: WorkbookProperties): string {
  const children: string[] = []

  if (props?.title) {
    children.push(xmlElement("dc:title", undefined, odsEscape(props.title)))
  }
  if (props?.subject) {
    children.push(xmlElement("dc:subject", undefined, odsEscape(props.subject)))
  }
  if (props?.creator) {
    children.push(xmlElement("meta:initial-creator", undefined, odsEscape(props.creator)))
  }
  if (props?.description) {
    children.push(xmlElement("dc:description", undefined, odsEscape(props.description)))
  }
  if (props?.keywords) {
    children.push(xmlElement("meta:keyword", undefined, odsEscape(props.keywords)))
  }
  if (props?.created) {
    const created = validPropertyDate(props.created, "created")
    children.push(xmlElement("meta:creation-date", undefined, formatOdsDate(created)))
  }

  const modified = validPropertyDate(props?.modified ?? new Date(), "modified")
  children.push(xmlElement("dc:date", undefined, formatOdsDate(modified)))

  // The producing application, per ODF §4.3.2.1. The same name the XLSX
  // writer puts in `<Application>` — this said `defter`, the project's
  // former name, for as long as the ODS writer has existed.
  children.push(xmlElement("meta:generator", undefined, "hucre"))

  const metaContent = xmlElement("office:meta", undefined, children)

  return xmlDocument(
    "office:document-meta",
    {
      "xmlns:office": NS_OFFICE,
      "xmlns:meta": NS_META,
      "xmlns:dc": NS_DC,
      "office:version": "1.3",
    },
    metaContent,
  )
}

// ── styles.xml ──────────────────────────────────────────────────────

export function writeStylesXml(sheets: WriteSheet[] = [], cellStyles: string[] = []): string {
  const print = printStyles(sheets)
  // ODS spec requires these child elements even if empty:
  // office:font-face-decls, office:styles, office:automatic-styles, office:master-styles
  const children: string[] = []
  children.push(xmlElement("office:font-face-decls", undefined, ""))
  children.push(xmlElement("office:styles", undefined, cellStyles))
  children.push(xmlElement("office:automatic-styles", undefined, print.layouts))
  children.push(xmlElement("office:master-styles", undefined, print.masters))

  return xmlDocument(
    "office:document-styles",
    {
      "xmlns:office": NS_OFFICE,
      "xmlns:style": NS_STYLE,
      "xmlns:text": NS_TEXT,
      "xmlns:table": NS_TABLE,
      "xmlns:fo": NS_FO,
      "xmlns:number": NS_NUMBER,
      "xmlns:svg": NS_SVG,
      "office:version": "1.3",
    },
    children,
  )
}

// ── settings.xml ─────────────────────────────────────────────────────

export function writeSettingsXml(sheets: WriteSheet[] = []): string {
  const NS_CONFIG = "urn:oasis:names:tc:opendocument:xmlns:config:1.0"

  return xmlDocument(
    "office:document-settings",
    {
      "xmlns:office": NS_OFFICE,
      "xmlns:config": NS_CONFIG,
      // Calc resolves the prefix in `ooo:view-settings` and ignores the set without it.
      "xmlns:ooo": "http://openoffice.org/2004/office",
      "office:version": "1.3",
    },
    // Never an empty `<office:settings/>`: the grammar requires a
    // `config:config-item-set` inside one. The part itself stays, because
    // the manifest lists it and a reader may look for it.
    viewSettings(sheets),
  )
}

// ── manifest.xml ────────────────────────────────────────────────────

export function writeManifestXml(parts: Iterable<{ path: string; type: string }> = []): string {
  const NS_MANIFEST = "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"

  const entries: string[] = []
  entries.push(
    xmlSelfClose("manifest:file-entry", {
      "manifest:full-path": "/",
      "manifest:version": "1.3",
      "manifest:media-type": MIMETYPE,
    }),
  )
  entries.push(
    xmlSelfClose("manifest:file-entry", {
      "manifest:full-path": "content.xml",
      "manifest:media-type": "text/xml",
    }),
  )
  entries.push(
    xmlSelfClose("manifest:file-entry", {
      "manifest:full-path": "meta.xml",
      "manifest:media-type": "text/xml",
    }),
  )
  entries.push(
    xmlSelfClose("manifest:file-entry", {
      "manifest:full-path": "styles.xml",
      "manifest:media-type": "text/xml",
    }),
  )
  entries.push(
    xmlSelfClose("manifest:file-entry", {
      "manifest:full-path": "settings.xml",
      "manifest:media-type": "text/xml",
    }),
  )

  for (const { path, type } of parts) {
    entries.push(
      xmlSelfClose("manifest:file-entry", {
        "manifest:full-path": path,
        "manifest:media-type": type,
      }),
    )
  }

  return xmlDocument(
    "manifest:manifest",
    {
      "xmlns:manifest": NS_MANIFEST,
      "manifest:version": "1.3",
    },
    entries,
  )
}

// ── Main Writer ─────────────────────────────────────────────────────

/**
 * Write a workbook to ODS format.
 * Returns a Uint8Array containing the ZIP archive.
 */
export async function writeOds(options: WriteOptions): Promise<WriteOutput> {
  // A cell object written inline in `rows` becomes a `cells` entry before
  // anything reads the grid — the same normalisation `writeXlsx` does, in
  // one implementation. See #433 and `src/_inline-cells.ts`.
  options = { ...options, sheets: splitInlineCellsInSheets(options.sheets) }

  // Same rules as XLSX: LibreOffice enforces Excel's sheet-name limits
  // for interoperability. See #364.
  validateSheetNames(options.sheets)

  const zip = new ZipWriter()

  // mimetype MUST be the first entry and MUST be stored uncompressed
  zip.add("mimetype", encoder.encode(MIMETYPE), { compress: false })

  // META-INF/manifest.xml
  // content.xml — main spreadsheet data
  const pictures = createPictures()
  const conditional = createConditionalWriter(
    operandTranslator(definedNames(options)),
    sheetAddress,
  )
  const content = writeContentXml(options, pictures, conditional)
  zip.add("META-INF/manifest.xml", encoder.encode(writeManifestXml(pictures.parts.values())))
  zip.add("content.xml", content)
  for (const [data, { path }] of pictures.parts) zip.add(path, data)

  // meta.xml — document metadata
  zip.add("meta.xml", encoder.encode(writeMetaXml(options.properties)))

  // styles.xml — style definitions
  zip.add("styles.xml", encoder.encode(writeStylesXml(options.sheets, conditional.styles())))

  // settings.xml — document settings
  zip.add("settings.xml", encoder.encode(writeSettingsXml(options.sheets)))

  return zip.build()
}
