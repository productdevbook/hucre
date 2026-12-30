// ── ODS Reader ──────────────────────────────────────────────────────
// Reads OpenDocument Spreadsheet (.ods) files.

import type {
  Workbook,
  ReadOptions,
  ReadInput,
  Sheet,
  CellValue,
  WorkbookProperties,
  Cell,
  CellStyle,
  MergeRange,
  Hyperlink,
  NamedRange,
} from "../_types"
import { ParseError, XmlError, ZipError } from "../errors"
import { recordOpenedValues } from "../_opened-values"
import { cloneCellStyle } from "../_style"
import { assertNotEncrypted, readInputToUint8Array } from "../_input"
import { ZipReader } from "../zip/reader"
import { decodePart } from "../_decode"
import { parseXml, type XmlElement } from "../xml/parser"
import { parseRangeFilter } from "../_cell-ref"
import { decodeOdsCell, parseOdsDateTime } from "./cell-decoder"
import {
  createContentParser,
  type RowGroup,
  createTableList,
  extractTextAndHyperlink,
  type OnRow,
  type Segment,
} from "./content"
import { odsFormulaToExcel } from "./formula"
import { MAX_OUTLINE } from "./outline"
import { MAX_COL_INDEX, MAX_ROW_INDEX, MAX_TOTAL_CELLS } from "../limits"
import {
  isHidden,
  layoutBudget,
  layoutOf,
  tableColumns,
  type LayoutFamily,
  type LayoutStyles,
  parseCellStyles,
  type ParsedStyles,
  parseLayoutStyles,
  readColumnDefaultStyles,
  readColumns,
  toRowDefs,
  type RowRun,
} from "./style-reader"
import { readViews } from "./settings"
import { readAutoFilters } from "./filter"
import { readFrames, type Frame } from "./images"
import { readConditionalRules } from "./conditional"
import { readProtection } from "./protection"
import { masterPagesOfTables, readPrintSettings } from "./print"
import { createValidationReader, type TableValidations } from "./validation"

export { parseOdsDateTime }

// ── Helpers ─────────────────────────────────────────────────────────

function findChild(el: XmlElement, localName: string): XmlElement | undefined {
  for (const child of el.children) {
    if (typeof child !== "string" && child.local === localName) return child
  }
  return undefined
}

function findChildren(el: XmlElement, localName: string): XmlElement[] {
  const result: XmlElement[] = []
  for (const child of el.children) {
    if (typeof child !== "string" && child.local === localName) result.push(child)
  }
  return result
}

function directText(el: XmlElement): string {
  return el.children.filter((c) => typeof c === "string").join("")
}

// ── Content XML Parsing ─────────────────────────────────────────────

// Scope comes from the containing table, even when the address points
// to another sheet. Only range names have a cell-range-address.
function readNamedRanges(parent: XmlElement, out: NamedRange[], scope?: string): void {
  const block = findChild(parent, "named-expressions")
  if (!block) return
  for (const child of findChildren(block, "named-range")) {
    const name = child.attrs["table:name"]
    const address = child.attrs["table:cell-range-address"]
    // `table:print-ranges` and the header rows carry these.
    if (!name || !address || name === "_xlnm.Print_Area") continue

    const range = odsAddressToExcelRange(address)
    if (!range) continue
    const named: NamedRange = { name, range }
    if (scope !== undefined) named.scope = scope
    const base = child.attrs["table:base-cell-address"]
    if (base && !base.includes(":")) {
      // §19.590 permits the dollar signs on this absolute address to be omitted.
      const cell = odsAddressToExcelRange(base)?.replace(/!\$?([A-Z]+)\$?(\d+)$/, "!$$$1$$$2")
      // Calc emits A1 even for fully absolute names. Relative coordinates
      // need the sheet too if an explicit base differs from our default.
      if (cell) {
        const owner = scope ? sheetQualifier(scope) : range.slice(0, range.lastIndexOf("!"))
        const absolute = /!\$[A-Z]+\$\d+(?::\$[A-Z]+\$\d+)?$/.test(range)
        if (!cell.endsWith("!$A$1") || (!absolute && cell !== `${owner}!$A$1`))
          named.baseCell = cell
      }
    }
    out.push(named)
  }
}

function sheetQualifier(sheet: string): string {
  return /^[A-Za-z_][\w.]*$/.test(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`
}

/** `$Sheet1.$A$1:$Sheet1.$B$2` -> `Sheet1!$A$1:$B$2`, or undefined. */
function odsAddressToExcelRange(address: string): string | undefined {
  const half = /^\$?(?:'([^']*(?:''[^']*)*)'|([^.']+))\.(\$?[A-Z]{1,3}\$?\d+)$/
  const [start, end] = address.split(":")
  const a = half.exec(start ?? "")
  if (!a) return undefined

  const sheet = a[1] !== undefined ? a[1].replace(/''/g, "'") : a[2]!
  const qualifier = sheetQualifier(sheet)

  if (end === undefined) return `${qualifier}!${a[3]}`
  const b = half.exec(end)
  if (!b) return undefined
  return `${qualifier}!${a[3]}:${b[3]}`
}

// Repeated cells each get their own runs, so a small file could ask for billions.
const MAX_REPEATED_RUNS = 1_000_000

/** A `RowRun` whose height is still the name of its style. */
interface NamedRowRun {
  start: number
  count: number
  style: string | undefined
  hidden: boolean
  level: number
  cellStyle: CellStyle | undefined
}

/** What one table has collected from its rows. */
interface SheetRows {
  rows: CellValue[][]
  merges: MergeRange[]
  cells: Map<string, Cell>
  defaults: CellStyle[]
  rowRuns: NamedRowRun[]
  pendingEmptyRows: number
  /** Rows seen so far, kept or not. */
  seenRows: number
  titles?: [number, number]
  /** The row groups around the last row, and the rows that close a collapsed one. */
  group?: RowGroup
  collapsed: number[]
  frames: Frame[]
  maxWidth: number
  validations?: TableValidations
}

interface ContentReader {
  addRow: OnRow
  lacksLayoutStyle: (root: XmlElement, layouts: LayoutStyles) => boolean
  finish: (
    root: XmlElement,
    layouts: LayoutStyles,
  ) => { sheets: Sheet[]; namedRanges?: NamedRange[]; frames: Array<[Sheet, Frame[]]> }
}

function createContentReader(
  options: ReadOptions | undefined,
  stylesDoc: XmlElement | undefined,
): ContentReader {
  const range = options?.range === undefined ? undefined : parseRangeFilter(options.range)
  const cellLimit = options?.maxTotalCells ?? MAX_TOTAL_CELLS
  const readStyles = options?.readStyles ?? false
  const filter = options?.sheets
  // `maxRows` stops collecting; `range` masks afterwards, matching what
  // readXlsx returns for the same option. See #439 §U.
  const maxRowsLimit = Math.min(
    MAX_ROW_INDEX + 1,
    options?.maxRows && options.maxRows > 0 ? options.maxRows : Infinity,
  )

  let document: XmlElement | undefined
  let parsed: ParsedStyles | undefined
  let styleDefs = new Map<string, CellStyle>()
  let validationReader: ReturnType<typeof createValidationReader> | undefined
  let repeatedRuns = 0
  const rowStyles = new Set<string>()
  const sheetsOf = new Map<XmlElement, SheetRows | null>()
  const tablesOf = createTableList()
  let seen = 0

  let first: XmlElement | undefined

  // The automatic styles precede the tables, so they are complete by the first row.
  function begin(root: XmlElement, spreadsheet: XmlElement | undefined): void {
    if (document) return
    document = root
    const body = findChild(root, "body")
    first = body && findChild(body, "spreadsheet")
    parsed = readStyles ? parseCellStyles(root, stylesDoc) : undefined
    if (parsed) styleDefs = parsed.cells
    validationReader =
      spreadsheet &&
      createValidationReader(spreadsheet, (formula, shift) =>
        odsFormulaToExcel(`of:=${formula}`, shift),
      )
  }

  /** The table's collector, or null when the `sheets` filter leaves it out. */
  function sheetOf(spreadsheet: XmlElement, table: XmlElement): SheetRows | null {
    let sheet = sheetsOf.get(table)
    if (sheet !== undefined) return sheet
    // A predicate is asked about each table once, in document order.
    const tables = tablesOf(spreadsheet)
    for (let index = seen; (sheet = sheetsOf.get(table)) === undefined; index = ++seen) {
      const at = tables[index]!
      const name = at.attrs["table:name"] ?? `Sheet${index + 1}`
      const selected =
        typeof filter === "function"
          ? filter({ name, index }, index)
          : !filter?.length || filter.some((spec) => spec === name || spec === index)
      sheetsOf.set(
        at,
        selected
          ? {
              rows: [],
              merges: [],
              cells: new Map(),
              // LibreOffice puts a column's format on the column rather than
              // on its cells, so a date column's format lives there only. See #464.
              defaults: [],
              rowRuns: [],
              pendingEmptyRows: 0,
              seenRows: 0,
              collapsed: [],
              frames: [],
              maxWidth: 0,
              validations: validationReader?.(),
            }
          : null,
      )
      if (selected && readStyles)
        sheetsOf.get(at)!.defaults = readColumnDefaultStyles(at, styleDefs)
    }
    return sheet
  }

  function addRow(
    tableRow: XmlElement,
    table: XmlElement,
    spreadsheet: XmlElement,
    root: XmlElement,
    header: boolean,
    group?: RowGroup,
  ): void {
    begin(root, spreadsheet)
    // Only the first spreadsheet of a document is one.
    if (spreadsheet !== first) return
    const styleName = tableRow.attrs["table:style-name"]
    if (styleName !== undefined) rowStyles.add(styleName)
    const sheet = sheetOf(spreadsheet, table)
    if (!sheet) return
    const rowRepeat = Math.ceil(Number(tableRow.attrs["table:number-rows-repeated"] ?? "1"))
    // Skip invalid repeats before they can flush or poison a pending gap.
    if (!(rowRepeat > 0)) return
    // Validations cover rows that `maxRows` and trimming drop.
    sheet.validations?.add(tableRow, rowRepeat)
    if (header && sheet.seenRows <= MAX_ROW_INDEX) {
      const last = Math.min(sheet.seenRows + rowRepeat - 1, MAX_ROW_INDEX)
      sheet.titles = [sheet.titles?.[0] ?? sheet.seenRows, last]
    }
    if (group !== sheet.group) enterGroup(sheet, group)
    readFrames(tableRow, sheet.seenRows, sheet.frames)
    sheet.seenRows += rowRepeat

    const { rows, merges, cells, defaults, rowRuns } = sheet
    if (rows.length >= maxRowsLimit) return
    const padding = styleDefs.get("Default")

    const rowStyle = tableRow.attrs["table:default-cell-style-name"]
    const hidden = isHidden(tableRow)
    const level = Math.min(group?.depth ?? 0, MAX_OUTLINE)
    // A blank cell that only restates the row's style adds nothing to it.
    let rowDefault =
      rowStyle === undefined || rowStyle === "Default" ? undefined : styleDefs.get(rowStyle)
    // Collect cell entries with their repeat counts first,
    // so we can trim trailing nulls before expanding
    const cellEntries: Array<{
      value: CellValue
      repeat: number
      colSpan: number
      rowSpan: number
      // Undefined inherits the column. Null suppresses inheritance.
      style?: CellStyle | null
      formula?: string
      hyperlink?: Hyperlink
      segments?: Segment[]
    }> = []

    // Total width before trimming trailing empty repeats.
    let width = 0

    for (const child of tableRow.children) {
      if (typeof child === "string") continue
      const local = child.local

      if (local !== "table-cell" && local !== "covered-table-cell") continue
      const repeat = Math.min(
        Math.ceil(Number(child.attrs["table:number-columns-repeated"] ?? "1")),
        MAX_COL_INDEX + 1,
      )
      if (!(repeat > 0)) continue
      if (local === "table-cell") {
        const colSpan = Number(child.attrs["table:number-columns-spanned"] ?? "1")
        const rowSpan = Number(child.attrs["table:number-rows-spanned"] ?? "1")
        const { text, hyperlink, segments } = extractTextAndHyperlink(child, parsed?.span)
        const value = decodeOdsCell(child.attrs, text)
        // Resolve the column only if neither the cell nor row named a style.
        const styleName = child.attrs["table:style-name"] ?? rowStyle
        const formulaAttr = child.attrs["table:formula"]
        const formula = formulaAttr ? odsFormulaToExcel(formulaAttr) : undefined
        cellEntries.push({
          value,
          repeat,
          colSpan,
          rowSpan,
          style: styleName === undefined ? undefined : (styleDefs.get(styleName) ?? null),
          formula,
          hyperlink,
          segments: formula === undefined && typeof value === "string" ? segments : undefined,
        })
      } else {
        cellEntries.push({ value: null, repeat, colSpan: 1, rowSpan: 1, style: null })
      }
      // Covered cells also occupy columns when resolving later default styles.
      width += repeat
    }

    // How Calc states a row's style: blank cells in it up to the edge of the grid.
    const edge = cellEntries[cellEntries.length - 1]
    if (
      (width === MAX_COL_INDEX + 1 || width === 1024) &&
      edge!.repeat > 1 &&
      edge!.value === null &&
      !edge!.formula &&
      !edge!.hyperlink &&
      edge!.style &&
      edge!.style !== padding
    ) {
      rowDefault = edge!.style
      width -= edge!.repeat
      cellEntries.pop()
    }
    if (styleName !== undefined || hidden || level || rowDefault) {
      const start = rows.length + sheet.pendingEmptyRows
      const last = rowRuns[rowRuns.length - 1]
      if (
        last &&
        last.style === styleName &&
        last.hidden === hidden &&
        last.level === level &&
        last.cellStyle === rowDefault &&
        last.start + last.count === start
      ) {
        last.count += rowRepeat
      } else {
        const cellStyle = rowDefault
        rowRuns.push({ start, count: rowRepeat, style: styleName, hidden, level, cellStyle })
      }
    }

    // A style name carries data only when the caller asked for styles
    // and this reader can resolve it. LibreOffice ends every row with
    // a default-styled cell repeated to column 16,384; keeping that
    // unknown style turns five values into 16,384 cells. See #464.
    while (cellEntries.length > 0) {
      const last = cellEntries[cellEntries.length - 1]!
      if (
        last.value !== null ||
        last.colSpan !== 1 ||
        last.rowSpan !== 1 ||
        (last.style && last.style !== padding && last.style !== rowDefault) ||
        last.formula ||
        last.hyperlink
      )
        break
      const start = width - last.repeat
      if (last.style === undefined && start < defaults.length) {
        let end = Math.min(width, defaults.length)
        while (end > start && (!defaults[end - 1] || defaults[end - 1] === padding)) end--
        if (end > start) {
          last.repeat = end - start
          width = end
          break
        }
      }
      width = start
      cellEntries.pop()
    }

    if (!width) {
      // An empty row is held back rather than pushed. Whether it is data
      // depends on what comes after it: an interior one carries position
      // and has to survive, while the run LibreOffice pads the end of a
      // sheet with — one row repeated a million times — is not. Deciding
      // that here would need lookahead; deferring costs nothing and keeps
      // the trailing run from ever being allocated. See #394.
      sheet.pendingEmptyRows += rowRepeat
      return
    }

    // Check the retained bounding box before allocating even the gap.
    // A wider earlier row still counts. A populated row beyond maxRows
    // makes the gap interior but does not contribute its own width.
    const start = Math.min(maxRowsLimit, rows.length + sheet.pendingEmptyRows)
    const end = Math.min(maxRowsLimit, start + rowRepeat)
    if (start < end) sheet.maxWidth = Math.max(sheet.maxWidth, width)
    const projected = end * sheet.maxWidth
    if (projected > cellLimit) {
      throw new ParseError(
        `Sheet spans ${projected} cells, over the ${cellLimit} limit. ` +
          "Raise `maxTotalCells` if the sheet really is this large.",
      )
    }

    while (rows.length < start) rows.push([])
    sheet.pendingEmptyRows = 0
    for (let row = start; row < end; row++) {
      // Expand into row data and collect metadata
      const rowData: CellValue[] = []
      rowData.length = width
      let col = 0

      for (const entry of cellEntries) {
        for (let r = 0; r < entry.repeat; r++, col++) {
          // Collect merge ranges
          if (entry.colSpan > 1 || entry.rowSpan > 1) {
            merges.push({
              startRow: row,
              startCol: col,
              endRow: row + entry.rowSpan - 1,
              endCol: col + entry.colSpan - 1,
            })
          }

          // Keep the original shape and merges but skip building dates,
          // styles and metadata that a masked-out cell would discard.
          if (
            range &&
            (row < range.startRow ||
              row > range.endRow ||
              col < range.startCol ||
              col > range.endCol)
          ) {
            rowData[col] = null
            continue
          }
          const value =
            (row > start || r) && entry.value instanceof Date ? new Date(entry.value) : entry.value
          rowData[col] = value

          // Collect cell metadata (formulas, hyperlinks, styles)
          let style = entry.style === undefined ? defaults[col] : entry.style
          // "Default" inside a formatted row or column is a cell that stays plain.
          if (style === null && entry.value !== null && (rowDefault ?? defaults[col])) style = {}
          if (entry.value === null && style === rowDefault) style = null
          if (entry.formula || entry.hyperlink || entry.segments || style) {
            const cellData: Cell = {
              value,
              type: entry.formula
                ? "formula"
                : value === null
                  ? "empty"
                  : value instanceof Date
                    ? "date"
                    : (typeof value as Cell["type"]),
            }

            if (entry.formula) cellData.formula = entry.formula
            if (entry.hyperlink) {
              cellData.hyperlink = { ...entry.hyperlink }
            }
            if (style) cellData.style = cloneCellStyle(style)
            if (entry.segments) {
              if (row > start || r) repeatedRuns += entry.segments.length
              if (repeatedRuns > MAX_REPEATED_RUNS) {
                throw new ParseError(
                  `Repeated cells expand to more than ${MAX_REPEATED_RUNS} rich text runs`,
                )
              }
              cellData.richText = entry.segments.map(([text, font]) =>
                font ? { text, font: parsed!.runFont(style?.font, font) } : { text },
              )
            }

            if (readStyles) recordOpenedValues(cellData, value)
            cells.set(`${row},${col}`, cellData)
          }
        }
      }

      rows.push(rowData)
    }
  }

  function finish(
    root: XmlElement,
    layouts: LayoutStyles,
  ): { sheets: Sheet[]; namedRanges?: NamedRange[]; frames: Array<[Sheet, Frame[]]> } {
    const sheets: Sheet[] = []
    const frames: Array<[Sheet, Frame[]]> = []
    const body = findChild(root, "body")
    const spreadsheet = body && findChild(body, "spreadsheet")
    if (!spreadsheet) return { sheets, frames }
    begin(root, spreadsheet)

    const budget = layoutBudget()
    const namedRanges: NamedRange[] = []
    readNamedRanges(spreadsheet, namedRanges)
    for (const [index, table] of findChildren(spreadsheet, "table").entries()) {
      const name = table.attrs["table:name"] ?? `Sheet${index + 1}`
      // Named ranges describe the whole document even when filtering sheets.
      readNamedRanges(table, namedRanges, name)
      // The source index holds even after skipped sheets, and an empty table
      // selected by name, index or predicate is still a selected sheet.
      const collected = sheetOf(spreadsheet, table)
      if (!collected) continue

      const { rows, merges, cells, maxWidth } = collected
      const sheet: Sheet = { name, rows }
      const validations = collected.validations?.finish()
      if (validations) sheet.dataValidations = validations
      readConditionalRules(table, sheet, styleDefs)
      readProtection(table, sheet)
      const titles = collected.titles
      if (titles) sheet.pageSetup = { printTitlesRow: `$${titles[0] + 1}:$${titles[1] + 1}` }

      const layout = layoutOf(layouts, "table", table)
      if (layout?.hidden) sheet.hidden = true
      if (layout?.tabColor) sheet.view = { tabColor: { ...layout.tabColor } }
      if (layout?.rightToLeft) sheet.view = { ...sheet.view, rightToLeft: true }
      const { columns, colBreaks, defaultColWidth } = readColumns(
        table,
        layouts,
        maxWidth,
        budget,
        readStyles ? styleDefs : undefined,
      )
      if (columns) sheet.columns = columns
      if (defaultColWidth !== undefined) sheet.defaultColWidth = defaultColWidth
      if (colBreaks.length) sheet.colBreaks = colBreaks
      const rowRuns: RowRun[] = []
      const rowBreaks: number[] = []
      // A run that ends the grid says how high the rest of it is.
      const tail = collected.rowRuns[collected.rowRuns.length - 1]
      const defaultRowHeight =
        tail && !tail.hidden && tail.start + tail.count > MAX_ROW_INDEX
          ? layouts.get(`table-row/${tail.style}`)?.height
          : undefined
      if (defaultRowHeight !== undefined) sheet.defaultRowHeight = defaultRowHeight
      for (const { start, count, style, hidden, level, cellStyle } of collected.rowRuns) {
        const layout = layouts.get(`table-row/${style}`)
        const height = layout?.height === defaultRowHeight ? undefined : layout?.height
        if (height !== undefined || hidden || level || cellStyle) {
          rowRuns.push({ start, count, height, hidden, level, style: cellStyle })
        }
        // A break repeated over a run is kept once, where the run starts.
        if (layout?.breakBefore && start > 0 && start <= MAX_ROW_INDEX) rowBreaks.push(start - 1)
      }
      if (rowBreaks.length) sheet.rowBreaks = rowBreaks
      let rowDefs = toRowDefs(rowRuns, rows.length, maxRowsLimit, budget)
      enterGroup(collected, undefined)
      for (const row of collected.collapsed) {
        rowDefs ??= new Map()
        rowDefs.set(row, { ...rowDefs.get(row), collapsed: true })
      }
      if (rowDefs) sheet.rowDefs = rowDefs

      if (merges.length > 0) sheet.merges = merges
      if (cells.size > 0) sheet.cells = cells
      sheets.push(sheet)
      if (collected.frames.length) frames.push([sheet, collected.frames])
    }

    return namedRanges.length ? { sheets, namedRanges, frames } : { sheets, frames }
  }

  /** Whether a table, column or row names a layout style `layouts` lacks. */
  function lacksLayoutStyle(root: XmlElement, layouts: LayoutStyles): boolean {
    for (const style of rowStyles) if (!layouts.has(`table-row/${style}`)) return true
    const lacks = (family: LayoutFamily, el: XmlElement) =>
      el.attrs["table:style-name"] !== undefined && !layoutOf(layouts, family, el)
    const body = findChild(root, "body")
    const spreadsheet = body && findChild(body, "spreadsheet")
    for (const table of spreadsheet ? findChildren(spreadsheet, "table") : []) {
      if (lacks("table", table)) return true
      for (const column of tableColumns(table)) if (lacks("table-column", column)) return true
    }
    return false
  }

  return { addRow, finish, lacksLayoutStyle }
}

// ── Meta XML Parsing ────────────────────────────────────────────────

function parseMetaXml(xml: string): Partial<WorkbookProperties> {
  const doc = parseXml(xml)
  const props: Partial<WorkbookProperties> = {}

  // Navigate to office:meta element
  const meta = findChild(doc, "meta")
  if (!meta) return props

  for (const child of meta.children) {
    if (typeof child === "string") continue
    const local = child.local
    const text = directText(child)

    if (!text) continue
    if (local === "title" || local === "subject" || local === "description") props[local] = text
    else if (local === "initial-creator") props.creator = text
    else if (local === "keyword") props.keywords = text
    else if (local === "date" || local === "creation-date") {
      // LibreOffice writes zoneless timestamps. Use the same UTC rule
      // as office:date-value. See #415.
      const date = parseOdsDateTime(text)
      if (date) props[local === "date" ? "modified" : "created"] = date
    }
  }

  return props
}

/** Move to the groups around the next row, noting the collapsed ones left behind. */
function enterGroup(sheet: SheetRows, next: RowGroup | undefined): void {
  let left = sheet.group
  let entered = next
  while (entered && entered.depth > (left?.depth ?? 0)) entered = entered.parent
  let collapsed = false
  while (left !== entered) {
    if (!left) break
    collapsed ||= left.collapsed
    if (entered && entered.depth === left.depth) entered = entered.parent
    left = left.parent
  }
  const row = sheet.seenRows
  // The summary row follows its group, which is where Excel marks it collapsed.
  if (collapsed && row <= MAX_ROW_INDEX) sheet.collapsed.push(row)
  sheet.group = next
}

/** Give each sheet the pictures whose parts the package holds. */
async function readPictures(zip: ZipReader, frames: Array<[Sheet, Frame[]]>): Promise<void> {
  const parts = new Map<string, Uint8Array>()
  for (const [sheet, list] of frames) {
    for (const { path, image } of list) {
      // A frame may also link to a file outside the package.
      if (!zip.has(path)) continue
      let data = parts.get(path)
      if (!data) parts.set(path, (data = await zip.extract(path)))
      sheet.images ??= []
      sheet.images.push({ ...image, data })
    }
  }
}

// ── Main Reader ─────────────────────────────────────────────────────

function parseOptionalXml(xml: string): XmlElement | undefined {
  try {
    return parseXml(xml)
  } catch (error) {
    if (error instanceof XmlError) return undefined
    throw error
  }
}

/**
 * Read an ODS file and return a Workbook.
 * Input can be Uint8Array, ArrayBuffer, or ReadableStream&lt;Uint8Array&gt;.
 *
 * For ReadableStream input, the stream is fully buffered before parsing
 * because the ZIP central directory lives at the end of the archive.
 */
export async function readOds(input: ReadInput, options?: ReadOptions): Promise<Workbook> {
  const data = await readInputToUint8Array(input, options?.maxInputBytes)

  // ODF supports password-encrypted documents via the same OLE2 / CFB
  // envelope Office uses for XLSX. Catch it before the ZIP reader does
  // so callers see a typed `EncryptedFileError` rather than a generic
  // ZIP ParseError. Decryption is tracked in #156.
  assertNotEncrypted(data, "ods")

  // 1. Open ZIP archive
  let zip: ZipReader
  try {
    zip = new ZipReader(data, options?.maxDecompressedBytes)
  } catch (err) {
    if (err instanceof ZipError) throw err
    throw new ParseError("Failed to open ODS file: not a valid ZIP archive", undefined, {
      cause: err,
    })
  }

  // 2. Verify mimetype — ODF spec requires it as the first ZIP entry
  if (!zip.has("mimetype")) {
    throw new ParseError(
      "Invalid ODS: missing 'mimetype' entry. The file may not be a valid OpenDocument Spreadsheet.",
    )
  }
  const extract = async (path: string) => decodePart(await zip.extract(path), path)
  const mime = (await extract("mimetype")).trim()
  if (!mime.startsWith("application/vnd.oasis.opendocument")) {
    throw new ParseError(
      `Invalid ODS mimetype: "${mime}". Expected an OpenDocument type starting with "application/vnd.oasis.opendocument".`,
    )
  }

  // 3. Parse content.xml (required)
  if (!zip.has("content.xml")) {
    throw new ParseError("Invalid ODS: missing content.xml")
  }
  const parseStylesXml = async () =>
    zip.has("styles.xml") ? parseXml(await extract("styles.xml")) : undefined
  let stylesDoc = options?.readStyles ? await parseStylesXml() : undefined
  const content = createContentReader(options, stylesDoc)
  const parser = createContentParser(content.addRow)
  const stream = zip.extractStream("content.xml", { verifyCrc: true }).getReader()
  try {
    for (;;) {
      const { value, done } = await stream.read()
      if (done) break
      parser.feed(value)
    }
    parser.feed()
  } finally {
    await stream.cancel().catch(() => {})
  }
  const doc = parser.finish()
  const layouts = parseLayoutStyles(doc, "automatic-styles")
  if (content.lacksLayoutStyle(doc, layouts)) {
    stylesDoc ??= await parseStylesXml()
    if (stylesDoc) parseLayoutStyles(stylesDoc, "styles", layouts)
  }
  const { sheets, namedRanges, frames } = content.finish(doc, layouts)
  await readPictures(zip, frames)
  if (masterPagesOfTables(doc).size && zip.has("styles.xml")) {
    stylesDoc ??= parseOptionalXml(await extract("styles.xml"))
  }
  readPrintSettings(doc, stylesDoc, sheets)
  const body = findChild(doc, "body")
  const spreadsheet = body && findChild(body, "spreadsheet")
  if (spreadsheet) readAutoFilters(spreadsheet, sheets)

  if (zip.has("settings.xml")) {
    const settings = parseOptionalXml(await extract("settings.xml"))
    if (settings) readViews(settings, sheets)
  }

  // 4. Parse meta.xml (optional)
  let properties: WorkbookProperties | undefined
  if (zip.has("meta.xml")) {
    const metaXml = await extract("meta.xml")
    const metaProps = parseMetaXml(metaXml)
    if (Object.keys(metaProps).length > 0) {
      properties = metaProps
    }
  }

  // 5. Build workbook
  const workbook: Workbook = {
    sheets,
  }

  if (namedRanges) {
    workbook.namedRanges = namedRanges
  }

  if (properties) {
    workbook.properties = properties
  }

  return workbook
}
