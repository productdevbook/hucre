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
import { ParseError, ZipError } from "../errors"
import { recordOpenedValues } from "../_opened-values"
import { cloneCellStyle } from "../_style"
import { assertNotEncrypted, readInputToUint8Array } from "../_input"
import { BufferedZipReader } from "../zip/reader"
import { decodePart } from "../_decode"
import { parseXml, type XmlElement } from "../xml/parser"
import { parseRangeFilter } from "../_cell-ref"
import { clampRepeat, decodeOdsCell, parseOdsDateTime } from "./cell-decoder"
import { MAX_COL_INDEX, MAX_ROW_INDEX, MAX_TOTAL_CELLS } from "../limits"
import {
  isHidden,
  layoutBudget,
  layoutOf,
  tableColumns,
  type LayoutFamily,
  type LayoutStyles,
  parseCellStyles,
  type Attrs,
  type ParsedStyles,
  parseLayoutStyles,
  readColumnDefaultStyles,
  readColumns,
  toRowDefs,
  type RowRun,
} from "./style-reader"
import { readPanes } from "./settings"
import { createValidationReader } from "./validation"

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

// Calc wraps print headers and outline groups. Walk only row containers,
// leaving embedded tables alone, and stop on demand for maxRows.
function* tableRows(table: XmlElement) {
  const stack = [table.children.values()]
  while (stack.length) {
    const { value, done } = stack[stack.length - 1]!.next()
    if (done) stack.pop()
    else if (typeof value !== "string") {
      const tag = value.local
      if (tag === "table-row") yield value
      else if (tag === "table-header-rows" || tag === "table-rows" || tag === "table-row-group")
        stack.push(value.children.values())
    }
  }
}

function directText(el: XmlElement): string {
  return el.children.filter((c) => typeof c === "string").join("")
}

// ── Hyperlink Parsing ───────────────────────────────────────────────

interface CellText {
  text: string
  hyperlink?: Hyperlink
  /** Collected only when a caller asks for rich text */
  segments?: Segment[]
}

type Segment = [text: string, font: Attrs | undefined]

// Repeated cells each get their own runs, so a small file could ask for billions.
const MAX_REPEATED_RUNS = 1_000_000

// Collect paragraphs and the first link in one traversal. The full value
// includes text outside the link, while display contains only the anchor.
function extractTextAndHyperlink(cell: XmlElement, span?: ParsedStyles["span"]): CellText {
  const result: CellText = { text: "" }
  if (span) result.segments = []
  result.text = findChildren(cell, "p")
    .map((p, i) => {
      if (i) result.segments?.push(["\n", undefined])
      return collectText(p, result, span)
    })
    .join("\n")
  // Text with no font of its own is not rich.
  if (!result.segments?.some(([, font]) => font)) delete result.segments
  return result
}

function collectText(
  el: XmlElement,
  result: CellText,
  span?: ParsedStyles["span"],
  font?: Attrs,
): string {
  let text = ""
  for (const child of el.children) {
    const before = text.length
    if (typeof child === "string") {
      text += child
    } else {
      const local = child.local
      if (local === "s") {
        // <text:s/> or <text:s text:c="N"/> — space characters
        // Free-form integer from the file — uncapped it reaches a raw
        // RangeError, or allocates a gigabyte for one cell. See #363.
        const count = clampRepeat(child.attrs["text:c"])
        text += " ".repeat(count)
      } else if (local === "line-break") {
        // <text:line-break/> — newline
        text += "\n"
      } else if (local === "tab") {
        // <text:tab/> — tab character
        text += "\t"
      } else {
        const target = local === "a" && child.attrs["xlink:href"]
        if (target && !result.hyperlink) {
          const link = (result.hyperlink = { target, display: "" })
          link.display = collectText(child, result, span, font)
          text += link.display
        } else {
          const inner = local === "span" ? span?.(font, child.attrs["text:style-name"]) : undefined
          text += collectText(child, result, span, inner ?? font)
        }
        continue
      }
    }
    if (text.length > before) result.segments?.push([text.slice(before), font])
  }
  return text
}

// ── Formula Parsing ─────────────────────────────────────────────────

/** A cell, whole-column or whole-row address, as it appears after the dot. */
const ODS_ADDRESS = /^\$?(?:[A-Za-z]{1,3}(?:\$?\d+)?|\d+)$/

/**
 * Convert one side of an OpenFormula reference — everything between the
 * brackets, or between the brackets and the `:` — to its Excel spelling.
 * Returns `undefined` when the text is not an address, which is the signal
 * to leave the reference alone rather than mangle it.
 */
function odsAddressToExcel(part: string): string | undefined {
  // The separator is the *last* dot: a sheet name may contain one
  // (`['Q1.2024'.A1]`), an address never does.
  const dot = part.lastIndexOf(".")
  if (dot < 0) return undefined
  const address = part.slice(dot + 1)
  if (!ODS_ADDRESS.test(address)) return undefined

  let sheet = part.slice(0, dot)
  // An external reference (`['budget.ods'#$Sheet1.A1]`) has no Excel
  // spelling this reader can produce — leave the whole thing verbatim.
  if (sheet.includes("#")) return undefined
  // `$Sheet1` marks the sheet absolute; Excel has no notation for that, and
  // a cross-sheet reference never shifts on copy anyway.
  if (sheet.startsWith("$")) sheet = sheet.slice(1)

  return sheet ? `${sheet}!${address}` : address
}

/**
 * Convert an ODS formula to Excel-style formula.
 * ODS: "of:=SUM([.A1:.A10])" → "SUM(A1:A10)"
 */
function odsFormulaToExcel(formula: string): string {
  // Strip "of:=" or "oooc:=" prefix
  let f = formula
  if (f.startsWith("of:=")) f = f.slice(4)
  else if (f.startsWith("oooc:=")) f = f.slice(6)
  else if (f.startsWith("=")) f = f.slice(1)

  // Convert [.A1:.B2] → A1:B2, [.A1] → A1, and the cross-sheet forms
  // LibreOffice writes — [$Sheet2.A1] / [Sheet2.A1] → Sheet2!A1,
  // [$Sheet2.A1:.B2] → Sheet2!A1:B2. Matching on a literal `[.` (as this
  // did) decoded only the local forms and left every cross-sheet reference
  // in the file as raw ODF text. See #405.
  //
  // Split on string literals first, as the writer does, so a bracketed
  // token inside one is left as the text it is.
  const parts = f.split(/("(?:[^"]|"")*")/)
  for (let i = 0; i < parts.length; i++) {
    if (i % 2 === 1) continue
    parts[i] = parts[i]!.replace(/\[([^\]]*)\]/g, (match, body: string) => {
      // A sheet name cannot contain `:`, so this only ever splits a range.
      const halves = body.split(":")
      if (halves.length > 2) return match
      const first = odsAddressToExcel(halves[0]!)
      if (first === undefined) return match
      if (halves.length === 1) return first
      const second = odsAddressToExcel(halves[1]!)
      if (second === undefined) return match
      return `${first}:${second}`
    })
  }

  return parts.join("")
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
    if (!name || !address) continue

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

/** Whether a table, column or row names a layout style content.xml lacks. */
function lacksLayoutStyle(doc: XmlElement, layouts: LayoutStyles): boolean {
  const lacks = (family: LayoutFamily, el: XmlElement) =>
    el.attrs["table:style-name"] !== undefined && !layoutOf(layouts, family, el)
  const body = findChild(doc, "body")
  const spreadsheet = body && findChild(body, "spreadsheet")
  for (const table of spreadsheet ? findChildren(spreadsheet, "table") : []) {
    if (lacks("table", table)) return true
    for (const column of tableColumns(table)) if (lacks("table-column", column)) return true
    for (const row of tableRows(table)) if (lacks("table-row", row)) return true
  }
  return false
}

function parseContentXml(
  doc: XmlElement,
  layouts: LayoutStyles,
  options?: ReadOptions,
  stylesDoc?: XmlElement,
): { sheets: Sheet[]; namedRanges?: NamedRange[] } {
  const sheets: Sheet[] = []

  const range = options?.range === undefined ? undefined : parseRangeFilter(options.range)
  const cellLimit = options?.maxTotalCells ?? MAX_TOTAL_CELLS

  // Parse styles for use when readStyles is enabled
  const readStyles = options?.readStyles ?? false
  const parsed = readStyles ? parseCellStyles(doc, stylesDoc) : undefined
  const styleDefs = parsed?.cells ?? new Map<string, CellStyle>()
  let repeatedRuns = 0
  const budget = layoutBudget()

  // Navigate: document-content > body > spreadsheet > table
  const body = findChild(doc, "body")
  if (!body) return { sheets }

  const spreadsheet = findChild(body, "spreadsheet")
  if (!spreadsheet) return { sheets }

  const tables = findChildren(spreadsheet, "table")
  const namedRanges: NamedRange[] = []
  readNamedRanges(spreadsheet, namedRanges)

  const validations = createValidationReader(spreadsheet, (formula) =>
    odsFormulaToExcel(`of:=${formula}`),
  )
  const filter = options?.sheets
  for (const [index, table] of tables.entries()) {
    const name = table.attrs["table:name"] ?? `Sheet${index + 1}`
    // Named ranges describe the whole document even when filtering sheets.
    readNamedRanges(table, namedRanges, name)
    // Use the source index even after skipping sheets. An empty table
    // selected by name, index or predicate is still a selected sheet.
    if (typeof filter === "function") {
      if (!filter({ name, index }, index)) continue
    } else if (filter?.length && !filter.some((spec) => spec === name || spec === index)) {
      continue
    }

    const rows: CellValue[][] = []
    const merges: MergeRange[] = []
    const cells = new Map<string, Cell>()

    // LibreOffice puts a column's format on the column rather than on its
    // cells: `<table:table-column table:default-cell-style-name="ce1"/>`,
    // where `ce1` names the data style. A date column's `yyyy-mm-dd` lives
    // there and nowhere else, so a document read without this came back
    // with its values and none of its formats. See #464.
    const defaults = readStyles ? readColumnDefaultStyles(table, styleDefs) : []
    const padding = styleDefs.get("Default")

    let pendingEmptyRows = 0
    let maxWidth = 0
    const rowRuns: RowRun[] = []

    // `maxRows` and `range` are on the shared `ReadOptions`, whose doc makes
    // no format-specific claim — but this reader used to read neither, so a
    // caller bounding a large ODS file got the whole thing and no warning.
    // See #439 §U. `maxRows` stops the walk; `range` masks afterwards,
    // matching what readXlsx returns for the same option.
    const maxRowsLimit = Math.min(
      MAX_ROW_INDEX + 1,
      options?.maxRows && options.maxRows > 0 ? options.maxRows : Infinity,
    )

    for (const tableRow of tableRows(table)) {
      if (rows.length >= maxRowsLimit) break
      const rowRepeat = Math.ceil(Number(tableRow.attrs["table:number-rows-repeated"] ?? "1"))
      // Skip invalid repeats before they can flush or poison a pending gap.
      if (!(rowRepeat > 0)) continue

      const rowStyle = tableRow.attrs["table:default-cell-style-name"]
      const height = layoutOf(layouts, "table-row", tableRow)?.height
      const hidden = isHidden(tableRow)
      if (height !== undefined || hidden) {
        const start = rows.length + pendingEmptyRows
        rowRuns.push({ start, count: rowRepeat, height, hidden })
      }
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
          (last.style && last.style !== padding) ||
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
        pendingEmptyRows += rowRepeat
        continue
      }

      // Check the retained bounding box before allocating even the gap.
      // A wider earlier row still counts. A populated row beyond maxRows
      // makes the gap interior but does not contribute its own width.
      const start = Math.min(maxRowsLimit, rows.length + pendingEmptyRows)
      const end = Math.min(maxRowsLimit, start + rowRepeat)
      if (start < end) maxWidth = Math.max(maxWidth, width)
      const projected = end * maxWidth
      if (projected > cellLimit) {
        throw new ParseError(
          `Sheet spans ${projected} cells, over the ${cellLimit} limit. ` +
            "Raise `maxTotalCells` if the sheet really is this large.",
        )
      }

      while (rows.length < start) rows.push([])
      pendingEmptyRows = 0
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
              (row > start || r) && entry.value instanceof Date
                ? new Date(entry.value)
                : entry.value
            rowData[col] = value

            // Collect cell metadata (formulas, hyperlinks, styles)
            const style = entry.style === undefined ? defaults[col] : entry.style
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

    const sheet: Sheet = { name, rows }

    if (validations) {
      // A pass of its own: the row loop stops at `maxRows` and trims padding.
      const reader = validations()
      for (const row of tableRows(table)) {
        const repeat = Math.ceil(Number(row.attrs["table:number-rows-repeated"] ?? "1"))
        if (repeat > 0) reader.add(row, repeat)
      }
      const found = reader.finish()
      if (found) sheet.dataValidations = found
    }

    const layout = layoutOf(layouts, "table", table)
    if (layout?.hidden) sheet.hidden = true
    if (layout?.tabColor) sheet.view = { tabColor: { ...layout.tabColor } }
    const columns = readColumns(table, layouts, maxWidth, budget)
    if (columns) sheet.columns = columns
    const rowDefs = toRowDefs(rowRuns, rows.length, maxRowsLimit, budget)
    if (rowDefs) sheet.rowDefs = rowDefs

    if (merges.length > 0) {
      sheet.merges = merges
    }

    if (cells.size > 0) {
      sheet.cells = cells
    }

    sheets.push(sheet)
  }

  return namedRanges.length ? { sheets, namedRanges } : { sheets }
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

// ── Main Reader ─────────────────────────────────────────────────────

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
  let zip: BufferedZipReader
  try {
    zip = new BufferedZipReader(data, options?.maxDecompressedBytes)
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
  const contentXml = await extract("content.xml")
  const doc = parseXml(contentXml)
  const parseStylesXml = async () =>
    zip.has("styles.xml") ? parseXml(await extract("styles.xml")) : undefined
  let stylesDoc = options?.readStyles ? await parseStylesXml() : undefined
  const layouts = parseLayoutStyles(doc, "automatic-styles")
  if (lacksLayoutStyle(doc, layouts)) {
    stylesDoc ??= await parseStylesXml()
    if (stylesDoc) parseLayoutStyles(stylesDoc, "styles", layouts)
  }
  const { sheets, namedRanges } = parseContentXml(doc, layouts, options, stylesDoc)

  if (zip.has("settings.xml")) readPanes(parseXml(await extract("settings.xml")), sheets)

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
