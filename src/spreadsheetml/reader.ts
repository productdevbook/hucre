// ── SpreadsheetML 2003 Reader ───────────────────────────────────────
// Read Excel's "XML Spreadsheet 2003" format: one XML document with a
// <Workbook> root in the urn:schemas-microsoft-com:office:spreadsheet
// namespace, each <Worksheet> holding a <Table> of <Row>s and <Cell>s.
//
// It is still what a lot of software exports when it wants Excel to open a
// file without writing a ZIP — banks, ERPs, reporting tools — and those
// files are very often saved with an .xls name. `read()` used to sniff one
// as generic tabular XML and return its attribute names as cells, with no
// error, so a caller had no way to know the rows were wrong.
//
// Read-only, and values only: cell values, sheet names, visibility and
// merges. Formulas arrive as their cached value; styles, column widths,
// comments and named ranges are not read.

import type { CellValue, MergeRange, ReadInput, ReadOptions, Sheet, Workbook } from "../_types"
import { readInputToUint8Array } from "../_input"
import { detectBom } from "../csv/encoding"
import { dateToSerial, isDateFormat, parseUtcDefaultDateTime, serialToDate } from "../_date"
import { ParseError } from "../errors"
import { MAX_TOTAL_CELLS } from "../limits"
import { parseXml, type XmlElement } from "../xml/parser"
import { childElements, findChild, findDescendant } from "../xml/tree"
import { assertInSheetBounds, densify, placeCell } from "../xls/reader"

/** How far the XML declaration is read looking for its `encoding`. */
const MAX_DECLARATION_BYTES = 4096

/** The namespace every SpreadsheetML 2003 workbook declares on its root. */
export const SPREADSHEETML_NAMESPACE = "urn:schemas-microsoft-com:office:spreadsheet"

/**
 * Whether the start of an XML document is a SpreadsheetML 2003 workbook.
 *
 * The root has to be a `<Workbook>`, and either Excel's
 * `<?mso-application progid="Excel.Sheet"?>` precedes it or the root
 * binds its own prefix (or, unprefixed, the default namespace) to the
 * SpreadsheetML namespace. The namespace alone is not enough: Excel's
 * "Save as Web Page" HTML declares it on `<html>`, and that is a table for
 * the HTML reader; nor is the URI appearing in some other attribute of an
 * ordinary `<Workbook>` record. Only a prefix is needed, which is what
 * `read()`'s sniffing has.
 *
 * `undefined` means the prefix ended before the root's start tag did — in
 * the prolog, the root's name or its attributes — so it cannot say; the
 * caller can look at a longer one.
 */
export function looksLikeSpreadsheetMl(head: string): boolean | undefined {
  let rest = head.trimStart()
  let progId = false
  // Step over the prolog (declaration, processing instructions, comments,
  // doctype) to reach the root's start tag.
  while (rest.startsWith("<?") || rest.startsWith("<!")) {
    const close = rest.startsWith("<?") ? "?>" : rest.startsWith("<!--") ? "-->" : ">"
    const end = rest.indexOf(close)
    if (end < 0) return undefined
    const node = rest.slice(0, end + close.length)
    if (/^<\?mso-application\s[^>]*progid\s*=\s*["']excel\.sheet["']/i.test(node)) progId = true
    rest = rest.slice(node.length).trimStart()
  }

  const root = /^<(?:([\w.-]+):)?Workbook(?=[\s/>])/.exec(rest)
  if (!root) return /^<[\w.:-]*$/.test(rest) ? undefined : false
  if (progId) return true
  const end = startTagEnd(rest)
  if (end < 0) return undefined
  const binding = root[1] === undefined ? "xmlns" : `xmlns:${root[1]}`
  for (const match of rest.slice(0, end).matchAll(/\s([\w.:-]+)\s*=\s*(["'])(.*?)\2/g)) {
    if (match[1] === binding && match[3] === SPREADSHEETML_NAMESPACE) return true
  }
  return false
}

/** Where the start tag at the head of `text` ends, skipping a `>` inside a quoted value; -1 when it does not. */
function startTagEnd(text: string): number {
  let quote = ""
  for (let i = 1; i < text.length; i++) {
    const ch = text[i]!
    if (quote) {
      if (ch === quote) quote = ""
    } else if (ch === '"' || ch === "'") {
      quote = ch
    } else if (ch === ">") {
      return i
    }
  }
  return -1
}

/** Read a SpreadsheetML 2003 (XML Spreadsheet) workbook into the standard {@link Workbook} model. */
export async function readSpreadsheetMl(
  input: ReadInput | string,
  options?: ReadOptions,
): Promise<Workbook> {
  const text =
    typeof input === "string"
      ? input
      : decode(await readInputToUint8Array(input, options?.maxInputBytes))
  return parseWorkbook(text, options)
}

function decode(data: Uint8Array): string {
  const bom = detectBom(data)
  if (bom) return new TextDecoder(bom.encoding).decode(data.subarray(bom.length))
  return new TextDecoder(declaredEncoding(data) ?? "utf-8").decode(data)
}

/**
 * The `encoding` an XML declaration names, when `TextDecoder` knows it.
 *
 * Without a BOM the declaration is the only thing that says how the bytes
 * are encoded, and exporters do write `encoding="iso-8859-1"` — LibreOffice's
 * tdf#158483 fixture is one. Decoded as UTF-8, every accented letter came
 * back as U+FFFD. The declaration itself is ASCII in any ASCII-compatible
 * encoding, so it can be read before the encoding is known.
 *
 * The whole declaration is read, through its `?>`: whitespace is allowed
 * between its attributes, so `encoding` can sit past any fixed prefix. A
 * declaration that does not end within {@link MAX_DECLARATION_BYTES} is
 * refused rather than read as undeclared.
 */
function declaredEncoding(data: Uint8Array): string | undefined {
  const head = new TextDecoder("latin1").decode(data.subarray(0, MAX_DECLARATION_BYTES))
  const start = /^\s*<\?xml\s/.exec(head)
  if (!start) return undefined
  const end = head.indexOf("?>", start[0].length)
  if (end < 0) {
    throw new ParseError(
      `Invalid SpreadsheetML: the XML declaration does not end within ${MAX_DECLARATION_BYTES} bytes`,
    )
  }
  const declaration = head.slice(0, end)
  const label = /\bencoding\s*=\s*["']([A-Za-z0-9._-]+)["']/.exec(declaration)?.[1]
  if (label === undefined) return undefined
  try {
    return new TextDecoder(label).encoding
  } catch {
    return undefined
  }
}

/** What a cell needs from the workbook to decide whether a number is a date. */
interface DateContext {
  /** Style `ss:ID` to its `NumberFormat ss:Format`. */
  numberFormats: Map<string, string>
  date1904: boolean
  dates: "date" | "serial"
}

function parseWorkbook(text: string, options?: ReadOptions): Workbook {
  const workbook = findDescendant(
    // In rich text, a whitespace-only run that sits beside a tag and holds
    // a line break is the file's indentation, not content: a pretty-printed
    // `<ss:Data>` (LibreOffice's tdf#158483 fixture) otherwise brings every
    // newline and indent between `<B>`, `<U>` and `<Font>` into the cell.
    // Excel writes a break between two runs as `&#10;`, possibly with
    // spaces beside it, and only the parser still sees that it was written
    // as a reference rather than as the file's layout.
    parseXml(text, { dropIndentation: true }),
    "Workbook",
  )
  if (!workbook) {
    throw new ParseError("Invalid SpreadsheetML: no <Workbook> element")
  }

  // `<x:ExcelWorkbook><x:Date1904/>` marks the 1904 system, which only
  // matters for a date stored as a number; a DateTime is ISO text.
  const fileIs1904 =
    findChild(findChild(workbook, "ExcelWorkbook") ?? workbook, "Date1904") !== undefined
  const date1904 =
    options?.dateSystem === "1904" || ((options?.dateSystem ?? "auto") === "auto" && fileIs1904)
  const dateContext: DateContext = {
    numberFormats: readNumberFormats(workbook),
    date1904,
    dates: options?.dates ?? "date",
  }

  const cellLimit = options?.maxTotalCells ?? MAX_TOTAL_CELLS
  const sheets: Sheet[] = []
  let index = 0
  for (const worksheet of childElements(workbook)) {
    if (worksheet.local !== "Worksheet") continue
    const name = attr(worksheet, "Name") ?? `Sheet${index + 1}`
    const visibility = readVisibility(worksheet)
    const info = { name, index, ...visibility }
    index++
    if (!isSelected(info, options?.sheets)) continue

    const sheet = parseWorksheet(worksheet, name, cellLimit, options?.maxRows ?? 0, dateContext)
    if (visibility.hidden) sheet.hidden = true
    if (visibility.veryHidden) sheet.veryHidden = true
    sheets.push(sheet)
  }
  return { sheets, dateSystem: date1904 ? "1904" : "1900" }
}

/**
 * Number formats by style id, following `ss:Parent` for a style that does
 * not set its own.
 *
 * A style that names no parent inherits from "Default", as every style
 * does in Excel: one that only sets a font still shows numbers in the
 * Default style's date format.
 */
function readNumberFormats(workbook: XmlElement): Map<string, string> {
  const own = new Map<string, string | undefined>()
  const parents = new Map<string, string>()
  const styles = findChild(workbook, "Styles")
  for (const style of styles ? childElements(styles) : []) {
    if (style.local !== "Style") continue
    const id = attr(style, "ID")
    if (id === undefined) continue
    // A `<NumberFormat>` without `ss:Format` is General by the schema's
    // default, so it overrides a date format on the parent style.
    const numberFormat = findChild(style, "NumberFormat")
    own.set(id, numberFormat ? (attr(numberFormat, "Format") ?? "General") : undefined)
    const parent = attr(style, "Parent") ?? (id === "Default" ? undefined : "Default")
    if (parent !== undefined) parents.set(id, parent)
  }

  // Each walk records the styles it passed and gives them all its answer,
  // so a style is resolved once however long the chains that run through
  // it: walking every chain from the top was quadratic in the style count.
  // `null` is "no format reachable", which a cycle in `ss:Parent` ends in.
  const memo = new Map<string, string | null>()
  for (const id of own.keys()) {
    const path: string[] = []
    const onPath = new Set<string>()
    let result: string | null = null
    let current: string | undefined = id
    while (current !== undefined) {
      const cached = memo.get(current)
      if (cached !== undefined) {
        result = cached
        break
      }
      if (onPath.has(current)) break
      onPath.add(current)
      path.push(current)
      const format = own.get(current)
      if (format !== undefined) {
        result = format
        break
      }
      current = parents.get(current)
    }
    for (const node of path) memo.set(node, result)
  }

  const resolved = new Map<string, string>()
  for (const [id, format] of memo) {
    if (format !== null) resolved.set(id, format)
  }
  return resolved
}

/**
 * Excel's named formats, and whether each is a date. They are not format
 * codes, so `isDateFormat` cannot be asked: it reads the y in "Currency"
 * or the d in "Fixed" as date tokens. "General Date" is a date and time.
 */
const NAMED_FORMAT_IS_DATE = new Map([
  ["general", false],
  ["general number", false],
  ["general date", true],
  ["long date", true],
  ["medium date", true],
  ["short date", true],
  ["long time", true],
  ["medium time", true],
  ["short time", true],
  ["currency", false],
  ["euro currency", false],
  ["fixed", false],
  ["standard", false],
  ["percent", false],
  ["scientific", false],
  ["yes/no", false],
  ["true/false", false],
  ["on/off", false],
])

function isDateNumberFormat(format: string | undefined): boolean {
  if (format === undefined) return false
  return NAMED_FORMAT_IS_DATE.get(format.toLowerCase()) ?? isDateFormat(format)
}

/**
 * An attribute in the spreadsheet namespace. Excel writes them with the
 * `ss:` prefix, but the prefix is the producer's choice and the default
 * namespace makes an unprefixed name just as valid, so the local name is
 * what is matched.
 */
function attr(el: XmlElement, localName: string): string | undefined {
  const prefixed = el.attrs[`ss:${localName}`]
  if (prefixed !== undefined) return prefixed
  for (const [key, value] of Object.entries(el.attrs)) {
    if (key === localName || key.endsWith(`:${localName}`)) return value
  }
  return undefined
}

/** `<x:WorksheetOptions><x:Visible>SheetHidden</x:Visible>` — absent means visible. */
function readVisibility(worksheet: XmlElement): { hidden?: boolean; veryHidden?: boolean } {
  const visible = findChild(findChild(worksheet, "WorksheetOptions") ?? worksheet, "Visible")
  const state = visible ? textOf(visible).trim() : ""
  if (state === "SheetHidden") return { hidden: true }
  if (state === "SheetVeryHidden") return { veryHidden: true }
  return {}
}

function isSelected(
  info: { name: string; index: number; hidden?: boolean; veryHidden?: boolean },
  filter: ReadOptions["sheets"],
): boolean {
  if (filter === undefined) return true
  if (typeof filter === "function") return filter(info, info.index)
  if (filter.length === 0) return true
  return filter.some((spec) => spec === info.name || spec === info.index)
}

function parseWorksheet(
  worksheet: XmlElement,
  name: string,
  cellLimit: number,
  maxRows: number,
  dateContext: DateContext,
): Sheet {
  const rows: CellValue[][] = []
  const merges: MergeRange[] = []

  // `ss:Index` lets a file put a cell anywhere, so a few bytes can name a
  // corner far from A1. The bounding box is what `rows` costs, so that is
  // what is checked, as in the XLS reader. See #363.
  let widestCol = 0
  const setCell = (row: number, col: number, value: CellValue): void => {
    assertInSheetBounds(row, col)
    if (col >= widestCol) widestCol = col + 1
    const boundingBox = Math.max(rows.length, row + 1) * widestCol
    if (boundingBox > cellLimit) {
      throw new ParseError(
        `Sheet spans ${boundingBox} cells, over the ${cellLimit} limit. ` +
          "Raise `maxTotalCells` if the sheet really is this large.",
      )
    }
    let r = rows[row]
    if (!r) r = rows[row] = []
    placeCell(r, col, value)
  }

  const table = findChild(worksheet, "Table")
  // `ss:TopCell` and `ss:LeftCell` place the table in the sheet, and the
  // rows' and cells' `ss:Index` count from there, not from A1. Excel writes
  // (1, 1) when it saves a whole sheet; a range saved as XML carries its
  // position here.
  const topOffset = table ? (oneBasedAttr(table, "TopCell") ?? 0) : 0
  const leftOffset = table ? (oneBasedAttr(table, "LeftCell") ?? 0) : 0
  let row = topOffset - 1
  for (const rowEl of table ? childElements(table) : []) {
    if (rowEl.local !== "Row") continue
    // `ss:Index` is 1-based and only written after a gap; without it a row
    // follows the previous one.
    const rowIndex = oneBasedAttr(rowEl, "Index")
    row = rowIndex === undefined ? row + 1 : rowIndex + topOffset
    if (maxRows > 0 && row >= maxRows) break
    // A cell without its own style takes its row's, then the workbook's
    // "Default". Column styles are not consulted.
    const rowStyle = attr(rowEl, "StyleID") ?? "Default"

    let col = leftOffset - 1
    for (const cellEl of childElements(rowEl)) {
      if (cellEl.local !== "Cell") continue
      const colIndex = oneBasedAttr(cellEl, "Index")
      col = colIndex === undefined ? col + 1 : colIndex + leftOffset
      const across = countAttr(cellEl, "MergeAcross")
      const down = countAttr(cellEl, "MergeDown")
      if (across > 0 || down > 0) {
        // A cell without `<Data>` never reaches `setCell`, and a merge's far
        // corner is not checked there either, so a few bytes could name a
        // range that consumers then walk cell by cell. Its area is bounded
        // by `maxTotalCells` too, as the ODS reader bounds its merges: an
        // in-bounds merge can still cover the whole sheet.
        assertInSheetBounds(row + down, col + across)
        const area = (down + 1) * (across + 1)
        if (area > cellLimit) {
          throw new ParseError(
            `A merge covers ${area} cells, over the ${cellLimit} limit. ` +
              "Raise `maxTotalCells` if the merge really is this large.",
          )
        }
        merges.push({ startRow: row, endRow: row + down, startCol: col, endCol: col + across })
      }

      const data = findChild(cellEl, "Data")
      if (data) {
        const format = dateContext.numberFormats.get(attr(cellEl, "StyleID") ?? rowStyle)
        setCell(row, col, parseData(data, format, dateContext))
      }
      // A merged cell owns the columns it spans, so the next cell without
      // an `ss:Index` starts after them.
      col += across
    }

    // `ss:Span` repeats this row's formatting over that many more rows; the
    // next row without an `ss:Index` starts after them.
    row += countAttr(rowEl, "Span")
  }

  densify(rows, widestCol)
  const sheet: Sheet = { name, rows }
  if (merges.length > 0) sheet.merges = merges
  return sheet
}

/** A 1-based attribute such as `ss:Index` or `ss:TopCell`, returned 0-based, or `undefined` when absent. */
function oneBasedAttr(el: XmlElement, localName: string): number | undefined {
  const raw = attr(el, localName)
  if (raw === undefined) return undefined
  const n = Number(raw)
  if (!Number.isInteger(n) || n < 1) {
    throw new ParseError(
      `Invalid SpreadsheetML: ss:${localName}="${raw}" is not a positive integer`,
    )
  }
  return n - 1
}

/** A non-negative count such as `ss:MergeAcross`, 0 when absent. */
function countAttr(el: XmlElement, localName: string): number {
  const raw = attr(el, localName)
  if (raw === undefined) return 0
  const n = Number(raw)
  if (!Number.isInteger(n) || n < 0) {
    throw new ParseError(
      `Invalid SpreadsheetML: ss:${localName}="${raw}" is not a non-negative integer`,
    )
  }
  return n
}

/**
 * The value of a `<Data ss:Type="…">` element.
 *
 * Rich text is written as HTML inside `<ss:Data>` (`<B>`, `<Font>`, …), so
 * the text is collected from every descendant rather than the direct
 * children only.
 */
function parseData(
  data: XmlElement,
  format: string | undefined,
  dateContext: DateContext,
): CellValue {
  const text = textOf(data)
  switch (attr(data, "Type")) {
    case "Number": {
      const n = Number(text)
      if (text.trim() === "" || !Number.isFinite(n)) return text
      // Excel writes a date as a DateTime, but a Number under a date
      // format is valid too, and other producers write dates that way.
      if (dateContext.dates === "date" && isDateNumberFormat(format)) {
        return serialToDate(n, dateContext.date1904)
      }
      return n
    }
    case "Boolean":
      return text.trim() === "1" || text.trim().toLowerCase() === "true"
    case "DateTime": {
      // Written as a zone-less ISO timestamp (2026-01-15T00:00:00.000),
      // which is a wall-clock value like ODS's and read as UTC the same
      // way, so the calendar day does not depend on the reader's zone.
      const date = parseUtcDefaultDateTime(text)
      if (date === undefined) return text
      return dateContext.dates === "serial" ? dateToSerial(date, dateContext.date1904) : date
    }
    default:
      // "String", and "Error", whose text is the error token (#DIV/0!) —
      // the same value readXls returns for an error cell.
      return text
  }
}

/**
 * The text of an element and everything below it.
 *
 * Indentation between rich-text tags is gone by now: the document is
 * parsed with `dropIndentation`, see {@link parseWorkbook}.
 */
function textOf(el: XmlElement): string {
  let out = ""
  for (const child of el.children) out += typeof child === "string" ? child : textOf(child)
  return out
}
