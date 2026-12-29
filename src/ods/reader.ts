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
import { assertNotEncrypted, readInputToUint8Array } from "../_input"
import { BufferedZipReader } from "../zip/reader"
import { decodePart } from "../_decode"
import { parseXml, type XmlElement } from "../xml/parser"
import { parseRange } from "../cell-utils"
import { clampRepeat, decodeOdsCell, parseOdsDateTime } from "./cell-decoder"
import { MAX_COL_INDEX, MAX_REPEAT_COUNT, MAX_ROW_INDEX, MAX_TOTAL_CELLS } from "../limits"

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

// ── Style Parsing ───────────────────────────────────────────────────

interface OdsStyleDef {
  bold?: boolean
  italic?: boolean
  fontSize?: number
  fontColor?: string // hex with '#' prefix
  backgroundColor?: string // hex with '#' prefix
  /** Excel-style number format reconstructed from a data style */
  numFmt?: string
}

function parseStyles(doc: XmlElement, stylesXml?: string): Map<string, OdsStyleDef> {
  const styles = new Map<string, OdsStyleDef>()

  // Common styles in styles.xml precede automatic styles in content.xml.
  // Read data styles across both blocks before resolving any cell style.
  // The parsed trees are private to this read, and later definitions win.
  const common = stylesXml === undefined ? undefined : findChild(parseXml(stylesXml), "styles")
  const automatic = findChild(doc, "automatic-styles")
  const definitions = common ?? automatic
  if (!definitions) return styles
  if (common && automatic) common.children = common.children.concat(automatic.children)

  const dataStyleMap = parseDataStyles(definitions)
  const styleElements = findChildren(definitions, "style")
  for (const styleEl of styleElements) {
    const family = styleEl.attrs["style:family"]
    if (family !== "table-cell") continue

    const name = styleEl.attrs["style:name"]
    if (!name) continue

    const def: OdsStyleDef = {}

    // Parse text properties
    const textProps = findChild(styleEl, "text-properties")
    if (textProps) {
      if (textProps.attrs["fo:font-weight"] === "bold") {
        def.bold = true
      }
      if (textProps.attrs["fo:font-style"] === "italic") {
        def.italic = true
      }
      const fontSize = textProps.attrs["fo:font-size"]
      if (fontSize) {
        // Parse "12pt" → 12
        const match = fontSize.match(/^(\d+(?:\.\d+)?)/)
        if (match) def.fontSize = parseFloat(match[1])
      }
      const color = textProps.attrs["fo:color"]
      if (color) {
        def.fontColor = color
      }
    }

    // Parse cell properties (background)
    const cellProps = findChild(styleEl, "table-cell-properties")
    if (cellProps) {
      const bgColor = cellProps.attrs["fo:background-color"]
      if (bgColor && bgColor !== "transparent") {
        def.backgroundColor = bgColor
      }
    }

    // Resolve `style:data-style-name` to an Excel-style format code
    const dataStyleRef = styleEl.attrs["style:data-style-name"]
    if (dataStyleRef) {
      const numFmt = dataStyleMap.get(dataStyleRef)
      if (numFmt) def.numFmt = numFmt
    }

    styles.set(name, def)
  }

  return styles
}

// ── Data-style (number format) parsing ──────────────────────────────

/**
 * Parse `<number:number-style>`, `<number:percentage-style>`,
 * `<number:date-style>`, `<number:time-style>`, and
 * `<number:currency-style>` elements into Excel-compatible format codes.
 */
function parseDataStyles(autoStyles: XmlElement): Map<string, string> {
  const out = new Map<string, string>()
  /** style name → the sections it maps to, by `<style:map>` condition */
  const mapped = new Map<string, Array<{ condition: string; target: string }>>()

  for (const child of autoStyles.children) {
    if (typeof child === "string") continue
    const local = child.local
    const name = child.attrs["style:name"]
    if (!name) continue

    if (!/^(number|percentage|currency|date|text|time)-style$/.test(local)) continue
    const code = serializeDataStyleChildren(child)
    if (!code) continue
    out.set(name, code)

    const maps = findChildren(child, "map")
    if (maps.length > 0) {
      mapped.set(
        name,
        maps.map((m) => ({
          condition: m.attrs["style:condition"] ?? "",
          target: m.attrs["style:apply-style-name"] ?? "",
        })),
      )
    }
  }

  // Reassemble Excel's `positive;negative;zero` from the styles a
  // `<style:map>` chains together. The style a cell points at holds the
  // negative section, and the maps name the styles for the other two — the
  // inverse of what getOrCreateDataStyleName writes, and of what
  // LibreOffice writes.
  for (const [name, maps] of mapped) {
    let positive: string | undefined
    let zero: string | undefined
    for (const { condition, target } of maps) {
      const code = out.get(target)
      if (!code) continue
      if (condition.includes(">")) positive = code
      else if (condition.includes("=")) zero = code
    }
    // Without a section for the values the main style does not cover, the
    // maps describe something this reader cannot express — keep the main
    // style's own code rather than inventing sections around it.
    if (!positive) continue
    const negative = out.get(name)!
    out.set(name, zero ? `${positive};${negative};${zero}` : `${positive};${negative}`)
  }

  return out
}

/**
 * The integer half of a number format, from the digit counts ODF gives.
 *
 * `min-integer-digits="0"` means no digit is mandatory — `#` — and one
 * or more means that many `0`s. Grouping needs three positions before
 * the separator, so a single mandatory digit is `#,##0` and two is
 * `#,#00`.
 */
function integerPattern(minInteger: number, grouping: boolean): string {
  const mandatory = "0".repeat(minInteger)
  return grouping ? "#," + mandatory.padStart(3, "#") : mandatory || "#"
}

function formatCount(raw: string | undefined, fallback: number): number {
  if (raw === undefined) return fallback
  const n = parseInt(raw, 10)
  return Number.isFinite(n) ? Math.min(Math.max(n, 0), MAX_REPEAT_COUNT) : fallback
}

function directText(el: XmlElement): string {
  return el.children.filter((c) => typeof c === "string").join("")
}

function serializeDataStyleChildren(el: XmlElement): string {
  const bracketDuration =
    el.local === "time-style" && el.attrs["number:truncate-on-overflow"] === "false"
  let out = ""
  for (const child of el.children) {
    if (typeof child === "string") continue
    const local = child.local
    const long = child.attrs["number:style"] === "long"
    if (local === "number") {
      const maxDecimals = formatCount(child.attrs["number:decimal-places"], 0)
      // Absent means every decimal is shown, which is what this reader
      // assumed before it read the attribute at all — so a file written
      // by a tool that omits it reads exactly as it used to.
      const minDecimals = Math.min(
        formatCount(child.attrs["number:min-decimal-places"], maxDecimals),
        maxDecimals,
      )
      const minInteger = formatCount(child.attrs["number:min-integer-digits"], 1)
      const grouping = child.attrs["number:grouping"] === "true"

      // `0` is a digit always shown and `#` one shown only when there is
      // something to show, so the two counts are the difference between
      // `0.00` and `#.##`. See #535, which recorded this as a loss.
      out += integerPattern(minInteger, grouping)
      if (maxDecimals > 0) {
        out += `.${"0".repeat(minDecimals)}${"#".repeat(maxDecimals - minDecimals)}`
      }
    } else if (local === "scientific-number") {
      // `<number:scientific-number number:decimal-places="2"
      //  number:min-integer-digits="1" number:min-exponent-digits="2"/>`
      // is Excel's `0.00E+00`. The sign is always written: ODF has no
      // attribute for a bare `E00`, and Excel's own scientific formats
      // all carry one.
      const decimals = formatCount(child.attrs["number:decimal-places"], 0)
      const integerDigits = formatCount(child.attrs["number:min-integer-digits"], 1) || 1
      const exponentDigits = formatCount(child.attrs["number:min-exponent-digits"], 2) || 2
      // `##0` is engineering notation — the exponent steps in threes so
      // the integer part stays between 1 and 999. The interval is the
      // width of the run; the mandatory digits sit at its right.
      const interval = formatCount(child.attrs["number:exponent-interval"], 1) || 1
      const optional = Math.max(interval - integerDigits, 0)
      // `E+` forces a sign on a positive exponent, `E-` shows one only
      // when the exponent is negative. Absent means not forced.
      const sign = child.attrs["number:forced-exponent-sign"] === "true" ? "+" : "-"

      out +=
        "#".repeat(optional) +
        "0".repeat(integerDigits) +
        (decimals > 0 ? `.${"0".repeat(decimals)}` : "") +
        `E${sign}${"0".repeat(exponentDigits)}`
    } else if (local === "text-content") {
      // The placeholder for the cell's own text — Excel's `@`.
      out += "@"
    } else if (local === "currency-symbol" || local === "text") {
      const text = directText(child)
      // Currency symbols and multi-character literals need quotes.
      out += local === "text" && /^[\s\-/:.,()%]$/.test(text) ? text : `"${text}"`
    } else if (local === "year") {
      out += long ? "yyyy" : "yy"
    } else if (local === "month") {
      const textual = child.attrs["number:textual"] === "true"
      out += textual ? (long ? "mmmm" : "mmm") : long ? "mm" : "m"
    } else if (local === "day") {
      out += long ? "dd" : "d"
    } else if (local === "day-of-week") {
      out += long ? "dddd" : "ddd"
    } else if (local === "hours") {
      const tok = long ? "hh" : "h"
      out += bracketDuration && !out.includes("[") ? `[${tok}]` : tok
    } else if (local === "minutes") {
      out += long ? "mm" : "m"
    } else if (local === "seconds") {
      out += long ? "ss" : "s"
      // `number:decimal-places` on seconds is Excel's `ss.0` / `ss.00`.
      const places = formatCount(child.attrs["number:decimal-places"], 0)
      if (places > 0) out += `.${"0".repeat(places)}`
    } else if (local === "am-pm") {
      out += "AM/PM"
    }
  }
  if (el.local === "percentage-style" && !out.endsWith("%")) out += "%"
  return out
}

function odsColor(value: string) {
  return { rgb: value.replace(/^#/, "").toUpperCase() }
}

/** Convert a parsed ODS style def into a CellStyle */
function odsStyleToCellStyle(def: OdsStyleDef): CellStyle {
  const style: CellStyle = {}

  if (def.bold || def.italic || def.fontSize || def.fontColor) {
    style.font = {}
    if (def.bold) style.font.bold = true
    if (def.italic) style.font.italic = true
    if (def.fontSize) style.font.size = def.fontSize
    if (def.fontColor) style.font.color = odsColor(def.fontColor)
  }

  if (def.backgroundColor) {
    style.fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: odsColor(def.backgroundColor),
    }
  }

  if (def.numFmt) {
    style.numFmt = def.numFmt
  }

  return style
}

// ── Hyperlink Parsing ───────────────────────────────────────────────

/** Find the first <text:a> hyperlink anywhere under an element. */
function findHyperlink(el: XmlElement): { href: string; display: string } | undefined {
  for (const child of el.children) {
    if (typeof child === "string") continue
    const local = child.local
    if (local === "a") {
      const href = child.attrs["xlink:href"]
      if (href) return { href, display: collectText(child) }
    }
    const nested = findHyperlink(child)
    if (nested) return nested
  }
  return undefined
}

/** Extract text and hyperlink from a cell's children */
function extractTextAndHyperlink(cell: XmlElement): { text: string; hyperlink?: Hyperlink } {
  // A cell may hold multiple <text:p> paragraphs (ODF joins them with a
  // newline). Collect the full text of every paragraph — including any text
  // surrounding a hyperlink — rather than only the first paragraph or only
  // the anchor text.
  const paragraphs = findChildren(cell, "p")
  if (paragraphs.length === 0) return { text: "" }

  const text = paragraphs.map((p) => collectText(p)).join("\n")

  // Surface the first hyperlink found in the cell, if any, without dropping
  // the surrounding text.
  for (const p of paragraphs) {
    const link = findHyperlink(p)
    if (link) {
      return { text, hyperlink: { target: link.href, display: link.display } }
    }
  }

  return { text }
}

/** Recursively collect text from an element and its children,
 *  handling ODS special elements: text:span, text:s, text:line-break, text:tab */
function collectText(el: XmlElement): string {
  let text = ""
  for (const child of el.children) {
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
        // <text:span> and any other element — recurse into children
        text += collectText(child)
      }
    }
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

// Keep only resolved defaults. A repeated cell may span columns with
// different styles, so resolve its fallback by destination column.
function readColumnDefaultStyles(table: XmlElement, styles: Map<string, OdsStyleDef>) {
  const out: OdsStyleDef[] = []
  let index = 0
  for (const column of findChildren(table, "table-column")) {
    const style = styles.get(column.attrs["table:default-cell-style-name"]!)
    const end = Math.min(
      MAX_COL_INDEX + 1,
      index + (Math.ceil(Number(column.attrs["table:number-columns-repeated"])) || 1),
    )
    if (style) for (let i = index; i < end; i++) out[i] = style
    index = Math.max(index + 1, end)
    if (index > MAX_COL_INDEX) break
  }
  return out
}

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

function parseContentXml(
  xml: string,
  options?: ReadOptions,
  stylesXml?: string,
): { sheets: Sheet[]; namedRanges?: NamedRange[] } {
  const doc = parseXml(xml)
  const sheets: Sheet[] = []

  const cellLimit = options?.maxTotalCells ?? MAX_TOTAL_CELLS

  // Parse styles for use when readStyles is enabled
  const readStyles = options?.readStyles ?? false
  const styleDefs = readStyles ? parseStyles(doc, stylesXml) : new Map<string, OdsStyleDef>()

  // Navigate: document-content > body > spreadsheet > table
  const body = findChild(doc, "body")
  if (!body) return { sheets }

  const spreadsheet = findChild(body, "spreadsheet")
  if (!spreadsheet) return { sheets }

  const tables = findChildren(spreadsheet, "table")
  const namedRanges: NamedRange[] = []
  readNamedRanges(spreadsheet, namedRanges)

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

    // `maxRows` and `range` are on the shared `ReadOptions`, whose doc makes
    // no format-specific claim — but this reader used to read neither, so a
    // caller bounding a large ODS file got the whole thing and no warning.
    // See #439 §U. `maxRows` stops the walk; `range` masks afterwards,
    // matching what readXlsx returns for the same option.
    const maxRowsLimit = Math.min(
      MAX_ROW_INDEX + 1,
      options?.maxRows && options.maxRows > 0 ? options.maxRows : Infinity,
    )
    const rangeFilter = options?.range ? parseRange(options.range) : undefined

    for (const tableRow of tableRows(table)) {
      if (rows.length >= maxRowsLimit) break
      const rowRepeat = Math.ceil(Number(tableRow.attrs["table:number-rows-repeated"] ?? "1"))
      // Skip invalid repeats before they can flush or poison a pending gap.
      if (!(rowRepeat > 0)) continue

      // Collect cell entries with their repeat counts first,
      // so we can trim trailing nulls before expanding
      const cellEntries: Array<{
        value: CellValue
        repeat: number
        colSpan: number
        rowSpan: number
        // Undefined inherits the column. Null suppresses inheritance.
        style?: OdsStyleDef | null
        formula?: string
        hyperlink?: Hyperlink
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
          const { text, hyperlink } = extractTextAndHyperlink(child)
          const value = decodeOdsCell(child.attrs, text)
          // A cell's own style wins; the column's default only fills in
          // for cells that named none.
          const styleName = child.attrs["table:style-name"]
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
          for (let r = 0; r < entry.repeat; r++) {
            const value =
              (row > start || r) && entry.value instanceof Date
                ? new Date(entry.value)
                : entry.value
            rowData[col] = value

            // Collect merge ranges
            if (entry.colSpan > 1 || entry.rowSpan > 1) {
              merges.push({
                startRow: row,
                startCol: col,
                endRow: row + entry.rowSpan - 1,
                endCol: col + entry.colSpan - 1,
              })
            }

            // Collect cell metadata (formulas, hyperlinks, styles)
            const style = entry.style === undefined ? defaults[col] : entry.style
            if (entry.formula || entry.hyperlink || style) {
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
              if (style) cellData.style = odsStyleToCellStyle(style)

              cells.set(`${row},${col}`, cellData)
            }

            col++
          }
        }

        rows.push(rowData)
      }
    }

    // `range` masks rather than drops, so column indexes stay stable and a
    // row outside the span is present and empty — the same shape readXlsx
    // returns for the same option.
    if (rangeFilter) {
      for (let r = 0; r < rows.length; r++) {
        const row = rows[r]!
        const inRowSpan = r >= rangeFilter.startRow && r <= rangeFilter.endRow
        for (let c = 0; c < row.length; c++) {
          if (!inRowSpan || c < rangeFilter.startCol || c > rangeFilter.endCol) {
            row[c] = null
            cells.delete(`${r},${c}`)
          }
        }
      }
    }

    const sheet: Sheet = { name, rows }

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

    switch (local) {
      case "title":
        if (text) props.title = text
        break
      case "subject":
        if (text) props.subject = text
        break
      case "initial-creator":
        if (text) props.creator = text
        break
      case "description":
        if (text) props.description = text
        break
      case "keyword":
        if (text) props.keywords = text
        break
      case "creation-date":
        if (text) {
          // LibreOffice writes these without a zone designator, so they
          // need the same UTC reading as office:date-value. See #415.
          const d = parseOdsDateTime(text)
          if (d) props.created = d
        }
        break
      case "date":
        if (text) {
          const d = parseOdsDateTime(text)
          if (d) props.modified = d
        }
        break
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
  const stylesXml =
    options?.readStyles && zip.has("styles.xml") ? await extract("styles.xml") : undefined
  const { sheets, namedRanges } = parseContentXml(contentXml, options, stylesXml)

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
