// ODF styles: table-cell properties and data styles, plus the column, row
// and table properties that are layout rather than cell format.

import type {
  BorderSide,
  BorderLineStyle,
  CellStyle,
  Color,
  ColumnDef,
  FontStyle,
  Sheet,
} from "../_types"
import { cloneFont } from "../_style"
import type { XmlElement } from "../xml/parser"
import { MAX_COL_INDEX, MAX_REPEAT_COUNT, MAX_ROW_INDEX } from "../limits"
import { addBreaks, MAX_OUTLINE } from "./outline"
import { INDENT_POINTS } from "./style-writer"
import { charsFromLength, pointsFromLength } from "./units"

function findChild(el: XmlElement, localName: string): XmlElement | undefined {
  for (const child of el.children) {
    if (typeof child !== "string" && child.local === localName) return child
  }
  return undefined
}

function elements(el: XmlElement | undefined): XmlElement[] {
  return el ? el.children.filter((child) => typeof child !== "string") : []
}

function directText(el: XmlElement): string {
  return el.children.filter((c) => typeof c === "string").join("")
}

// ── Cell styles ─────────────────────────────────────────────────────

export type Attrs = Record<string, string>

/** Attributes accumulated down a parent chain, child over parent. */
export interface Resolved {
  text: Attrs
  cell: Attrs
  paragraph: Attrs
  dataStyle?: string
}

const SIDES = ["top", "right", "bottom", "left"] as const

const TEXT_ATTRS = [
  "style:font-name",
  "fo:font-family",
  "fo:font-size",
  "fo:font-weight",
  "fo:font-style",
  "style:text-underline-style",
  "style:text-underline-type",
  "style:text-line-through-style",
  "style:text-position",
  "fo:color",
]
const CELL_ATTRS = [
  "fo:background-color",
  ...SIDES.map((side) => `fo:border-${side}`),
  "style:diagonal-bl-tr",
  "style:diagonal-tl-br",
  "style:repeat-content",
  "style:text-align-source",
  "style:vertical-align",
  "fo:wrap-option",
  "style:cell-protect",
  "style:direction",
  "style:rotation-angle",
  "style:shrink-to-fit",
]
const PARAGRAPH_ATTRS = ["fo:text-align", "fo:margin-left", "style:writing-mode"]

// Only what `toCellStyle` reads is carried down, so a long chain of styles
// with foreign attributes does not grow with its length.
function pick(into: Attrs, from: Attrs | undefined, names: string[]): void {
  if (!from) return
  for (const name of names) if (from[name] !== undefined) into[name] = from[name]
}

export function inheritStyle(parent: Resolved | undefined, el: XmlElement): Resolved {
  const own = (name: string) => findChild(el, name)?.attrs
  const text = own("text-properties")
  const cell = own("table-cell-properties")
  const out: Resolved = {
    text: { ...parent?.text },
    cell: { ...parent?.cell },
    paragraph: { ...parent?.paragraph },
    dataStyle: el.attrs["style:data-style-name"] ?? parent?.dataStyle,
  }
  // Either spelling of the family replaces whichever the parent used.
  if (text?.["style:font-name"] !== undefined || text?.["fo:font-family"] !== undefined) {
    delete out.text["style:font-name"]
    delete out.text["fo:font-family"]
  }
  pick(out.text, text, TEXT_ATTRS)
  const shorthand = cell?.["fo:border"]
  if (shorthand !== undefined) {
    for (const side of SIDES) out.cell[`fo:border-${side}`] = shorthand
  }
  pick(out.cell, cell, CELL_ATTRS)
  pick(out.paragraph, own("paragraph-properties"), PARAGRAPH_ATTRS)
  return out
}

function color(value: string) {
  return { rgb: value.replace(/^#/, "").toUpperCase() }
}

// `fo:border` is XSL's "width style colour". LibreOffice also writes
// fine-dashed, double-thin, dash-dot and dash-dot-dot.
function borderSide(value: string | undefined): BorderSide | undefined {
  if (!value) return undefined
  let width = 0.74
  let line: string | undefined
  let rgb: string | undefined
  for (const token of value.trim().split(/\s+/)) {
    if (token.startsWith("#")) rgb = token
    else if (/^[\d.]/.test(token)) width = pointsFromLength(token) ?? width
    else if (token === "thin") width = 0.74
    else if (token === "medium") width = 1.76
    else if (token === "thick") width = 2.49
    else line = token
  }
  if (!line || line === "none" || line === "hidden") return undefined

  const heavy = width >= 1.25
  let style: BorderLineStyle
  if (line.startsWith("double")) style = "double"
  else if (line === "dotted") style = "dotted"
  else if (line === "dashed" || line === "fine-dashed") style = heavy ? "mediumDashed" : "dashed"
  else if (line === "dash-dot") style = heavy ? "mediumDashDot" : "dashDot"
  else if (line === "dash-dot-dot") style = heavy ? "mediumDashDotDot" : "dashDotDot"
  else if (width < 0.3) style = "hair"
  else style = width < 1.25 ? "thin" : width < 2.1 ? "medium" : "thick"
  return rgb ? { style, color: color(rgb) } : { style }
}

function toFont(attrs: Attrs, faces: Map<string, string>): FontStyle | undefined {
  const font: FontStyle = {}
  const family = faces.get(attrs["style:font-name"]!) ?? attrs["fo:font-family"]
  const name = (family ?? attrs["style:font-name"])?.replace(/^(['"])(.*)\1$/, "$2")
  if (name) font.name = name
  // A percentage is relative to the parent's size, which is not modelled.
  const size = pointsFromLength(attrs["fo:font-size"])
  if (size) font.size = size
  if (attrs["fo:font-weight"] === "bold") font.bold = true
  if (attrs["fo:font-style"] === "italic") font.italic = true
  const underline = attrs["style:text-underline-style"]
  if (underline && underline !== "none") {
    font.underline = attrs["style:text-underline-type"] === "double" ? "double" : true
  }
  const through = attrs["style:text-line-through-style"]
  if (through && through !== "none") font.strikethrough = true
  if (attrs["fo:color"]) font.color = color(attrs["fo:color"])
  // "super", "sub" or a raise in percent of the font height, then a size.
  const position = attrs["style:text-position"]?.split(" ")[0] ?? ""
  if (position === "super" || parseFloat(position) > 0) font.vertAlign = "superscript"
  else if (position === "sub" || parseFloat(position) < 0) font.vertAlign = "subscript"
  return Object.keys(font).length ? font : undefined
}

/** Excel's rotation, which has no form for text turned past the vertical. */
function textRotation(cell: Attrs): number | undefined {
  if (cell["style:direction"] === "ttb") return 255
  const angle = Math.round(Number(cell["style:rotation-angle"] ?? 0)) % 360
  if (angle > 0 && angle <= 90) return angle
  if (angle >= 270) return 450 - angle
}

/** Only what differs from the default, a locked cell that shows its formula. */
function cellProtection(value: string | undefined): CellStyle["protection"] {
  if (value === undefined) return
  const tokens = value.split(" ")
  const hidden = tokens.includes("formula-hidden") || value === "hidden-and-protected"
  const locked = tokens.includes("protected") || value === "hidden-and-protected"
  if (locked && !hidden) return
  return { ...(!locked && { locked }), ...(hidden && { hidden }) }
}

function toCellStyle(
  { text, cell, paragraph, dataStyle }: Resolved,
  faces: Map<string, string>,
  numberFormats: Map<string, string>,
): CellStyle {
  const style: CellStyle = {}
  const font = toFont(text, faces)
  if (font) style.font = font

  const background = cell["fo:background-color"]
  if (background && background !== "transparent") {
    style.fill = { type: "pattern", pattern: "solid", fgColor: color(background) }
  }

  const border: NonNullable<CellStyle["border"]> = {}
  for (const side of SIDES) {
    const value = borderSide(cell[`fo:border-${side}`])
    if (value) border[side] = value
  }
  const up = borderSide(cell["style:diagonal-bl-tr"])
  const down = borderSide(cell["style:diagonal-tl-br"])
  if (up || down) {
    border.diagonal = up ?? down
    if (up) border.diagonalUp = true
    if (down) border.diagonalDown = true
  }
  if (Object.keys(border).length) style.border = border

  const alignment: NonNullable<CellStyle["alignment"]> = {}
  if (cell["style:repeat-content"] === "true") alignment.horizontal = "fill"
  else if (cell["style:text-align-source"] !== "value-type") {
    const align = paragraph["fo:text-align"]
    if (align === "start" || align === "left") alignment.horizontal = "left"
    else if (align === "end" || align === "right") alignment.horizontal = "right"
    else if (align === "center" || align === "justify") alignment.horizontal = align
  }
  const vertical = cell["style:vertical-align"]
  if (vertical === "top" || vertical === "bottom") alignment.vertical = vertical
  else if (vertical === "middle") alignment.vertical = "center"
  if (cell["fo:wrap-option"] === "wrap") alignment.wrapText = true
  if (cell["style:shrink-to-fit"] === "true") alignment.shrinkToFit = true
  const rotation = textRotation(cell)
  if (rotation) alignment.textRotation = rotation
  const margin = pointsFromLength(paragraph["fo:margin-left"]) ?? 0
  const indent = Math.min(250, Math.round(margin / INDENT_POINTS))
  if (indent > 0) alignment.indent = indent
  const mode = paragraph["style:writing-mode"]
  if (mode === "lr-tb") alignment.readingOrder = "ltr"
  else if (mode === "rl-tb") alignment.readingOrder = "rtl"
  if (Object.keys(alignment).length) style.alignment = alignment
  const protection = cellProtection(cell["style:cell-protect"])
  if (protection) style.protection = protection

  const numFmt = numberFormats.get(dataStyle!)
  if (numFmt) style.numFmt = numFmt
  return style
}

/**
 * Every named table-cell style, with its parent chain applied. Automatic
 * styles in content.xml win over common styles of the same name, but a
 * parent is always a common style (ODF 1.3 §19.510).
 */
export interface ParsedStyles {
  cells: Map<string, CellStyle>
  /** The text properties of a span, over those of the spans around it. */
  span: (outer: Attrs | undefined, name: string | undefined) => Attrs | undefined
  /** A run's font as XLSX holds it: complete, the cell's with the span's over it. */
  runFont: (base: FontStyle | undefined, attrs: Attrs) => FontStyle
}

export function parseCellStyles(doc: XmlElement, stylesDoc: XmlElement | undefined): ParsedStyles {
  const faces = new Map<string, string>()
  for (const root of [stylesDoc, doc]) {
    for (const face of elements(root && findChild(root, "font-face-decls"))) {
      const family = face.attrs["svg:font-family"]
      if (family) faces.set(face.attrs["style:name"]!, family)
    }
  }

  const common = elements(stylesDoc && findChild(stylesDoc, "styles"))
  const automatic = elements(findChild(doc, "automatic-styles"))
  const numberFormats = parseDataStyles(common.concat(automatic))
  const inFamily = (list: XmlElement[], family: string) => {
    const out = new Map<string, XmlElement>()
    for (const el of list) {
      const name = el.attrs["style:name"]
      if (name && el.local === "style" && el.attrs["style:family"] === family) {
        out.set(name, el)
      }
    }
    return out
  }
  const resolve = (family: string): Map<string, Resolved> => {
    const parents = inFamily(common, family)
    const named = new Map([...parents, ...inFamily(automatic, family)])
    // Iterative, so a hostile chain cannot exhaust the stack, and each
    // element is folded once. A cycle ends where it closes.
    const resolved = new Map<XmlElement, Resolved>()
    const out = new Map<string, Resolved>()
    for (const [name, el] of named) {
      const chain = new Set<XmlElement>()
      let at: XmlElement | undefined = el
      while (at && !resolved.has(at) && !chain.has(at)) {
        chain.add(at)
        const parent: string | undefined = at.attrs["style:parent-style-name"]
        at = parent === undefined ? undefined : (parents.get(parent) ?? named.get(parent))
      }
      let value = at && resolved.get(at)
      for (const link of [...chain].reverse()) {
        resolved.set(link, (value = inheritStyle(value, link)))
      }
      out.set(name, resolved.get(el)!)
    }
    return out
  }

  const cells = new Map<string, CellStyle>()
  for (const [name, value] of resolve("table-cell")) {
    cells.set(name, toCellStyle(value, faces, numberFormats))
  }
  let spans: Map<string, Resolved> | undefined
  return {
    cells,
    span(outer, name) {
      const own = name === undefined ? undefined : (spans ??= resolve("text")).get(name)?.text
      if (!own || !Object.keys(own).length) return outer
      const attrs = { ...outer, ...own }
      // A percentage is relative to the size around it, which stays.
      if (own["fo:font-size"]?.endsWith("%")) {
        delete attrs["fo:font-size"]
        Object.assign(attrs, outer?.["fo:font-size"] && { "fo:font-size": outer["fo:font-size"] })
      }
      return attrs
    },
    runFont(base, attrs) {
      const font: FontStyle = base ? cloneFont(base) : {}
      // A span can switch off what the cell switches on.
      if (attrs["fo:font-weight"]) delete font.bold
      if (attrs["fo:font-style"]) delete font.italic
      if (attrs["style:text-underline-style"]) delete font.underline
      if (attrs["style:text-line-through-style"]) delete font.strikethrough
      if (attrs["style:text-position"]) delete font.vertAlign
      return Object.assign(font, toFont(attrs, faces))
    },
  }
}

// ── Columns, rows and tables ────────────────────────────────────────

export interface LayoutStyle {
  /** Column width in characters */
  width?: number
  /** Row height in points, only when the file fixes it */
  height?: number
  /** A column or row that starts a printed page */
  breakBefore?: boolean
  /** A table laid out from the right */
  rightToLeft?: boolean
  /** A table that is not displayed */
  hidden?: boolean
  tabColor?: Color
}

export type LayoutFamily = "table-column" | "table-row" | "table"

/** Keyed by family and name: style names are only unique within a family. */
export type LayoutStyles = Map<string, LayoutStyle>

export function layoutOf(
  layouts: LayoutStyles,
  family: LayoutFamily,
  el: XmlElement,
): LayoutStyle | undefined {
  return layouts.get(`${family}/${el.attrs["table:style-name"]}`)
}

const breakBefore = (attrs: Attrs | undefined) =>
  attrs?.["fo:break-before"] === "page" ? { breakBefore: true } : {}

function toLayout(family: string, el: XmlElement): LayoutStyle | undefined {
  if (family === "table-column") {
    const attrs = findChild(el, "table-column-properties")?.attrs
    const width = charsFromLength(attrs?.["style:column-width"])
    return { width, ...breakBefore(attrs) }
  }
  if (family === "table-row") {
    const attrs = findChild(el, "table-row-properties")?.attrs
    // An optimal height follows the content; Calc states one on every row.
    if (attrs?.["style:use-optimal-row-height"] === "true") return breakBefore(attrs)
    return { height: pointsFromLength(attrs?.["style:row-height"]), ...breakBefore(attrs) }
  }
  if (family === "table") {
    const attrs = findChild(el, "table-properties")?.attrs
    const tab = attrs?.["table:tab-color"] ?? attrs?.["tableooo:tab-color"]
    return {
      hidden: attrs?.["table:display"] === "false",
      ...(attrs?.["style:writing-mode"] === "rl-tb" && { rightToLeft: true }),
      ...(tab && /^#[0-9a-fA-F]{6}$/.test(tab) && { tabColor: color(tab) }),
    }
  }
}

/** Adds the layout styles of one block of `doc`; names already present win. */
export function parseLayoutStyles(
  doc: XmlElement,
  block: "automatic-styles" | "styles",
  out: LayoutStyles = new Map(),
): LayoutStyles {
  for (const el of elements(findChild(doc, block))) {
    const name = el.attrs["style:name"]
    const family = el.attrs["style:family"]!
    if (!name || el.local !== "style" || out.has(`${family}/${name}`)) continue
    const layout = toLayout(family, el)
    if (layout) out.set(`${family}/${name}`, layout)
  }
  return out
}

export function isHidden(el: XmlElement): boolean {
  const visibility = el.attrs["table:visibility"]
  return visibility === "collapse" || visibility === "filter"
}

/** Where `tableColumns` stands among the column groups. */
export interface ColumnOutline {
  level: number
  /** A collapsed group ended since this was last cleared. */
  closed: boolean
}

/** Columns in grid order, through the header and outline wrappers. */
export function* tableColumns(
  table: XmlElement,
  outline: ColumnOutline = { level: 0, closed: false },
): Generator<XmlElement> {
  const stack = [{ el: table, children: table.children.values() }]
  while (stack.length) {
    const { el, children } = stack[stack.length - 1]!
    const { value, done } = children.next()
    if (done) {
      stack.pop()
      if (el.local === "table-column-group") {
        outline.level--
        outline.closed ||= el.attrs["table:display"] === "false"
      }
    } else if (typeof value !== "string") {
      const tag = value.local
      if (tag === "table-column") yield value
      else if (
        tag === "table-header-columns" ||
        tag === "table-columns" ||
        tag === "table-column-group"
      ) {
        if (tag === "table-column-group") outline.level++
        stack.push({ el: value, children: value.children.values() })
      }
    }
  }
}

function* columnRuns(table: XmlElement, outline?: ColumnOutline) {
  let start = 0
  for (const column of tableColumns(table, outline)) {
    const repeat = Math.ceil(Number(column.attrs["table:number-columns-repeated"])) || 1
    const end = Math.min(MAX_COL_INDEX + 1, start + Math.max(repeat, 1))
    yield { column, start, end }
    start = end
    if (start > MAX_COL_INDEX) break
  }
}

// Keep only resolved defaults. A repeated cell may span columns with
// different styles, so resolve its fallback by destination column.
export function readColumnDefaultStyles(
  table: XmlElement,
  styles: Map<string, CellStyle>,
): CellStyle[] {
  const out: CellStyle[] = []
  for (const { column, start, end } of columnRuns(table)) {
    const style = styles.get(column.attrs["table:default-cell-style-name"]!)
    if (style) for (let i = start; i < end; i++) out[i] = style
  }
  return out
}

// Spreadsheet applications pad the grid to its last column, 1024 in older
// ones. A visible run reaching that far says nothing about the empty part.
const PADDED_GRID_COLUMNS = 1024

/**
 * `columns` and `rowDefs` entries a workbook may still get beyond its data.
 * Shared by all sheets, so that many small repeats cannot multiply it.
 */
export interface LayoutBudget {
  columns: number
  rows: number
}

export const layoutBudget = (): LayoutBudget => ({ columns: 65_536, rows: 65_536 })

export function readColumns(
  table: XmlElement,
  layouts: LayoutStyles,
  dataWidth: number,
  budget: LayoutBudget,
  styles?: Map<string, CellStyle>,
): { columns: Sheet["columns"]; colBreaks: number[]; defaultColWidth?: number } {
  const out: NonNullable<Sheet["columns"]> = []
  const colBreaks: number[] = []
  const outline: ColumnOutline = { level: 0, closed: false }
  const set = (i: number, column: ColumnDef) => {
    const extra = i + 1 - Math.max(dataWidth, out.length)
    if (extra > budget.columns) return false
    if (extra > 0) budget.columns -= extra
    while (out.length < i) out.push({})
    out[i] = { ...out[i], ...column }
    return true
  }
  // The run that ends the grid says how wide the rest of it is.
  let tail: XmlElement | undefined
  let end = 0
  for (const run of columnRuns(table)) {
    end = run.end
    tail = run.column
  }
  const rest = end >= PADDED_GRID_COLUMNS && tail && !isHidden(tail)
  const defaultColWidth = rest ? layoutOf(layouts, "table-column", tail!)?.width : undefined
  end = 0
  for (const run of columnRuns(table, outline)) {
    const { column, start } = run
    end = run.end
    const layout = layoutOf(layouts, "table-column", column)
    const width = layout?.width
    const hidden = isHidden(column)
    const name = column.attrs["table:default-cell-style-name"]
    const style = name === undefined || name === "Default" ? undefined : styles?.get(name)
    const level = Math.min(outline.level, MAX_OUTLINE)
    if (layout?.breakBefore) addBreaks(colBreaks, start, end)
    // The summary column follows its group, which is where Excel marks it.
    const collapsed = outline.closed
    outline.closed = false
    if (collapsed) set(start, { collapsed })
    if (width === undefined && !hidden && !level && !style) continue
    const last = !hidden && !level && end >= PADDED_GRID_COLUMNS ? Math.min(end, dataWidth) : end
    const own = {
      ...(width !== undefined && { width }),
      ...(hidden && { hidden }),
      ...(level && { outlineLevel: level }),
      ...(style && { style }),
    }
    for (let i = start; i < last; i++) if (!set(i, own)) break
  }
  if (outline.closed && end <= MAX_COL_INDEX) set(end, { collapsed: true })
  return { columns: out.length ? out : undefined, colBreaks, defaultColWidth }
}

export interface RowRun {
  start: number
  count: number
  height?: number
  hidden?: boolean
  level?: number
  style?: CellStyle
}

export function toRowDefs(
  runs: RowRun[],
  rowCount: number,
  maxRows: number,
  budget: LayoutBudget,
): Sheet["rowDefs"] {
  const out: NonNullable<Sheet["rowDefs"]> = new Map()
  const limit = Math.min(maxRows, MAX_ROW_INDEX + 1)
  for (const { start, count, height, hidden, level, style } of runs) {
    for (let row = start; row < Math.min(start + count, limit); row++) {
      if (row >= rowCount) {
        if (!budget.rows) break
        budget.rows--
      }
      out.set(row, {
        ...(height !== undefined && { height }),
        ...(hidden && { hidden }),
        ...(level && { outlineLevel: level }),
        ...(style && { style }),
      })
    }
  }
  return out.size ? out : undefined
}

// ── Data-style (number format) parsing ──────────────────────────────

/**
 * Parse `<number:number-style>`, `<number:percentage-style>`,
 * `<number:date-style>`, `<number:time-style>`, and
 * `<number:currency-style>` elements into Excel-compatible format codes.
 */
function parseDataStyles(definitions: XmlElement[]): Map<string, string> {
  const out = new Map<string, string>()
  /** style name → the sections it maps to, by `<style:map>` condition */
  const mapped = new Map<string, XmlElement[]>()

  for (const child of definitions) {
    const local = child.local
    const name = child.attrs["style:name"]
    if (!name) continue

    if (!/^(number|percentage|currency|date|text|time)-style$/.test(local)) continue
    const code = serializeDataStyleChildren(child)
    if (!code) continue
    out.set(name, code)

    const maps = elements(child).filter((el) => el.local === "map")
    if (maps.length) mapped.set(name, maps)
    else mapped.delete(name) // An automatic style may replace a mapped common style.
  }

  // Reassemble Excel's `positive;negative;zero` from the styles a
  // `<style:map>` chains together. The style a cell points at holds the
  // negative section, and the maps name the styles for the other two — the
  // inverse of what getOrCreateDataStyleName writes, and of what
  // LibreOffice writes.
  for (const [name, maps] of mapped) {
    let positive: string | undefined
    let zero: string | undefined
    for (const { attrs } of maps) {
      const condition = attrs["style:condition"] ?? ""
      const code = out.get(attrs["style:apply-style-name"]!)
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
