// ── Styles Parser ────────────────────────────────────────────────────
// Parses xl/styles.xml — number formats, fonts, fills, borders, cell XFs.

import type { XmlElement } from "../xml/parser"
import type {
  CellStyle,
  CellProtection,
  FontStyle,
  FillStyle,
  BorderStyle,
  AlignmentStyle,
  Color,
  BorderSide,
  BorderLineStyle,
  FillPattern,
  PatternFill,
} from "../_types"
import { parseXml } from "../xml/parser"
import { isBuiltinDateFormatId, isDateFormat } from "../_date"
import { DEFAULT_INDEXED_PALETTE } from "./indexed-palette"
import { FPB_XF_EXT_URI } from "./feature-property-bag"

// ── Types ────────────────────────────────────────────────────────────

export interface ParsedStyles {
  numFmts: Map<number, string>
  fonts: FontStyle[]
  fills: FillStyle[]
  borders: BorderStyle[]
  cellXfs: CellXf[]
  /**
   * Differential formats from `<dxfs>`, indexed by the `dxfId` that
   * conditional-formatting rules (and table styles) reference. Unlike
   * cellXfs these carry their font/fill/border inline rather than by id,
   * so each entry is already a complete {@link CellStyle}.
   */
  dxfs: CellStyle[]
}

export interface CellXf {
  numFmtId: number
  fontId: number
  fillId: number
  borderId: number
  alignment?: AlignmentStyle
  protection?: CellProtection
  applyNumberFormat?: boolean
  applyFont?: boolean
  applyFill?: boolean
  applyBorder?: boolean
  applyAlignment?: boolean
  applyProtection?: boolean
  /**
   * Excel 2024 checkbox feature: this xf carries an `<extLst>` with the
   * `{C7286773-470A-42A8-94C5-96B5CB345126}` complement extension. Cells
   * referencing this xf render as native checkboxes in Excel 365.
   */
  hasCheckboxFeature?: boolean
}

// ── Built-in Number Formats ──────────────────────────────────────────

const BUILTIN_NUM_FMTS: Record<number, string> = {
  0: "General",
  1: "0",
  2: "0.00",
  3: "#,##0",
  4: "#,##0.00",
  5: "$#,##0_);\\($#,##0\\)",
  6: "$#,##0_);[Red]\\($#,##0\\)",
  7: "$#,##0.00_);\\($#,##0.00\\)",
  8: "$#,##0.00_);[Red]\\($#,##0.00\\)",
  9: "0%",
  10: "0.00%",
  11: "0.00E+00",
  12: "# ?/?",
  13: "# ??/??",
  14: "m/d/yyyy",
  15: "d-mmm-yy",
  16: "d-mmm",
  17: "mmm-yy",
  18: "h:mm AM/PM",
  19: "h:mm:ss AM/PM",
  20: "h:mm",
  21: "h:mm:ss",
  22: "m/d/yyyy h:mm",
  37: "#,##0 ;(#,##0)",
  38: "#,##0 ;[Red](#,##0)",
  39: "#,##0.00;(#,##0.00)",
  40: "#,##0.00;[Red](#,##0.00)",
  45: "mm:ss",
  46: "[h]:mm:ss",
  47: "mmss.0",
  48: "##0.0E+0",
  49: "@",
}

// ── Parser ───────────────────────────────────────────────────────────

/**
 * Parse xl/styles.xml and extract number formats, fonts, fills, borders,
 * and cell format records (cellXfs).
 */
export function parseStyles(xml: string): ParsedStyles {
  const doc = parseXml(xml)

  const numFmts = new Map<number, string>()
  const fonts: FontStyle[] = []
  const fills: FillStyle[] = []
  const borders: BorderStyle[] = []
  const cellXfs: CellXf[] = []
  const dxfs: CellStyle[] = []

  for (const child of doc.children) {
    if (typeof child === "string") continue
    const local = child.local || child.tag

    switch (local) {
      case "numFmts":
        parseNumFmts(child, numFmts)
        break
      case "fonts":
        parseFonts(child, fonts)
        break
      case "fills":
        parseFills(child, fills)
        break
      case "borders":
        parseBorders(child, borders)
        break
      case "cellXfs":
        parseCellXfs(child, cellXfs)
        break
      case "dxfs":
        parseDxfs(child, dxfs)
        break
    }
  }

  // `<colors>` comes *after* the fonts and fills that reference it — the
  // schema puts it near the end of CT_Stylesheet — so the palette cannot
  // be applied as those are parsed. Resolving afterwards is what makes
  // the order irrelevant.
  const palette = readIndexedPalette(doc)
  for (const group of [fonts, fills, borders, dxfs]) resolveIndexed(group, palette)

  return { numFmts, fonts, fills, borders, cellXfs, dxfs }
}

// ── Indexed colours ──────────────────────────────────────────────────

/**
 * The palette this stylesheet uses: its own if it overrides one.
 *
 * §18.8.27: "When using the default indexed color palette, the values are
 * not written out, but instead are implied. When the color palette has
 * been modified from default, then the entire color palette is written
 * out." So an absent `<indexedColors>` means the defaults, not none.
 */
function readIndexedPalette(doc: XmlElement): readonly string[] {
  for (const child of doc.children) {
    if (typeof child === "string") continue
    if ((child.local || child.tag) !== "colors") continue

    for (const sub of child.children) {
      if (typeof sub === "string") continue
      if ((sub.local || sub.tag) !== "indexedColors") continue

      const entries: string[] = []
      for (const entry of sub.children) {
        if (typeof entry === "string") continue
        if ((entry.local || entry.tag) !== "rgbColor") continue
        const rgb = entry.attrs["rgb"]
        if (rgb) entries.push(rgb.length === 8 ? rgb.slice(2) : rgb)
      }
      if (entries.length > 0) return entries
    }
  }
  return DEFAULT_INDEXED_PALETTE
}

/**
 * Give every colour that named an index the RGB it stands for.
 *
 * Walks the parsed structures rather than threading a palette through
 * `parseColor`, because the palette is not known until the whole
 * stylesheet has been read. `indexed` is a field only `Color` has in this
 * model, so matching on it is safe; an existing `rgb` always wins,
 * because the file said the colour outright and the index is only the
 * legacy spelling of one.
 */
function resolveIndexed(value: unknown, palette: readonly string[]): void {
  if (value === null || typeof value !== "object") return
  if (Array.isArray(value)) {
    for (const item of value) resolveIndexed(item, palette)
    return
  }

  const record = value as Record<string, unknown>
  if (typeof record["indexed"] === "number" && typeof record["rgb"] !== "string") {
    const rgb = palette[record["indexed"] as number]
    // Indices past the palette — 64 and 65 are the system foreground and
    // background — have no colour, and inventing one would be worse than
    // leaving the caller the index it can interpret itself.
    if (rgb) record["rgb"] = rgb
  }

  for (const nested of Object.values(record)) resolveIndexed(nested, palette)
}

// ── Number Formats ───────────────────────────────────────────────────

function parseNumFmts(el: XmlElement, numFmts: Map<number, string>): void {
  for (const child of el.children) {
    if (typeof child === "string") continue
    const local = child.local || child.tag
    if (local === "numFmt") {
      const id = Number(child.attrs["numFmtId"])
      const code = child.attrs["formatCode"] ?? ""
      if (!Number.isNaN(id)) {
        numFmts.set(id, code)
      }
    }
  }
}

// ── Fonts ────────────────────────────────────────────────────────────

function parseFonts(el: XmlElement, fonts: FontStyle[]): void {
  for (const child of el.children) {
    if (typeof child === "string") continue
    const local = child.local || child.tag
    if (local === "font") {
      fonts.push(parseFont(child))
    }
  }
}

function parseFont(el: XmlElement): FontStyle {
  const font: FontStyle = {}

  for (const child of el.children) {
    if (typeof child === "string") continue
    const local = child.local || child.tag

    switch (local) {
      case "b":
        font.bold = child.attrs["val"] !== "0" && child.attrs["val"] !== "false"
        break
      case "i":
        font.italic = child.attrs["val"] !== "0" && child.attrs["val"] !== "false"
        break
      case "u": {
        const val = child.attrs["val"]
        if (val === "double") font.underline = "double"
        else if (val === "singleAccounting") font.underline = "singleAccounting"
        else if (val === "doubleAccounting") font.underline = "doubleAccounting"
        else font.underline = true
        break
      }
      case "strike":
        font.strikethrough = child.attrs["val"] !== "0" && child.attrs["val"] !== "false"
        break
      case "sz":
        if (child.attrs["val"]) font.size = Number(child.attrs["val"])
        break
      case "name":
        if (child.attrs["val"]) font.name = child.attrs["val"]
        break
      case "color":
        font.color = parseColor(child)
        break
      case "vertAlign":
        if (child.attrs["val"] === "superscript" || child.attrs["val"] === "subscript") {
          font.vertAlign = child.attrs["val"]
        }
        break
      case "family":
        if (child.attrs["val"]) font.family = Number(child.attrs["val"])
        break
      case "charset":
        if (child.attrs["val"]) font.charset = Number(child.attrs["val"])
        break
      case "scheme":
        if (
          child.attrs["val"] === "major" ||
          child.attrs["val"] === "minor" ||
          child.attrs["val"] === "none"
        ) {
          font.scheme = child.attrs["val"]
        }
        break
    }
  }

  return font
}

// ── Colors ───────────────────────────────────────────────────────────

function parseColor(el: XmlElement): Color {
  const color: Color = {}
  if (el.attrs["rgb"]) {
    // ARGB format — strip the alpha channel prefix (first 2 hex chars)
    const rgb = el.attrs["rgb"]
    color.rgb = rgb.length === 8 ? rgb.slice(2) : rgb
  }
  if (el.attrs["theme"]) color.theme = Number(el.attrs["theme"])
  if (el.attrs["tint"]) color.tint = Number(el.attrs["tint"])
  if (el.attrs["indexed"]) color.indexed = Number(el.attrs["indexed"])
  return color
}

// ── Fills ────────────────────────────────────────────────────────────

function parseFills(el: XmlElement, fills: FillStyle[]): void {
  for (const child of el.children) {
    if (typeof child === "string") continue
    const local = child.local || child.tag
    if (local === "fill") {
      fills.push(parseFill(child))
    }
  }
}

/**
 * `absentPattern` is what a `<patternFill>` that carries a colour but no
 * `patternType` means. In a cell fill the schema default applies: none. In
 * a dxf it is solid — that is how Excel writes every conditional-format
 * fill (`<patternFill><bgColor rgb="…"/></patternFill>`) and how Excel and
 * LibreOffice render it. Reading it as none made `saveXlsx` write
 * `patternType="none"`, and the rule's fill disappeared.
 */
function parseFill(el: XmlElement, absentPattern: FillPattern = "none"): FillStyle {
  for (const child of el.children) {
    if (typeof child === "string") continue
    const local = child.local || child.tag

    if (local === "patternFill") {
      return parsePatternFill(child, absentPattern)
    }
    if (local === "gradientFill") {
      return parseGradientFill(child)
    }
  }

  // Default: none pattern fill
  return { type: "pattern", pattern: "none" }
}

function parsePatternFill(el: XmlElement, absentPattern: FillPattern): FillStyle {
  const result: PatternFill = { type: "pattern", pattern: "none" }

  for (const child of el.children) {
    if (typeof child === "string") continue
    const local = child.local || child.tag
    if (local === "fgColor") {
      result.fgColor = parseColor(child)
    } else if (local === "bgColor") {
      result.bgColor = parseColor(child)
    }
  }

  const declared = el.attrs["patternType"] as FillPattern | undefined
  result.pattern = declared ?? (result.fgColor || result.bgColor ? absentPattern : "none")
  return result
}

function parseGradientFill(el: XmlElement): FillStyle {
  const degree = el.attrs["degree"] ? Number(el.attrs["degree"]) : undefined
  const stops: Array<{ position: number; color: Color }> = []

  for (const child of el.children) {
    if (typeof child === "string") continue
    const local = child.local || child.tag
    if (local === "stop") {
      const position = Number(child.attrs["position"] ?? "0")
      for (const stopChild of child.children) {
        if (typeof stopChild === "string") continue
        const stopLocal = stopChild.local || stopChild.tag
        if (stopLocal === "color") {
          stops.push({ position, color: parseColor(stopChild) })
        }
      }
    }
  }

  return { type: "gradient", degree, stops }
}

// ── Borders ──────────────────────────────────────────────────────────

function parseBorders(el: XmlElement, borders: BorderStyle[]): void {
  for (const child of el.children) {
    if (typeof child === "string") continue
    const local = child.local || child.tag
    if (local === "border") {
      borders.push(parseBorder(child))
    }
  }
}

function parseBorder(el: XmlElement): BorderStyle {
  const border: BorderStyle = {}
  const diagonalUp = el.attrs["diagonalUp"]
  const diagonalDown = el.attrs["diagonalDown"]
  if (diagonalUp === "1" || diagonalUp === "true") border.diagonalUp = true
  if (diagonalDown === "1" || diagonalDown === "true") border.diagonalDown = true

  for (const child of el.children) {
    if (typeof child === "string") continue
    const local = child.local || child.tag
    const side = parseBorderSide(child)
    if (!side) continue

    switch (local) {
      case "left":
        border.left = side
        break
      case "right":
        border.right = side
        break
      case "top":
        border.top = side
        break
      case "bottom":
        border.bottom = side
        break
      case "diagonal":
        border.diagonal = side
        break
    }
  }

  return border
}

function parseBorderSide(el: XmlElement): BorderSide | undefined {
  const style = el.attrs["style"] as BorderLineStyle | undefined
  if (!style) return undefined

  const side: BorderSide = { style }

  for (const child of el.children) {
    if (typeof child === "string") continue
    const local = child.local || child.tag
    if (local === "color") {
      side.color = parseColor(child)
    }
  }

  return side
}

// ── Cell XFs ─────────────────────────────────────────────────────────

function parseCellXfs(el: XmlElement, cellXfs: CellXf[]): void {
  for (const child of el.children) {
    if (typeof child === "string") continue
    const local = child.local || child.tag
    if (local === "xf") {
      cellXfs.push(parseCellXf(child))
    }
  }
}

function parseCellXf(el: XmlElement): CellXf {
  const xf: CellXf = {
    numFmtId: Number(el.attrs["numFmtId"] ?? "0"),
    fontId: Number(el.attrs["fontId"] ?? "0"),
    fillId: Number(el.attrs["fillId"] ?? "0"),
    borderId: Number(el.attrs["borderId"] ?? "0"),
  }

  if (el.attrs["applyNumberFormat"] === "1" || el.attrs["applyNumberFormat"] === "true") {
    xf.applyNumberFormat = true
  }
  if (el.attrs["applyFont"] === "1" || el.attrs["applyFont"] === "true") {
    xf.applyFont = true
  }
  if (el.attrs["applyFill"] === "1" || el.attrs["applyFill"] === "true") {
    xf.applyFill = true
  }
  if (el.attrs["applyBorder"] === "1" || el.attrs["applyBorder"] === "true") {
    xf.applyBorder = true
  }
  if (el.attrs["applyAlignment"] === "1" || el.attrs["applyAlignment"] === "true") {
    xf.applyAlignment = true
  }
  if (el.attrs["applyProtection"] === "1" || el.attrs["applyProtection"] === "true") {
    xf.applyProtection = true
  }

  // Parse alignment and protection child elements
  for (const child of el.children) {
    if (typeof child === "string") continue
    const local = child.local || child.tag
    if (local === "alignment") {
      xf.alignment = parseAlignment(child)
    } else if (local === "protection") {
      xf.protection = parseProtection(child)
    } else if (local === "extLst") {
      if (extListHasCheckboxFeature(child)) {
        xf.hasCheckboxFeature = true
      }
    }
  }

  return xf
}

// ── Differential Formats (dxf) ───────────────────────────────────────

function parseDxfs(el: XmlElement, dxfs: CellStyle[]): void {
  for (const child of el.children) {
    if (typeof child === "string") continue
    const local = child.local || child.tag
    if (local === "dxf") {
      dxfs.push(parseDxf(child))
    }
  }
}

/**
 * A `<dxf>` is a *sparse* format: every child is optional and whatever it
 * omits is inherited from the cell it applies to. So each absent child
 * must stay absent on the resulting {@link CellStyle} — filling in a
 * default here would turn "leave the cell's own font alone" into "force
 * Calibri 11", which is what Excel would then render.
 */
function parseDxf(el: XmlElement): CellStyle {
  const style: CellStyle = {}

  for (const child of el.children) {
    if (typeof child === "string") continue
    const local = child.local || child.tag

    switch (local) {
      case "font":
        style.font = parseFont(child)
        break
      case "numFmt": {
        // dxf number formats carry their format string inline; the id is
        // local to the dxfs block and means nothing outside it. Fall back
        // to the builtin table only when a writer emitted the id alone.
        const formatCode = child.attrs["formatCode"]
        if (formatCode) {
          style.numFmt = formatCode
        } else {
          const id = Number(child.attrs["numFmtId"])
          const builtin = Number.isNaN(id) ? undefined : BUILTIN_NUM_FMTS[id]
          if (builtin) style.numFmt = builtin
        }
        break
      }
      case "fill":
        style.fill = parseFill(child, "solid")
        break
      case "border":
        style.border = parseBorder(child)
        break
      case "alignment":
        style.alignment = parseAlignment(child)
        break
    }
  }

  return style
}

function extListHasCheckboxFeature(el: XmlElement): boolean {
  for (const child of el.children) {
    if (typeof child === "string") continue
    const local = child.local || child.tag
    if (local !== "ext") continue
    if (child.attrs["uri"] === FPB_XF_EXT_URI) return true
  }
  return false
}

function parseProtection(el: XmlElement): CellProtection {
  const prot: CellProtection = {}

  const locked = el.attrs["locked"]
  if (locked !== undefined) {
    prot.locked = locked === "1" || locked === "true"
  }

  const hidden = el.attrs["hidden"]
  if (hidden !== undefined) {
    prot.hidden = hidden === "1" || hidden === "true"
  }

  return prot
}

function parseAlignment(el: XmlElement): AlignmentStyle {
  const align: AlignmentStyle = {}

  if (el.attrs["horizontal"]) {
    align.horizontal = el.attrs["horizontal"] as AlignmentStyle["horizontal"]
  }
  if (el.attrs["vertical"]) {
    align.vertical = el.attrs["vertical"] as AlignmentStyle["vertical"]
  }
  if (el.attrs["wrapText"] === "1" || el.attrs["wrapText"] === "true") {
    align.wrapText = true
  }
  if (el.attrs["shrinkToFit"] === "1" || el.attrs["shrinkToFit"] === "true") {
    align.shrinkToFit = true
  }
  if (el.attrs["textRotation"]) {
    align.textRotation = Number(el.attrs["textRotation"])
  }
  if (el.attrs["indent"]) {
    align.indent = Number(el.attrs["indent"])
  }
  if (el.attrs["readingOrder"]) {
    const ro = Number(el.attrs["readingOrder"])
    if (ro === 1) align.readingOrder = "ltr"
    else if (ro === 2) align.readingOrder = "rtl"
    else align.readingOrder = "context"
  }

  return align
}

// ── Style Resolution ─────────────────────────────────────────────────

/**
 * Resolve a cell style index (the `s` attribute on a cell) to a full CellStyle.
 * Returns an object only containing applied style properties.
 */
export function resolveStyle(styles: ParsedStyles, styleIndex: number): CellStyle {
  const xf = styles.cellXfs[styleIndex]
  if (!xf) return {}

  const result: CellStyle = {}

  // Number format
  if (xf.numFmtId !== 0) {
    const fmt = styles.numFmts.get(xf.numFmtId) ?? BUILTIN_NUM_FMTS[xf.numFmtId]
    if (fmt) {
      result.numFmt = fmt
    }
  }

  // Font / fill / border / alignment / protection.
  //
  // Shared, not copied: `styles.fonts[n]` is one object, referenced by
  // every cell whose xf indexes it. Copying per cell nearly doubles peak
  // memory on a styled read — measured at 407 MB against 787 MB over
  // 720,000 styled cells — for a guarantee most callers never need, since
  // a resolved style is normally read and not written through.
  //
  // The contract is therefore: what you get back is shared. Mutate a copy
  // (`cloneCellStyle`, exported) if you intend to edit one cell's format.
  if (xf.fontId < styles.fonts.length && xf.fontId !== 0) {
    result.font = styles.fonts[xf.fontId]
  }

  // Fill — skip index 0 (none). Index 1 is the mandatory gray125 entry that
  // every styles.xml declares, so it is only surfaced when the xf applies
  // it; otherwise a cell that really uses gray125 reads back unfilled (#643).
  if (xf.fillId < styles.fills.length && (xf.fillId > 1 || (xf.fillId === 1 && xf.applyFill))) {
    result.fill = styles.fills[xf.fillId]
  }

  // Border
  if (xf.borderId < styles.borders.length && xf.borderId !== 0) {
    result.border = styles.borders[xf.borderId]
  }

  // Alignment
  if (xf.alignment) {
    result.alignment = xf.alignment
  }

  // Protection
  if (xf.protection) {
    result.protection = xf.protection
  }

  return result
}

/**
 * Check if a style index represents a date format.
 * Uses both built-in format ID checks and custom numFmt string analysis.
 */
export function isDateStyle(styles: ParsedStyles, styleIndex: number): boolean {
  const xf = styles.cellXfs[styleIndex]
  if (!xf) return false

  const numFmtId = xf.numFmtId

  // A workbook may redefine a built-in id (ECMA-376 §18.8.30), and
  // resolveStyle already honours that — `numFmts.get(id) ?? BUILTIN[id]`.
  // Consulting the built-in id table first disagreed with it: a file redefining
  // id 14 as "#,##0" resolved to a numeric format *and* reported as a
  // date, so the reader converted the serial to a Date and then formatted
  // it numerically. The reverse — id 3 redefined as "yyyy-mm-dd" — was
  // missed entirely. Same precedence in both functions.
  const customFmt = styles.numFmts.get(numFmtId)
  if (customFmt) {
    return isDateFormat(customFmt)
  }

  // Built-in date format IDs, several of which are locale-dependent and
  // carry no format string to inspect.
  if (isBuiltinDateFormatId(numFmtId)) {
    return true
  }

  // Check built-in format string
  const builtinFmt = BUILTIN_NUM_FMTS[numFmtId]
  if (builtinFmt) {
    return isDateFormat(builtinFmt)
  }

  return false
}
