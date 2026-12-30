// ── Styles XML Writer ────────────────────────────────────────────────
// Generates xl/styles.xml for an XLSX package.

import type {
  AlignmentStyle,
  BorderSide,
  BorderStyle,
  CellProtection,
  CellStyle,
  Color,
  FillStyle,
  FontStyle,
} from "../_types"
import { xmlDocument, xmlElement, xmlSelfClose } from "../xml/writer"
import { cloneBorder, cloneFill, cloneFont } from "../_style"
import { KEPT_XF, type Kept } from "../_kept"
import { FPB_NS, FPB_XF_EXT_URI } from "./feature-property-bag"

const NS_SPREADSHEET = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

// ── Serialization Helpers ──────────────────────────────────────────

function serializeColor(tagName: string, color: Color): string {
  const attrs: Record<string, string | number> = {}
  if (color.rgb !== undefined) {
    // Excel expects ARGB (8 hex chars). If user provides RGB (6), prefix with FF (opaque).
    attrs["rgb"] = color.rgb.length === 6 ? `FF${color.rgb}` : color.rgb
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
  return xmlSelfClose(tagName, attrs)
}

function serializeFont(font: FontStyle): string {
  // ECMA-376 requires this element order:
  // b, i, u, strike, condense, extend, outline, shadow, charset, family, scheme, color, sz, name, vertAlign
  const children: string[] = []

  if (font.bold) children.push(xmlSelfClose("b"))
  if (font.italic) children.push(xmlSelfClose("i"))

  if (font.underline !== undefined && font.underline !== false) {
    if (font.underline === true || font.underline === "single") {
      children.push(xmlSelfClose("u"))
    } else {
      children.push(xmlSelfClose("u", { val: font.underline }))
    }
  }

  if (font.strikethrough) children.push(xmlSelfClose("strike"))

  // condense, extend, outline, shadow — not currently modeled

  if (font.charset !== undefined) {
    children.push(xmlSelfClose("charset", { val: font.charset }))
  }

  if (font.family !== undefined) {
    children.push(xmlSelfClose("family", { val: font.family }))
  }

  if (font.scheme) {
    children.push(xmlSelfClose("scheme", { val: font.scheme }))
  }

  if (font.color) {
    children.push(serializeColor("color", font.color))
  }

  if (font.size !== undefined) {
    children.push(xmlSelfClose("sz", { val: font.size }))
  }

  if (font.name) {
    children.push(xmlSelfClose("name", { val: font.name }))
  }

  if (font.vertAlign) {
    children.push(xmlSelfClose("vertAlign", { val: font.vertAlign }))
  }

  return xmlElement("font", undefined, children)
}

function serializeFill(fill: FillStyle): string {
  if (fill.type === "pattern") {
    const children: string[] = []

    if (fill.fgColor) {
      children.push(serializeColor("fgColor", fill.fgColor))
    }
    if (fill.bgColor) {
      children.push(serializeColor("bgColor", fill.bgColor))
    }

    const patternFill = xmlElement(
      "patternFill",
      { patternType: fill.pattern },
      children.length > 0 ? children : undefined,
    )

    return xmlElement("fill", undefined, [patternFill])
  }

  // Gradient fill
  const stops: string[] = []
  for (const stop of fill.stops) {
    stops.push(
      xmlElement("stop", { position: stop.position }, [serializeColor("color", stop.color)]),
    )
  }

  const attrs: Record<string, string | number> = {}
  if (fill.degree !== undefined) {
    attrs["degree"] = fill.degree
  }

  const gradientFill = xmlElement("gradientFill", attrs, stops)
  return xmlElement("fill", undefined, [gradientFill])
}

function serializeBorderSide(tagName: string, side?: BorderSide): string {
  if (!side) {
    return xmlSelfClose(tagName)
  }

  if (side.color) {
    return xmlElement("" + tagName, { style: side.style }, [serializeColor("color", side.color)])
  }

  return xmlSelfClose(tagName, { style: side.style })
}

function serializeBorder(border: BorderStyle): string {
  const attrs: Record<string, string | boolean> = {}
  if (border.diagonalUp) attrs["diagonalUp"] = true
  if (border.diagonalDown) attrs["diagonalDown"] = true

  const children: string[] = [
    serializeBorderSide("left", border.left),
    serializeBorderSide("right", border.right),
    serializeBorderSide("top", border.top),
    serializeBorderSide("bottom", border.bottom),
    serializeBorderSide("diagonal", border.diagonal),
  ]

  return xmlElement("border", Object.keys(attrs).length > 0 ? attrs : undefined, children)
}

// ── Key Generation (for deduplication) ─────────────────────────────

function colorKey(c?: Color): string {
  if (!c) return ""
  const parts: string[] = []
  if (c.rgb !== undefined) parts.push(`rgb:${c.rgb}`)
  if (c.theme !== undefined) parts.push(`th:${c.theme}`)
  if (c.tint !== undefined) parts.push(`tint:${c.tint}`)
  if (c.indexed !== undefined) parts.push(`idx:${c.indexed}`)
  return parts.join("|")
}

function fontKey(f: FontStyle): string {
  const parts: string[] = []
  if (f.name) parts.push(`n:${f.name}`)
  if (f.size !== undefined) parts.push(`s:${f.size}`)
  if (f.bold) parts.push("b")
  if (f.italic) parts.push("i")
  if (f.underline !== undefined && f.underline !== false) {
    parts.push(`u:${f.underline}`)
  }
  if (f.strikethrough) parts.push("st")
  if (f.color) parts.push(`c:${colorKey(f.color)}`)
  if (f.vertAlign) parts.push(`va:${f.vertAlign}`)
  if (f.family !== undefined) parts.push(`fam:${f.family}`)
  if (f.charset !== undefined) parts.push(`cs:${f.charset}`)
  if (f.scheme) parts.push(`sch:${f.scheme}`)
  return parts.join(",")
}

function fillKey(f: FillStyle): string {
  if (f.type === "pattern") {
    return `p:${f.pattern}|fg:${colorKey(f.fgColor)}|bg:${colorKey(f.bgColor)}`
  }
  return `g:${f.degree ?? ""}|${f.stops.map((s) => `${s.position}:${colorKey(s.color)}`).join(";")}`
}

function borderSideKey(side?: BorderSide): string {
  if (!side) return ""
  return `${side.style}:${colorKey(side.color)}`
}

function borderKey(b: BorderStyle): string {
  return [
    `l:${borderSideKey(b.left)}`,
    `r:${borderSideKey(b.right)}`,
    `t:${borderSideKey(b.top)}`,
    `b:${borderSideKey(b.bottom)}`,
    `d:${borderSideKey(b.diagonal)}`,
    b.diagonalUp ? "du" : "",
    b.diagonalDown ? "dd" : "",
  ].join("|")
}

// ── Styles Collector ───────────────────────────────────────────────

export interface StylesCollector {
  /** Register a cell style, return its xf index */
  addStyle(style: CellStyle): number
  /** `style` with the number format a date cell without one needs. */
  dateStyle(style: CellStyle, numFmt: string): CellStyle
  /**
   * Register a cell style and tag the resulting xf with the Excel 2024
   * checkbox feature complement. Returns the xf index. Same `style` is
   * deduped against other checkbox xfs but kept distinct from a non-checkbox
   * xf with identical visuals so the `<extLst>` is emitted on the right one.
   */
  addCheckboxStyle(style?: CellStyle): number
  /** Register a number format, return its numFmt id */
  addNumFmt(format: string): number
  /** Register a differential format (for conditional formatting), return its dxfId */
  addDxf(style: CellStyle): number
  /** True when at least one checkbox xf has been registered. */
  hasCheckboxFeature(): boolean
  /** Generate the complete styles.xml */
  toXml(): string
}

interface FontEntry {
  key: string
  font: FontStyle
}

interface FillEntry {
  key: string
  fill: FillStyle
}

interface BorderEntry {
  key: string
  border: BorderStyle
}

interface NumFmtEntry {
  id: number
  formatCode: string
}

const APPLY_FLAGS = [
  ["numFmtId", "applyNumberFormat"],
  ["fontId", "applyFont"],
  ["fillId", "applyFill"],
  ["borderId", "applyBorder"],
] as const

interface XfEntry {
  key: string
  numFmtId: number
  fontId: number
  fillId: number
  borderId: number
  alignment?: AlignmentStyle
  protection?: CellProtection
  quotePrefix?: boolean
  xfId?: number
  pivotButton?: boolean
  /** Excel 2024 checkbox feature: emit `<extLst>` with xfComplement. */
  hasCheckboxFeature?: boolean
}

export interface NamedStyles {
  /** `<cellStyleXfs>`: each entry's attributes, child XML and formatting. */
  xfs: { attrs: Record<string, string>; children: string; style: CellStyle }[]
  /** `<cellStyles>` as XML. */
  cellStyles: string
  owner: object
}

export interface StylesCollectorOptions {
  /** Alignment and protection of the cells that name no format. */
  defaultXf?: { alignment?: AlignmentStyle; protection?: CellProtection }
  /** Differential formats to keep at their positions, as XML and as parsed. */
  dxfs?: [string, CellStyle][]
  tableStyles?: string
  namedStyles?: NamedStyles
  /**
   * Reuse a cell format across cells that pass the *same* style object,
   * skipping the key rebuild. Only sound when the caller cannot mutate a
   * style between the cells that use it — true for `writeXlsx`, which is
   * handed the whole document and serialises it without yielding, and false
   * for the streaming writers, which take rows from caller code.
   *
   * Default: false.
   */
  reuseStyleIdentity?: boolean
  /**
   * Format code -> built-in id, for codes the opened file referenced by
   * that id. A style whose `numFmt` is one of these keys is written under
   * the id instead of a custom `<numFmt>`. Only `saveXlsx` passes it.
   */
  builtinNumFmtIds?: ReadonlyMap<string, number>
}

// ── Default date format ────────────────────────────────────────────

export const DEFAULT_DATE_FORMAT = "yyyy-mm-dd"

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
export const BARE_DATE_STYLE: CellStyle = Object.freeze({ numFmt: DEFAULT_DATE_FORMAT })

export function createStylesCollector(
  defaultFont?: FontStyle,
  options?: StylesCollectorOptions,
): StylesCollector {
  const reuseStyleIdentity = options?.reuseStyleIdentity ?? false
  const builtinNumFmtIds = options?.builtinNumFmtIds

  // ── Defaults ──
  // Default font (Calibri 11)
  const baseFont: FontStyle = {
    name: defaultFont?.name ?? "Calibri",
    size: defaultFont?.size ?? 11,
    ...defaultFont,
  }

  const fonts: FontEntry[] = [{ key: fontKey(baseFont), font: baseFont }]
  const fontMap = new Map<string, number>([[fonts[0].key, 0]])

  // Excel requires at least 2 fills: "none" and "gray125"
  const fills: FillEntry[] = [
    { key: "p:none|fg:|bg:", fill: { type: "pattern", pattern: "none" } },
    { key: "p:gray125|fg:|bg:", fill: { type: "pattern", pattern: "gray125" } },
  ]
  const fillMap = new Map<string, number>([
    [fills[0].key, 0],
    [fills[1].key, 1],
  ])

  // Excel requires at least 1 border (empty)
  const emptyBorder: BorderStyle = {}
  const borders: BorderEntry[] = [{ key: borderKey(emptyBorder), border: emptyBorder }]
  const borderMap = new Map<string, number>([[borders[0].key, 0]])

  // Number formats — custom start at 164
  const numFmts: NumFmtEntry[] = []
  const numFmtMap = new Map<string, number>()
  let nextNumFmtId = 164

  // Cell XFs — default xf at index 0. The key has to be spelled the way
  // `registerXf` builds one, checkbox flag included, or a style that sets
  // nothing — `{}` — never finds it and gets a second, identical xf. A
  // cell read back as explicitly unformatted (#601) relies on landing here.
  const defaultXfKey = "x:0|pb:0|nf:0|f:0|fl:0|b:0|a:|p:|q:0|cb:0"
  const xfs: XfEntry[] = [
    {
      key: defaultXfKey,
      numFmtId: 0,
      fontId: 0,
      fillId: 0,
      borderId: 0,
      alignment: options?.defaultXf?.alignment,
      protection: options?.defaultXf?.protection,
    },
  ]
  const xfMap = new Map<string, number>([[defaultXfKey, 0]])

  // The three `add*` registers below snapshot what they are handed.
  //
  // The collector keeps those objects until `toXml()` runs, so a caller that
  // mutates one after use would retroactively change formatting already
  // assigned to earlier cells — and leave the stored dedup key disagreeing
  // with the value serialised under it (#437). The copy is the same walk
  // `cloneSheet` and `cloneCellStyle` use (src/_style.ts).
  //
  // Only reached when a format is registered for the first time, so this
  // costs one copy per distinct format, not per cell.

  function addFont(font: FontStyle): number {
    const key = fontKey(font)
    const existing = fontMap.get(key)
    if (existing !== undefined) return existing

    const id = fonts.length
    fonts.push({ key, font: cloneFont(font) })
    fontMap.set(key, id)
    return id
  }

  // A cell format's `fontId` picks one complete `<font>`; it does not layer
  // on fonts[0]. So a font that gave only part of itself — `{ bold: true }`
  // — was written without a face or size, and Excel and LibreOffice drew it
  // in their own default rather than the workbook's (#594). It takes `name`
  // and `size` from the base font here, which is what `defaultFont` promises.
  //
  // `family`, `charset` and `scheme` describe the base's typeface, so they
  // come along only with its name: `scheme="minor"` on a font that names
  // Georgia would have Excel draw the theme font instead. Colour and the
  // other parts stay as the cell gave them.
  //
  // Cell formats only. A differential format (`addDxf`) keeps exactly what
  // it says, because there a missing part means "keep the cell's own".
  //
  // This runs once per cell where there is no identity cache, so a font that
  // already names both is passed through without a copy.
  function inheritBaseFont(font: FontStyle): FontStyle {
    if (font.name && font.size !== undefined) return font
    const merged: FontStyle = { ...font }
    if (merged.size === undefined) merged.size = baseFont.size
    if (!merged.name) {
      merged.name = baseFont.name
      if (merged.family === undefined && baseFont.family !== undefined) {
        merged.family = baseFont.family
      }
      if (merged.charset === undefined && baseFont.charset !== undefined) {
        merged.charset = baseFont.charset
      }
      if (merged.scheme === undefined && baseFont.scheme !== undefined) {
        merged.scheme = baseFont.scheme
      }
    }
    return merged
  }

  function addFill(fill: FillStyle): number {
    const key = fillKey(fill)
    const existing = fillMap.get(key)
    if (existing !== undefined) return existing

    const id = fills.length
    fills.push({ key, fill: cloneFill(fill) })
    fillMap.set(key, id)
    return id
  }

  function addBorder(border: BorderStyle): number {
    const key = borderKey(border)
    const existing = borderMap.get(key)
    if (existing !== undefined) return existing

    const id = borders.length
    borders.push({ key, border: cloneBorder(border) })
    borderMap.set(key, id)
    return id
  }

  function addNumFmt(format: string): number {
    const existing = numFmtMap.get(format)
    if (existing !== undefined) return existing

    const id = nextNumFmtId++
    numFmts.push({ id, formatCode: format })
    numFmtMap.set(format, id)
    return id
  }

  // Named styles keep their positions, so a kept xfId still points at the same one.
  const styleXfs = (options?.namedStyles?.xfs ?? []).map(({ attrs, children, style }) => {
    const numFmtId = Number(attrs.numFmtId ?? 0)
    const ids = {
      numFmtId: style.numFmt ? addNumFmt(style.numFmt) : numFmtId,
      fontId: style.font ? addFont(inheritBaseFont(style.font)) : 0,
      fillId: style.fill ? addFill(style.fill) : Number(attrs.fillId ?? 0) === 1 ? 1 : 0,
      borderId: style.border ? addBorder(style.border) : 0,
    }
    return { ...ids, attrs: { ...attrs, ...ids }, children }
  })
  const styleXfXml = styleXfs.map(({ attrs, children }) =>
    children ? xmlElement("xf", attrs, children) : xmlSelfClose("xf", attrs),
  )

  function alignmentKey(a?: AlignmentStyle): string {
    if (!a) return ""
    const parts: string[] = []
    if (a.horizontal) parts.push(`h:${a.horizontal}`)
    if (a.vertical) parts.push(`v:${a.vertical}`)
    if (a.wrapText) parts.push("w")
    if (a.shrinkToFit) parts.push("sf")
    if (a.textRotation !== undefined) parts.push(`r:${a.textRotation}`)
    if (a.indent !== undefined) parts.push(`i:${a.indent}`)
    if (a.readingOrder) parts.push(`ro:${a.readingOrder}`)
    return parts.join(",")
  }

  function protectionKey(p?: CellProtection): string {
    if (!p) return ""
    const parts: string[] = []
    if (p.locked !== undefined) parts.push(`l:${p.locked}`)
    if (p.hidden !== undefined) parts.push(`h:${p.hidden}`)
    return parts.join(",")
  }

  // ── Differential Formats (dxf) ──
  const dxfs: (CellStyle | string)[] = []
  const dxfMap = new Map<string, number>()

  function dxfKey(style: CellStyle): string {
    const parts: string[] = []
    if (style.font) parts.push(`f:${fontKey(style.font)}`)
    if (style.fill) parts.push(`fl:${fillKey(style.fill)}`)
    if (style.border) parts.push(`b:${borderKey(style.border)}`)
    if (style.numFmt) parts.push(`nf:${style.numFmt}`)
    if (style.alignment) parts.push(`a:${alignmentKey(style.alignment)}`)
    return parts.join("|")
  }

  for (const [xml, style] of options?.dxfs ?? []) {
    dxfMap.set(dxfKey(style), dxfs.length)
    dxfs.push(xml)
  }

  function addDxf(style: CellStyle): number {
    const key = dxfKey(style)
    const existing = dxfMap.get(key)
    if (existing !== undefined) return existing

    const id = dxfs.length
    dxfs.push(style)
    dxfMap.set(key, id)
    return id
  }

  const dateStyles = reuseStyleIdentity ? new WeakMap<CellStyle, CellStyle>() : undefined

  function dateStyle(style: CellStyle, numFmt: string): CellStyle {
    let derived = dateStyles?.get(style)
    if (!derived) {
      derived = { ...style, numFmt }
      dateStyles?.set(style, derived)
    }
    return derived
  }

  let bareDateXf: number | undefined

  function addStyle(style: CellStyle): number {
    // Frozen and ours, so unlike a caller's style it is safe to cache by identity.
    if (style === BARE_DATE_STYLE) return (bareDateXf ??= registerXf(style, false))
    return registerXf(style, false)
  }

  function addCheckboxStyle(style?: CellStyle): number {
    return registerXf(style ?? {}, true)
  }

  // One style object is typically shared by a whole column, or by the whole
  // sheet. Keying it by identity skips rebuilding the font/fill/border keys —
  // each of which serialises part of the style into a string — once per cell.
  //
  // Off by default, because it is only sound when the caller cannot mutate a
  // style between the cells that use it. `writeXlsx` gets the whole document
  // up front and serialises it without yielding, so nothing of the caller's
  // runs in between; the streaming writers take rows from caller code and do
  // not enable it. See `reuseStyleIdentity`.
  const xfByStyleIdentity = reuseStyleIdentity ? new WeakMap<CellStyle, number>() : undefined

  function registerXf(style: CellStyle, checkbox: boolean): number {
    if (xfByStyleIdentity && !checkbox) {
      const cached = xfByStyleIdentity.get(style)
      if (cached !== undefined) return cached
    }

    const fontId = style.font ? addFont(inheritBaseFont(style.font)) : 0
    const fillId = style.fill ? addFill(style.fill) : 0
    const borderId = style.border ? addBorder(style.border) : 0
    const numFmtId = style.numFmt
      ? (builtinNumFmtIds?.get(style.numFmt) ?? addNumFmt(style.numFmt))
      : 0

    const kept = (style as Kept<CellStyle>)[KEPT_XF]
    const known = kept && kept.owner === options?.namedStyles?.owner
    const xfId = known && kept.xfId < styleXfs.length ? kept.xfId : 0
    const pivotButton = kept?.pivotButton

    const key = [
      `x:${xfId}`,
      pivotButton ? "pb:1" : "pb:0",
      `nf:${numFmtId}`,
      `f:${fontId}`,
      `fl:${fillId}`,
      `b:${borderId}`,
      `a:${alignmentKey(style.alignment)}`,
      `p:${protectionKey(style.protection)}`,
      style.quotePrefix ? "q:1" : "q:0",
      checkbox ? "cb:1" : "cb:0",
    ].join("|")

    const existing = xfMap.get(key)
    if (existing !== undefined) {
      if (xfByStyleIdentity && !checkbox) xfByStyleIdentity.set(style, existing)
      return existing
    }

    const id = xfs.length
    xfs.push({
      key,
      numFmtId,
      fontId,
      fillId,
      borderId,
      alignment: style.alignment ? { ...style.alignment } : undefined,
      protection: style.protection ? { ...style.protection } : undefined,
      quotePrefix: style.quotePrefix,
      xfId,
      pivotButton,
      hasCheckboxFeature: checkbox || undefined,
    })
    xfMap.set(key, id)
    if (xfByStyleIdentity && !checkbox) xfByStyleIdentity.set(style, id)
    return id
  }

  function hasCheckboxFeature(): boolean {
    for (const xf of xfs) if (xf.hasCheckboxFeature) return true
    return false
  }

  function serializeAlignment(a: AlignmentStyle): string {
    const attrs: Record<string, string | number | boolean> = {}
    if (a.horizontal) attrs["horizontal"] = a.horizontal
    if (a.vertical) attrs["vertical"] = a.vertical
    if (a.wrapText) attrs["wrapText"] = true
    if (a.shrinkToFit) attrs["shrinkToFit"] = true
    if (a.textRotation !== undefined) attrs["textRotation"] = a.textRotation
    if (a.indent !== undefined) attrs["indent"] = a.indent
    if (a.readingOrder) {
      const roMap = { ltr: 1, rtl: 2, context: 0 } as const
      attrs["readingOrder"] = roMap[a.readingOrder]
    }
    return xmlSelfClose("alignment", attrs)
  }

  function serializeProtection(p: CellProtection): string {
    const attrs: Record<string, string | number> = {}
    if (p.locked !== undefined) attrs["locked"] = p.locked ? 1 : 0
    if (p.hidden !== undefined) attrs["hidden"] = p.hidden ? 1 : 0
    return xmlSelfClose("protection", attrs)
  }

  function toXml(): string {
    const parts: string[] = []

    // numFmts
    if (numFmts.length > 0) {
      const fmtChildren = numFmts.map((nf) =>
        xmlSelfClose("numFmt", {
          numFmtId: nf.id,
          formatCode: nf.formatCode,
        }),
      )
      parts.push(xmlElement("numFmts", { count: numFmts.length }, fmtChildren))
    }

    // fonts
    const fontChildren = fonts.map((f) => serializeFont(f.font))
    parts.push(xmlElement("fonts", { count: fonts.length }, fontChildren))

    // fills
    const fillChildren = fills.map((f) => serializeFill(f.fill))
    parts.push(xmlElement("fills", { count: fills.length }, fillChildren))

    // borders
    const borderChildren = borders.map((b) => serializeBorder(b.border))
    parts.push(xmlElement("borders", { count: borders.length }, borderChildren))

    parts.push(
      xmlElement(
        "cellStyleXfs",
        { count: styleXfXml.length || 1 },
        styleXfXml.length
          ? styleXfXml
          : [xmlSelfClose("xf", { numFmtId: 0, fontId: 0, fillId: 0, borderId: 0 })],
      ),
    )

    // cellXfs
    const xfChildren = xfs.map((xf) => {
      const attrs: Record<string, string | number | boolean> = {
        numFmtId: xf.numFmtId,
        fontId: xf.fontId,
        fillId: xf.fillId,
        borderId: xf.borderId,
        xfId: xf.xfId ?? 0,
      }

      if (xf.quotePrefix) attrs["quotePrefix"] = true
      if (xf.pivotButton) attrs["pivotButton"] = true
      // Without the flag, LibreOffice takes a facet from the named style instead.
      const parent = styleXfs[xf.xfId ?? 0]
      for (const [id, flag] of APPLY_FLAGS) {
        if (xf.xfId) attrs[flag] = xf[id] !== parent[id]
        else if (xf[id] !== 0) attrs[flag] = true
      }

      const hasAlignment = xf.alignment !== undefined
      const hasProtection = xf.protection !== undefined
      const hasCheckbox = xf.hasCheckboxFeature === true

      if (hasAlignment) attrs["applyAlignment"] = true
      if (hasProtection) attrs["applyProtection"] = true

      if (hasAlignment || hasProtection || hasCheckbox) {
        const innerChildren: string[] = []
        if (hasAlignment) innerChildren.push(serializeAlignment(xf.alignment!))
        if (hasProtection) innerChildren.push(serializeProtection(xf.protection!))
        if (hasCheckbox) {
          innerChildren.push(
            xmlElement(
              "extLst",
              undefined,
              xmlElement(
                "ext",
                {
                  uri: FPB_XF_EXT_URI,
                  "xmlns:xfpb": FPB_NS,
                },
                xmlSelfClose("xfpb:xfComplement", { i: "0" }),
              ),
            ),
          )
        }
        return xmlElement("xf", attrs, innerChildren)
      }

      return xmlSelfClose("xf", attrs)
    })
    parts.push(xmlElement("cellXfs", { count: xfs.length }, xfChildren))

    // cellStyles — required by OOXML validators
    parts.push(
      options?.namedStyles?.cellStyles ??
        xmlElement("cellStyles", { count: 1 }, [
          xmlSelfClose("cellStyle", { name: "Normal", xfId: 0, builtinId: 0 }),
        ]),
    )

    // dxfs (differential formatting for conditional formatting) — always emit
    if (dxfs.length > 0) {
      const dxfChildren = dxfs.map((style) => {
        if (typeof style === "string") return style
        const children: string[] = []
        if (style.font) children.push(serializeFont(style.font))
        if (style.numFmt) {
          const numFmtId = addNumFmt(style.numFmt)
          children.push(
            xmlSelfClose("numFmt", {
              numFmtId,
              formatCode: style.numFmt,
            }),
          )
        }
        if (style.fill) children.push(serializeFill(style.fill))
        if (style.border) children.push(serializeBorder(style.border))
        if (style.alignment) children.push(serializeAlignment(style.alignment))
        return xmlElement("dxf", undefined, children)
      })
      parts.push(xmlElement("dxfs", { count: dxfs.length }, dxfChildren))
    } else {
      parts.push(xmlSelfClose("dxfs", { count: 0 }))
    }

    // tableStyles — required by OOXML validators when empty
    parts.push(
      options?.tableStyles ??
        xmlSelfClose("tableStyles", {
          count: 0,
          defaultTableStyle: "TableStyleMedium2",
          defaultPivotStyle: "PivotStyleLight16",
        }),
    )

    return xmlDocument("styleSheet", { xmlns: NS_SPREADSHEET }, parts)
  }

  return {
    addStyle,
    dateStyle,
    addCheckboxStyle,
    addNumFmt,
    addDxf,
    hasCheckboxFeature,
    toXml,
  }
}
