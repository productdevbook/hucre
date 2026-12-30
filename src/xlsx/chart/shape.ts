import type {
  AxisFormatting,
  ChartFormatting,
  FormattingOverrides,
  DataFormatting,
  ChartBorderDash,
  ChartColor,
  ChartLineCap,
  ChartLineCompound,
  ChartLineDashStyle,
  ChartLineStroke,
  ChartThemeColor,
  ChartThemeColorName,
} from "./types"
import type { XmlElement } from "../../xml/parser"
import { xmlElement, xmlSelfClose } from "../../xml/writer"
import { findChild, applyOverride } from "./util"
export const STROKE_WIDTH_MIN_PT = 0.25
export const STROKE_WIDTH_MAX_PT = 13.5
export const EMU_PER_PT = 12700
export const VALID_DASH_STYLES: ReadonlySet<ChartLineDashStyle> = new Set([
  "solid",
  "dot",
  "dash",
  "lgDash",
  "dashDot",
  "lgDashDot",
  "lgDashDotDot",
  "sysDash",
  "sysDot",
  "sysDashDot",
  "sysDashDotDot",
])
export const VALID_BORDER_DASHES: ReadonlySet<ChartBorderDash> = VALID_DASH_STYLES
export const VALID_LINE_CAPS: ReadonlySet<ChartLineCap> = new Set(["rnd", "sq", "flat"])
export const VALID_LINE_COMPOUNDS: ReadonlySet<ChartLineCompound> = new Set([
  "sng",
  "dbl",
  "thickThin",
  "thinThick",
  "tri",
])

export function normalizeLineCap(value: ChartLineCap | undefined): ChartLineCap | undefined {
  if (typeof value !== "string") return undefined
  if (!VALID_LINE_CAPS.has(value)) return undefined
  if (value === "flat") return undefined
  return value
}

export function normalizeLineCompound(
  value: ChartLineCompound | undefined,
): ChartLineCompound | undefined {
  if (typeof value !== "string") return undefined
  if (!VALID_LINE_COMPOUNDS.has(value)) return undefined
  if (value === "sng") return undefined
  return value
}

export function resolveLineCap(
  sourceValue: ChartLineCap | undefined,
  override: ChartLineCap | null | undefined,
): ChartLineCap | undefined {
  return normalizeLineCap(applyOverride(sourceValue, override))
}

export function resolveLineCompound(
  sourceValue: ChartLineCompound | undefined,
  override: ChartLineCompound | null | undefined,
): ChartLineCompound | undefined {
  return normalizeLineCompound(applyOverride(sourceValue, override))
}
const VALID_THEME_COLOR_NAMES: ReadonlySet<ChartThemeColorName> = new Set([
  "bg1",
  "tx1",
  "bg2",
  "tx2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "hlink",
  "folHlink",
  "phClr",
  "dk1",
  "lt1",
  "dk2",
  "lt2",
])
const POSITIVE_PERCENT_MIN = 0
const POSITIVE_PERCENT_MAX = 100000
const FIXED_PERCENT_MIN = -100000
const FIXED_PERCENT_MAX = 100000

function parseSchemeClrMod(
  schemeClr: XmlElement,
  localName: string,
  min: number,
  max: number,
): number | undefined {
  const child = findChild(schemeClr, localName)
  if (!child) return undefined
  const raw = child.attrs.val
  if (typeof raw !== "string") return undefined
  const n = Number.parseInt(raw.trim(), 10)
  if (!Number.isFinite(n)) return undefined
  if (n < min || n > max) return undefined
  return n
}

export function parseSchemeClr(schemeClr: XmlElement): ChartThemeColor | undefined {
  const raw = schemeClr.attrs.val
  if (typeof raw !== "string") return undefined
  const name = raw.trim() as ChartThemeColorName
  if (!VALID_THEME_COLOR_NAMES.has(name)) return undefined
  const out: ChartThemeColor = { theme: name }
  const lumMod = parseSchemeClrMod(schemeClr, "lumMod", POSITIVE_PERCENT_MIN, POSITIVE_PERCENT_MAX)
  if (lumMod !== undefined) out.lumMod = lumMod
  const lumOff = parseSchemeClrMod(schemeClr, "lumOff", POSITIVE_PERCENT_MIN, POSITIVE_PERCENT_MAX)
  if (lumOff !== undefined) out.lumOff = lumOff
  const tint = parseSchemeClrMod(schemeClr, "tint", FIXED_PERCENT_MIN, FIXED_PERCENT_MAX)
  if (tint !== undefined) out.tint = tint
  const shade = parseSchemeClrMod(schemeClr, "shade", FIXED_PERCENT_MIN, FIXED_PERCENT_MAX)
  if (shade !== undefined) out.shade = shade
  const alpha = parseSchemeClrMod(schemeClr, "alpha", POSITIVE_PERCENT_MIN, POSITIVE_PERCENT_MAX)
  if (alpha !== undefined) out.alpha = alpha
  return out
}

export function normalizeChartColor(value: ChartColor | undefined): ChartColor | undefined {
  if (value === undefined || value === null) return undefined
  if (typeof value === "string") {
    const hex = normalizeRgbHex(value)
    return hex
  }
  if (typeof value !== "object") return undefined
  const name = value.theme
  if (typeof name !== "string" || !VALID_THEME_COLOR_NAMES.has(name)) return undefined
  const out: ChartThemeColor = { theme: name }
  const validateMod = (raw: number | undefined, min: number, max: number): number | undefined => {
    if (typeof raw !== "number" || !Number.isFinite(raw)) return undefined
    const n = Math.round(raw)
    if (n < min || n > max) return undefined
    return n
  }
  const lumMod = validateMod(value.lumMod, POSITIVE_PERCENT_MIN, POSITIVE_PERCENT_MAX)
  if (lumMod !== undefined) out.lumMod = lumMod
  const lumOff = validateMod(value.lumOff, POSITIVE_PERCENT_MIN, POSITIVE_PERCENT_MAX)
  if (lumOff !== undefined) out.lumOff = lumOff
  const tint = validateMod(value.tint, FIXED_PERCENT_MIN, FIXED_PERCENT_MAX)
  if (tint !== undefined) out.tint = tint
  const shade = validateMod(value.shade, FIXED_PERCENT_MIN, FIXED_PERCENT_MAX)
  if (shade !== undefined) out.shade = shade
  const alpha = validateMod(value.alpha, POSITIVE_PERCENT_MIN, POSITIVE_PERCENT_MAX)
  if (alpha !== undefined) out.alpha = alpha
  return out
}

export function buildColorElement(value: ChartColor): string {
  if (typeof value === "string") {
    return xmlSelfClose("a:srgbClr", { val: value })
  }
  const children: string[] = []
  if (value.tint !== undefined) {
    children.push(xmlSelfClose("a:tint", { val: value.tint }))
  }
  if (value.shade !== undefined) {
    children.push(xmlSelfClose("a:shade", { val: value.shade }))
  }
  if (value.alpha !== undefined) {
    children.push(xmlSelfClose("a:alpha", { val: value.alpha }))
  }
  if (value.lumMod !== undefined) {
    children.push(xmlSelfClose("a:lumMod", { val: value.lumMod }))
  }
  if (value.lumOff !== undefined) {
    children.push(xmlSelfClose("a:lumOff", { val: value.lumOff }))
  }
  if (children.length === 0) {
    return xmlSelfClose("a:schemeClr", { val: value.theme })
  }
  return xmlElement("a:schemeClr", { val: value.theme }, children)
}

export function resolveChartColor(
  sourceValue: ChartColor | undefined,
  override: ChartColor | null | undefined,
): ChartColor | undefined {
  return normalizeChartColor(applyOverride(sourceValue, override))
}

export function normalizeRgbHex(raw: unknown): string | undefined {
  if (typeof raw !== "string") return undefined
  const trimmed = raw.trim()
  if (trimmed.length === 0) return undefined
  const hex = trimmed.startsWith("#") ? trimmed.slice(1) : trimmed
  if (hex.length !== 6) return undefined
  if (!/^[0-9a-fA-F]{6}$/.test(hex)) return undefined
  return hex.toUpperCase()
}

export function clampStrokeWidthPt(value: number | undefined): number | undefined {
  if (value === undefined || !Number.isFinite(value)) return undefined
  const snapped = Math.round(value * 4) / 4
  if (snapped < STROKE_WIDTH_MIN_PT) return STROKE_WIDTH_MIN_PT
  if (snapped > STROKE_WIDTH_MAX_PT) return STROKE_WIDTH_MAX_PT
  return snapped
}

export function normalizeBorderDash(
  value: ChartBorderDash | undefined,
): ChartBorderDash | undefined {
  if (typeof value !== "string") return undefined
  if (!VALID_BORDER_DASHES.has(value)) return undefined
  if (value === "solid") return undefined
  return value
}

export function resolveBorderWidthPt(
  sourceValue: number | undefined,
  override: number | null | undefined,
): number | undefined {
  return clampStrokeWidthPt(applyOverride(sourceValue, override))
}

export function resolveBorderDash(
  sourceValue: ChartBorderDash | undefined,
  override: ChartBorderDash | null | undefined,
): ChartBorderDash | undefined {
  return normalizeBorderDash(applyOverride(sourceValue, override))
}

type ShapeKind = "title" | "axisTitle" | "legend" | "plotArea" | "chartSpace" | "data"

type ShapePrefix = Exclude<ShapeKind, "data">

interface ShapeKeys {
  fill: "fillColor" | `${ShapePrefix}FillColor`
  color: "borderColor" | `${ShapePrefix}BorderColor`
  width: "borderWidth" | `${ShapePrefix}BorderWidth`
  dash: "borderDash" | `${ShapePrefix}BorderDash`
  cap: "borderCap" | `${ShapePrefix}BorderCap`
  compound: "borderCompound" | `${ShapePrefix}BorderCompound`
}

function shapeKeys(prefix: ShapeKind): ShapeKeys {
  return {
    fill: prefix === "data" ? "fillColor" : `${prefix}FillColor`,
    color: prefix === "data" ? "borderColor" : `${prefix}BorderColor`,
    width: prefix === "data" ? "borderWidth" : `${prefix}BorderWidth`,
    dash: prefix === "data" ? "borderDash" : `${prefix}BorderDash`,
    cap: prefix === "data" ? "borderCap" : `${prefix}BorderCap`,
    compound: prefix === "data" ? "borderCompound" : `${prefix}BorderCompound`,
  }
}

const shapes = {
  title: shapeKeys("title"),
  axisTitle: shapeKeys("axisTitle"),
  legend: shapeKeys("legend"),
  plotArea: shapeKeys("plotArea"),
  chartSpace: shapeKeys("chartSpace"),
  data: shapeKeys("data"),
}

type ShapeFields = ChartFormatting & AxisFormatting & DataFormatting
type ShapeOverrides = FormattingOverrides<ShapeFields>

export function setDefined<T, K extends keyof T>(target: T, key: K, value: T[K] | undefined): void {
  if (value !== undefined) target[key] = value
}

export function normalizeStrictRgb(value: string | undefined): string | undefined {
  const hex = value?.replace(/^#/, "").toUpperCase()
  return hex && /^[0-9A-F]{6}$/.test(hex) ? hex : undefined
}

export function parseSolidFill(
  parent: XmlElement,
  mode: "chart" | "series" | "entry" | "rgb" = "chart",
): ChartColor | undefined {
  const fill = findChild(parent, "solidFill")
  if (!fill) return undefined
  const rgb = findChild(fill, "srgbClr")
  if (rgb)
    return mode === "series" || mode === "entry"
      ? normalizeStrictRgb(rgb.attrs.val)
      : normalizeRgbHex(rgb.attrs.val)
  if (mode === "rgb" || mode === "entry") return undefined
  const scheme = findChild(fill, "schemeClr")
  return scheme && parseSchemeClr(scheme)
}

export function parseLineWidth(line: XmlElement): number | undefined {
  const width = Number.parseFloat(line.attrs.w)
  return width > 0 ? clampStrokeWidthPt(width / EMU_PER_PT) : undefined
}

export function parseLineDash(
  line: XmlElement,
  kind: "border" | "series" = "border",
): ChartBorderDash | undefined {
  const raw = findChild(line, "prstDash")?.attrs.val
  if (raw === undefined) return undefined
  const dash = (kind === "series" ? raw : raw.trim()) as ChartBorderDash
  if (kind === "series") return VALID_DASH_STYLES.has(dash) ? dash : undefined
  return normalizeBorderDash(dash)
}

export function parseLineCap(line: XmlElement): ChartLineCap | undefined {
  return normalizeLineCap(line.attrs.cap?.trim() as ChartLineCap | undefined)
}
export function parseLineCompound(line: XmlElement): ChartLineCompound | undefined {
  return normalizeLineCompound(line.attrs.cmpd?.trim() as ChartLineCompound | undefined)
}

export function parseShape(parent: XmlElement, out: ShapeFields, kind: ShapeKind): void {
  const spPr = findChild(parent, "spPr")
  if (!spPr) return
  const keys = shapes[kind]
  setDefined(out, keys.fill, parseSolidFill(spPr))
  const line = findChild(spPr, "ln")
  if (!line) return
  setDefined(out, keys.color, parseSolidFill(line))

  setDefined(out, keys.width, parseLineWidth(line))
  setDefined(out, keys.dash, parseLineDash(line))
  setDefined(out, keys.cap, parseLineCap(line))
  setDefined(out, keys.compound, parseLineCompound(line))
}
export function cloneShape(
  source: ShapeFields,
  override: ShapeOverrides | undefined,
  out: ShapeFields,
  kind: ShapeKind,
): void {
  const keys = shapes[kind]
  setDefined(out, keys.fill, resolveChartColor(source[keys.fill], override?.[keys.fill]))
  setDefined(out, keys.color, resolveChartColor(source[keys.color], override?.[keys.color]))
  setDefined(out, keys.width, resolveBorderWidthPt(source[keys.width], override?.[keys.width]))
  setDefined(out, keys.dash, resolveBorderDash(source[keys.dash], override?.[keys.dash]))
  // Axis clone options only carry borders through dash.
  if (kind === "axisTitle") return
  setDefined(out, keys.cap, resolveLineCap(source[keys.cap], override?.[keys.cap]))
  setDefined(
    out,
    keys.compound,
    resolveLineCompound(source[keys.compound], override?.[keys.compound]),
  )
}

export function buildSolidFill(color: ChartColor): string {
  return xmlElement("a:solidFill", undefined, [buildColorElement(color)])
}

export function buildShape(source: ShapeFields, kind: ShapeKind): string | undefined {
  const keys = shapes[kind]
  const fill = normalizeChartColor(source[keys.fill])
  const color = normalizeChartColor(source[keys.color])

  return buildSpPr({
    fill,
    color,
    width: source[keys.width],
    dash: source[keys.dash],
    cap: source[keys.cap],
    compound: source[keys.compound],
  })
}

interface ShapeStyle extends ChartLineStroke {
  fill?: ChartColor
  color?: ChartColor
}

export function buildSpPr(
  style: ShapeStyle,
  kind: "border" | "series" = "border",
): string | undefined {
  const { fill, color } = style
  const width = clampStrokeWidthPt(style.width)
  const dash =
    kind === "series" && style.dash === "solid" ? "solid" : normalizeBorderDash(style.dash)
  const cap = normalizeLineCap(style.cap)
  const compound = normalizeLineCompound(style.compound)
  const hasLine =
    color !== undefined ||
    width !== undefined ||
    dash !== undefined ||
    cap !== undefined ||
    compound !== undefined
  if (fill === undefined && !hasLine) return undefined
  const children: string[] = []
  if (fill !== undefined) children.push(buildSolidFill(fill))
  if (hasLine) {
    const attrs = {
      w: width === undefined ? undefined : Math.round(width * EMU_PER_PT),
      cap,
      cmpd: compound,
    }
    const line: string[] = []
    if (color !== undefined) line.push(buildSolidFill(color))
    if (dash !== undefined) line.push(xmlSelfClose("a:prstDash", { val: dash }))
    children.push(line.length ? xmlElement("a:ln", attrs, line) : xmlSelfClose("a:ln", attrs))
  }
  return xmlElement("c:spPr", undefined, children)
}
