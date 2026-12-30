import { property, cloneFormat } from "./format"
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
import {
  choices,
  cloneFields,
  integer,
  readFields,
  resolver,
  type Override,
  nonDefault,
} from "./fields"
import type { XmlElement } from "../../xml/parser"
import { xmlElement, xmlSelfClose } from "../../xml/writer"
import { findChild } from "./util"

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

const cap = nonDefault(choices(VALID_LINE_CAPS), "flat")
const compound = nonDefault(choices(VALID_LINE_COMPOUNDS), "sng")
const dashStyle = choices(VALID_BORDER_DASHES)
const dash = nonDefault(dashStyle, "solid")
export const normalizeLineCap: (value: unknown) => ChartLineCap | undefined = cap.normalize
export const normalizeLineCompound: (value: unknown) => ChartLineCompound | undefined =
  compound.normalize
export const normalizeBorderDash: (value: unknown) => ChartBorderDash | undefined = dash.normalize
export const resolveLineCap: Override<ChartLineCap> = resolver(normalizeLineCap)
export const resolveLineCompound: Override<ChartLineCompound> = resolver(normalizeLineCompound)
export const resolveBorderDash: Override<ChartBorderDash> = resolver(normalizeBorderDash)
export const resolveBorderWidthPt: Override<number> = resolver(clampStrokeWidthPt)
export const resolveChartColor: Override<ChartColor> = resolver(normalizeChartColor)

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
const theme = choices(VALID_THEME_COLOR_NAMES)
const percent = integer(0, 100000, "round")
const signed = integer(-100000, 100000, "round")
const modifiers = { lumMod: percent, lumOff: percent, tint: signed, shade: signed, alpha: percent }

export function parseSchemeClr(schemeClr: XmlElement): ChartThemeColor | undefined {
  const name = theme.normalize(schemeClr.attrs.val?.trim())
  if (!name) return undefined
  const out: ChartThemeColor = { theme: name }
  readFields(schemeClr, modifiers, out)
  return out
}

export function normalizeChartColor(value: ChartColor | undefined): ChartColor | undefined {
  if (typeof value === "string") return normalizeRgbHex(value)
  if (!value || typeof value !== "object") return undefined
  const name = theme.normalize(value.theme)
  if (!name) return undefined
  const out: ChartThemeColor = { theme: name }
  cloneFields(modifiers, value, undefined, out)
  return out
}

export function cloneColor(value: ChartColor | undefined): ChartColor | undefined {
  return typeof value === "string" ? value : normalizeChartColor(value)
}

export function buildColorElement(value: ChartColor): string {
  if (typeof value === "string") {
    return xmlSelfClose("a:srgbClr", { val: value })
  }
  const children: string[] = []
  for (const key of ["tint", "shade", "alpha", "lumMod", "lumOff"] as const) {
    const val = value[key]
    if (val !== undefined) children.push(xmlSelfClose("a:" + key, { val }))
  }
  return xmlElement("a:schemeClr", { val: value.theme }, children)
}

export function normalizeRgbHex(raw: unknown): string | undefined {
  if (typeof raw !== "string") return undefined
  const trimmed = raw.trim()
  const hex = trimmed.startsWith("#") ? trimmed.slice(1) : trimmed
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

type ShapeKind = "title" | "axisTitle" | "legend" | "plotArea" | "chartSpace" | "data"

function shapeFields(prefix: ShapeKind) {
  const data = prefix === "data"
  const fill = property(data ? "fillColor" : `${prefix}FillColor`, normalizeChartColor)
  const color = property(data ? "borderColor" : `${prefix}BorderColor`, normalizeChartColor)
  const width = property(data ? "borderWidth" : `${prefix}BorderWidth`, clampStrokeWidthPt)
  const dash = property(data ? "borderDash" : `${prefix}BorderDash`, normalizeBorderDash)
  const cap = property(data ? "borderCap" : `${prefix}BorderCap`, normalizeLineCap)
  const compound = property(
    data ? "borderCompound" : `${prefix}BorderCompound`,
    normalizeLineCompound,
  )
  return {
    fill,
    color,
    width,
    dash,
    cap,
    compound,
    fields: [fill, color, width, dash, cap, compound],
  }
}

const shapes = {
  title: shapeFields("title"),
  axisTitle: shapeFields("axisTitle"),
  legend: shapeFields("legend"),
  plotArea: shapeFields("plotArea"),
  chartSpace: shapeFields("chartSpace"),
  data: shapeFields("data"),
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
  mode: "chart" | "series" = "chart",
): ChartColor | undefined {
  const fill = findChild(parent, "solidFill")
  if (!fill) return undefined
  const rgb = findChild(fill, "srgbClr")
  if (rgb)
    return mode === "series" ? normalizeStrictRgb(rgb.attrs.val) : normalizeRgbHex(rgb.attrs.val)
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
  return kind === "series" ? dashStyle.normalize(raw) : normalizeBorderDash(raw.trim())
}

export function parseLineCap(line: XmlElement): ChartLineCap | undefined {
  return normalizeLineCap(line.attrs.cap?.trim())
}

export function parseLineCompound(line: XmlElement): ChartLineCompound | undefined {
  return normalizeLineCompound(line.attrs.cmpd?.trim())
}

export function parseShape(parent: XmlElement, out: ShapeFields, kind: ShapeKind): void {
  const spPr = findChild(parent, "spPr")
  if (!spPr) return
  const fields = shapes[kind]
  setDefined(out, fields.fill.key, parseSolidFill(spPr))
  const line = findChild(spPr, "ln")
  if (!line) return
  setDefined(out, fields.color.key, parseSolidFill(line))
  setDefined(out, fields.width.key, parseLineWidth(line))
  setDefined(out, fields.dash.key, parseLineDash(line))
  setDefined(out, fields.cap.key, parseLineCap(line))
  setDefined(out, fields.compound.key, parseLineCompound(line))
}

export function cloneShape(
  source: ShapeFields,
  override: ShapeOverrides | undefined,
  out: ShapeFields,
  kind: ShapeKind,
): void {
  cloneFormat(shapes[kind].fields, source, override, out)
}

export function buildSolidFill(color: ChartColor): string {
  return `<a:solidFill>${buildColorElement(color)}</a:solidFill>`
}

export function buildShape(source: ShapeFields, kind: ShapeKind): string | undefined {
  const fields = shapes[kind]
  return emitShape({
    fill: fields.fill.get(source),
    color: fields.color.get(source),
    width: fields.width.get(source),
    dash: fields.dash.get(source),
    cap: fields.cap.get(source),
    compound: fields.compound.get(source),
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
  return emitShape({ fill, color, width, dash, cap, compound })
}

function emitShape({ fill, color, width, dash, cap, compound }: ShapeStyle) {
  const hasLine = color !== undefined || width !== undefined || dash || cap || compound
  if (fill === undefined && !hasLine) return undefined
  let children = fill === undefined ? "" : buildSolidFill(fill)
  if (hasLine) {
    const attrs = {
      w: width === undefined ? undefined : Math.round(width * EMU_PER_PT),
      cap,
      cmpd: compound,
    }
    let line = color === undefined ? "" : buildSolidFill(color)
    if (dash !== undefined) line += xmlSelfClose("a:prstDash", { val: dash })
    children += xmlElement("a:ln", attrs, line)
  }
  return `<c:spPr>${children}</c:spPr>`
}
