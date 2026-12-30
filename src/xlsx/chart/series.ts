import type {
  Chart,
  ChartColor,
  ChartDataLabels,
  ChartDataPoint,
  ChartErrorBars,
  ChartKind,
  ChartLineStroke,
  ChartMarker,
  ChartSeries,
  ChartSeriesInfo,
  ChartShape3D,
  ChartTrendline,
  WriteChartKind,
} from "../../_types"
import { quoteSheetName } from "../sheet-name"
import type { XmlElement } from "../../xml/parser"
import { xmlElement, xmlEscape, xmlSelfClose } from "../../xml/writer"
import {
  parseSolidFill,
  parseLineWidth,
  parseLineDash,
  parseLineCap,
  parseLineCompound,
  setDefined,
  buildSpPr,
  normalizeStrictRgb,
  VALID_LINE_CAPS,
  VALID_LINE_COMPOUNDS,
  normalizeChartColor,
} from "./shape"
import {
  applyOverride,
  childElements,
  elementText,
  findChild,
  formulaText,
  readBoolAttr,
} from "./util"
import { buildSeriesDataLabels, parseDataLabels, resolveSeriesDataLabels } from "./dataLabels"
import { buildSeriesMarker, cloneMarker, parseMarker } from "./marker"
import type { CloneChartSeriesOverride } from "../chart-clone"
import {
  buildAllErrorBars,
  buildDataPoints,
  buildShape3D,
  buildTrendlines,
  parseBubbleSizeRef,
  parseDataPoints,
  parseErrorBars,
  parseShape3D,
  parseTrendlines,
  resolveDataPoints,
  resolveErrorBars,
  resolveTrendlines,
} from "./seriesExtras"
export { buildSeriesMarker, cloneMarker, parseMarker }
const EXPLOSION_MAX = 400

export interface SeriesOptions {
  smooth?: boolean
  chartType: WriteChartKind
  dataLabels?: ChartDataLabels
  stroke?: ChartLineStroke
  marker?: ChartMarker
  invertIfNegative?: boolean
  explosion?: number
  dataPoints?: ChartDataPoint[]
  trendlines?: ChartTrendline[]
  errorBars?: ChartErrorBars[]
  bubbleSize?: string
  shape3D?: ChartShape3D
}

function qualifyRef(ref: string, sheetName: string): string {
  if (ref.includes("!")) return ref
  return `${quoteSheetName(sheetName)}!${ref}`
}

export function parseSeries(ser: XmlElement, kind: ChartKind, index: number): ChartSeriesInfo {
  const out: ChartSeriesInfo = { kind, index }
  const name = parseSeriesName(ser)
  if (name !== undefined) out.name = name
  const valuesRef = formulaText(findChild(ser, "val")) ?? formulaText(findChild(ser, "yVal"))
  if (valuesRef !== undefined) out.valuesRef = valuesRef
  const catRef = formulaText(findChild(ser, "cat")) ?? formulaText(findChild(ser, "xVal"))
  if (catRef !== undefined) out.categoriesRef = catRef
  const color = parseSeriesColor(ser)
  if (color !== undefined) out.color = color
  const dLbls = findChild(ser, "dLbls")
  if (dLbls) {
    const parsed = parseDataLabels(dLbls)
    if (parsed) out.dataLabels = parsed
  }
  if (kind === "line" || kind === "line3D" || kind === "scatter") {
    const smooth = parseSmooth(ser)
    if (smooth !== undefined) out.smooth = smooth
    const stroke = parseSeriesStroke(ser)
    if (stroke !== undefined) out.stroke = stroke
    const marker = parseMarker(ser)
    if (marker !== undefined) out.marker = marker
  }
  if (kind === "bar" || kind === "bar3D") {
    const invertIfNegative = parseInvertIfNegative(ser)
    if (invertIfNegative !== undefined) out.invertIfNegative = invertIfNegative
  }
  if (kind === "pie" || kind === "pie3D" || kind === "doughnut" || kind === "ofPie") {
    const explosion = parseExplosion(ser)
    if (explosion !== undefined) out.explosion = explosion
  }
  const dataPoints = parseDataPoints(ser)
  if (dataPoints !== undefined) out.dataPoints = dataPoints
  if (
    kind === "bar" ||
    kind === "bar3D" ||
    kind === "line" ||
    kind === "line3D" ||
    kind === "area" ||
    kind === "area3D" ||
    kind === "scatter" ||
    kind === "bubble"
  ) {
    const trendlines = parseTrendlines(ser)
    if (trendlines !== undefined) out.trendlines = trendlines
    const errorBars = parseErrorBars(ser)
    if (errorBars !== undefined) out.errorBars = errorBars
  }
  if (kind === "bubble") {
    const bubbleRef = parseBubbleSizeRef(ser)
    if (bubbleRef !== undefined) out.bubbleSizeRef = bubbleRef
  }
  if (kind === "bar3D") {
    const shape3D = parseShape3D(ser)
    if (shape3D !== undefined) out.shape3D = shape3D
  }
  return out
}

function parseSmooth(ser: XmlElement): boolean | undefined {
  const el = findChild(ser, "smooth")
  if (!el) return undefined
  const v = readBoolAttr(el)
  if (v !== true) return undefined
  return true
}

function parseInvertIfNegative(ser: XmlElement): boolean | undefined {
  const el = findChild(ser, "invertIfNegative")
  if (!el) return undefined
  const v = readBoolAttr(el)
  if (v !== true) return undefined
  return true
}

function parseExplosion(ser: XmlElement): number | undefined {
  const el = findChild(ser, "explosion")
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  const n = Number.parseFloat(raw)
  if (!Number.isFinite(n) || n < 0) return undefined
  const rounded = Math.round(n)
  if (rounded === 0) return undefined
  return rounded
}

export function parseSeriesName(ser: XmlElement): string | undefined {
  const tx = findChild(ser, "tx")
  if (!tx) return undefined
  const literal = findChild(tx, "v")
  if (literal) {
    const text = elementText(literal).trim()
    if (text.length > 0) return text
  }
  const strRef = findChild(tx, "strRef")
  if (strRef) {
    const cache = findChild(strRef, "strCache")
    if (cache) {
      for (const pt of childElements(cache)) {
        if (pt.local !== "pt") continue
        const v = findChild(pt, "v")
        if (v) {
          const text = elementText(v).trim()
          if (text.length > 0) return text
        }
      }
    }
    const f = formulaText(strRef)
    if (f) return f
  }
  return undefined
}

export function parseSeriesColor(ser: XmlElement): ChartColor | undefined {
  const spPr = findChild(ser, "spPr")
  return spPr && parseSolidFill(spPr, "series")
}

export function parseSeriesStroke(ser: XmlElement): ChartLineStroke | undefined {
  const spPr = findChild(ser, "spPr")
  const line = spPr && findChild(spPr, "ln")
  if (!line) return undefined
  const out: ChartLineStroke = {}
  setDefined(out, "width", parseLineWidth(line))
  setDefined(out, "dash", parseLineDash(line, "series"))
  setDefined(out, "cap", parseLineCap(line))
  setDefined(out, "compound", parseLineCompound(line))
  return Object.keys(out).length ? out : undefined
}

function clampExplosion(value: number | undefined): number | undefined {
  if (value === undefined || !Number.isFinite(value)) return undefined
  const rounded = Math.round(value)
  if (rounded <= 0) return undefined
  if (rounded > EXPLOSION_MAX) return EXPLOSION_MAX
  return rounded
}

export function buildSeries(
  series: ChartSeries,
  index: number,
  sheetName: string,
  numericCategories: boolean,
  options: SeriesOptions,
): string {
  const children: string[] = [
    xmlSelfClose("c:idx", { val: index }),
    xmlSelfClose("c:order", { val: index }),
  ]
  if (series.name) {
    children.push(
      xmlElement("c:tx", undefined, [xmlElement("c:v", undefined, xmlEscape(series.name))]),
    )
  }
  const spPr = buildSeriesSpPr(series.color, options?.stroke)
  if (spPr) children.push(spPr)
  const markerXml = buildSeriesMarker(options?.marker)
  if (markerXml) children.push(markerXml)
  if (options?.invertIfNegative === true) {
    children.push(xmlSelfClose("c:invertIfNegative", { val: 1 }))
  }
  const explosion = clampExplosion(options?.explosion)
  if (explosion !== undefined) {
    children.push(xmlSelfClose("c:explosion", { val: explosion }))
  }
  const dPtXml = buildDataPoints(options.dataPoints, options.chartType)
  for (const xml of dPtXml) children.push(xml)
  const seriesDLblsXml = buildSeriesDataLabels(
    series.dataLabels,
    options.dataLabels,
    options.chartType,
  )
  if (seriesDLblsXml) children.push(seriesDLblsXml)
  if (options.trendlines && options.trendlines.length > 0) {
    const isPieFamily = options.chartType === "pie" || options.chartType === "doughnut"
    if (!isPieFamily) {
      const trendXmls = buildTrendlines(options.trendlines)
      for (const xml of trendXmls) children.push(xml)
    }
  }
  if (options.errorBars && options.errorBars.length > 0) {
    const isPieFamily = options.chartType === "pie" || options.chartType === "doughnut"
    if (!isPieFamily) {
      const errXmls = buildAllErrorBars(options.errorBars)
      for (const xml of errXmls) children.push(xml)
    }
  }
  if (series.categories) {
    const ref = qualifyRef(series.categories, sheetName)
    if (numericCategories) {
      children.push(
        xmlElement("c:xVal", undefined, [
          xmlElement("c:numRef", undefined, [xmlElement("c:f", undefined, xmlEscape(ref))]),
        ]),
      )
    } else {
      children.push(
        xmlElement("c:cat", undefined, [
          xmlElement("c:strRef", undefined, [xmlElement("c:f", undefined, xmlEscape(ref))]),
        ]),
      )
    }
  }
  const valuesRef = qualifyRef(series.values, sheetName)
  if (numericCategories) {
    children.push(
      xmlElement("c:yVal", undefined, [
        xmlElement("c:numRef", undefined, [xmlElement("c:f", undefined, xmlEscape(valuesRef))]),
      ]),
    )
  } else {
    children.push(
      xmlElement("c:val", undefined, [
        xmlElement("c:numRef", undefined, [xmlElement("c:f", undefined, xmlEscape(valuesRef))]),
      ]),
    )
  }
  if (options?.smooth !== undefined) {
    children.push(xmlSelfClose("c:smooth", { val: options.smooth ? 1 : 0 }))
  }
  if (options.shape3D !== undefined) {
    const shapeXml = buildShape3D(options.shape3D)
    if (shapeXml) children.push(shapeXml)
  }
  if (typeof options.bubbleSize === "string" && options.bubbleSize.length > 0) {
    const ref = qualifyRef(options.bubbleSize, sheetName)
    children.push(
      xmlElement("c:bubbleSize", undefined, [
        xmlElement("c:numRef", undefined, [xmlElement("c:f", undefined, xmlEscape(ref))]),
      ]),
    )
  }
  return xmlElement("c:ser", undefined, children)
}

export function buildSeriesSpPr(
  color: ChartColor | undefined,
  stroke: ChartLineStroke | undefined,
): string | undefined {
  if (color === undefined && !stroke) return undefined
  const fill = typeof color === "string" ? normalizeStrictRgb(color) : normalizeChartColor(color)
  return buildSpPr(
    {
      fill,
      color: fill,
      width: stroke?.width,
      dash: stroke?.dash,
      cap: stroke?.cap,
      compound: stroke?.compound,
    },
    "series",
  )
}

function resolveStroke(
  sourceStroke: ChartLineStroke | undefined,
  override: ChartLineStroke | null | undefined,
): ChartLineStroke | undefined {
  if (override === undefined) {
    if (!sourceStroke) return undefined
    return cloneStroke(sourceStroke)
  }
  if (override === null) return undefined
  return cloneStroke(override)
}

function cloneStroke(source: ChartLineStroke): ChartLineStroke | undefined {
  const out: ChartLineStroke = {}
  if (source.dash !== undefined) out.dash = source.dash
  if (typeof source.width === "number" && Number.isFinite(source.width)) out.width = source.width
  if (typeof source.cap === "string" && VALID_LINE_CAPS.has(source.cap)) out.cap = source.cap
  if (typeof source.compound === "string" && VALID_LINE_COMPOUNDS.has(source.compound)) {
    out.compound = source.compound
  }
  return Object.keys(out).length > 0 ? out : undefined
}

function resolveSmooth(
  sourceSmooth: boolean | undefined,
  override: boolean | null | undefined,
): boolean | undefined {
  if (override === undefined) {
    return sourceSmooth === true ? true : undefined
  }
  if (override === null) return undefined
  return override === true ? true : undefined
}

function resolveInvertIfNegative(
  sourceFlag: boolean | undefined,
  override: boolean | null | undefined,
): boolean | undefined {
  if (override === undefined) {
    return sourceFlag === true ? true : undefined
  }
  if (override === null) return undefined
  return override === true ? true : undefined
}

function resolveExplosion(
  sourceValue: number | undefined,
  override: number | null | undefined,
): number | undefined {
  if (override === undefined) {
    if (sourceValue === undefined || !Number.isFinite(sourceValue) || sourceValue <= 0) {
      return undefined
    }
    return sourceValue
  }
  if (override === null) return undefined
  if (!Number.isFinite(override) || override <= 0) return undefined
  return override
}

function resolveMarker(
  sourceMarker: ChartMarker | undefined,
  override: ChartMarker | null | undefined,
): ChartMarker | undefined {
  if (override === undefined) {
    if (!sourceMarker) return undefined
    return cloneMarker(sourceMarker)
  }
  if (override === null) return undefined
  return cloneMarker(override)
}

export function resolveShowLineMarkers(
  sourceValue: boolean | undefined,
  override: boolean | null | undefined,
): boolean | undefined {
  if (override === undefined) return sourceValue
  if (override === null) return undefined
  return override
}

export function buildSeriesFromSource(
  source: Chart,
  overrides: ReadonlyArray<CloneChartSeriesOverride | undefined> | undefined,
): ChartSeries[] {
  const sourceSeries = source.series ?? []
  const length = Math.max(sourceSeries.length, overrides?.length ?? 0)
  const out: ChartSeries[] = []
  for (let i = 0; i < length; i++) {
    const src: ChartSeriesInfo | undefined = sourceSeries[i]
    const ov = overrides?.[i]
    const merged = mergeSeries(src, ov, i)
    out.push(merged)
  }
  return out
}

export function mergeSeries(
  src: ChartSeriesInfo | undefined,
  ov: CloneChartSeriesOverride | undefined,
  index: number,
): ChartSeries {
  const values = ov?.values ?? src?.valuesRef
  if (!values) {
    throw new Error(
      `cloneChart: series #${index} has no values reference; provide \`seriesOverrides[${index}].values\``,
    )
  }
  const out: ChartSeries = { values }
  const name = applyOverride(src?.name, ov?.name)
  if (name !== undefined) out.name = name
  const categories = applyOverride(src?.categoriesRef, ov?.categories)
  if (categories !== undefined) out.categories = categories
  const color = applyOverride(src?.color, ov?.color)
  if (color !== undefined) out.color = color
  const dataLabels = resolveSeriesDataLabels(src?.dataLabels, ov?.dataLabels)
  if (dataLabels !== undefined) out.dataLabels = dataLabels
  const smooth = resolveSmooth(src?.smooth, ov?.smooth)
  if (smooth !== undefined) out.smooth = smooth
  const stroke = resolveStroke(src?.stroke, ov?.stroke)
  if (stroke !== undefined) out.stroke = stroke
  const marker = resolveMarker(src?.marker, ov?.marker)
  if (marker !== undefined) out.marker = marker
  const invertIfNegative = resolveInvertIfNegative(src?.invertIfNegative, ov?.invertIfNegative)
  if (invertIfNegative !== undefined) out.invertIfNegative = invertIfNegative
  const explosion = resolveExplosion(src?.explosion, ov?.explosion)
  if (explosion !== undefined) out.explosion = explosion
  const dataPoints = resolveDataPoints(src?.dataPoints, ov?.dataPoints)
  if (dataPoints !== undefined) out.dataPoints = dataPoints
  const trendlines = resolveTrendlines(src?.trendlines, ov?.trendlines)
  if (trendlines !== undefined) out.trendlines = trendlines
  const errorBars = resolveErrorBars(src?.errorBars, ov?.errorBars)
  if (errorBars !== undefined) out.errorBars = errorBars
  if (ov && Object.prototype.hasOwnProperty.call(ov, "bubbleSize")) {
    if (ov.bubbleSize !== null && typeof ov.bubbleSize === "string") {
      out.bubbleSize = ov.bubbleSize
    }
  } else if (typeof src?.bubbleSizeRef === "string") {
    out.bubbleSize = src.bubbleSizeRef
  }
  if (ov && Object.prototype.hasOwnProperty.call(ov, "shape3D")) {
    if (ov.shape3D !== null && ov.shape3D !== undefined) {
      out.shape3D = ov.shape3D
    }
  } else if (src?.shape3D !== undefined) {
    out.shape3D = src.shape3D
  }
  return out
}
