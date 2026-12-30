import type {
  Chart,
  ChartColor,
  ChartDataLabels,
  ChartKind,
  ChartLineStroke,
  ChartSeries,
  ChartSeriesInfo,
  WriteChartKind,
} from "../../_types"
import { quoteSheetName } from "../sheet-name"
import type { XmlElement } from "../../xml/parser"
import { xmlElement, xmlEscape } from "../../xml/writer"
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
import { chartText, applyOverride, elementText, findChild, formulaText } from "./util"
import { chartValue, decode, writeFields, type Override } from "./fields"
import { buildSeriesDataLabels, parseDataLabels, resolveSeriesDataLabels } from "./dataLabels"
import { buildSeriesMarker, cloneMarker, parseMarker, readMarker } from "./marker"
import type { CloneChartSeriesOverride } from "../chart-clone"
import {
  buildAllErrorBars,
  buildDataPoints,
  buildShape3D,
  buildTrendlines,
  parseBubbleSizeRef,
  readDataPoint,
  readErrorBars,
  parseShape3D,
  readTrendline,
  explosionFields,
  seriesFlag,
  resolveDataPoints,
  resolveErrorBars,
  resolveTrendlines,
} from "./seriesExtras"
export { buildSeriesMarker, cloneMarker, parseMarker }

const smoothFields = {
  smooth: {
    read: seriesFlag.read,
    normalize: (value: unknown) => (value === undefined ? undefined : Boolean(value)),
  },
}

const invertFields = { invertIfNegative: seriesFlag }
const effects = { ...invertFields, ...explosionFields }

export interface SeriesOptions extends Omit<
  ChartSeries,
  "name" | "values" | "categories" | "color" | "dataLabels"
> {
  chartType: WriteChartKind
  dataLabels?: ChartDataLabels
}

export function parseSeries(ser: XmlElement, kind: ChartKind, index: number): ChartSeriesInfo {
  const out: ChartSeriesInfo = { kind, index }
  const line = kind === "line" || kind === "line3D" || kind === "scatter"
  const bar = kind === "bar" || kind === "bar3D"
  const supportsTrends = line || bar || kind === "area" || kind === "area3D" || kind === "bubble"
  let tx: XmlElement | undefined
  let val: XmlElement | undefined
  let yVal: XmlElement | undefined
  let cat: XmlElement | undefined
  let xVal: XmlElement | undefined
  let spPr: XmlElement | undefined
  let dLbls: XmlElement | undefined
  let marker: XmlElement | undefined
  let smooth: XmlElement | undefined
  let invertIfNegative: XmlElement | undefined
  let explosion: XmlElement | undefined
  let points: ChartSeriesInfo["dataPoints"]
  let trends: ChartSeriesInfo["trendlines"]
  let errors: ChartSeriesInfo["errorBars"]
  for (const child of ser.children) {
    if (typeof child === "string") continue
    const tag = child.local
    if (tag === "tx") tx ??= child
    else if (tag === "val") val ??= child
    else if (tag === "yVal") yVal ??= child
    else if (tag === "cat") cat ??= child
    else if (tag === "xVal") xVal ??= child
    else if (tag === "spPr") spPr ??= child
    else if (tag === "dLbls") dLbls ??= child
    else if (tag === "marker") marker ??= child
    else if (tag === "smooth") smooth ??= child
    else if (tag === "invertIfNegative") invertIfNegative ??= child
    else if (tag === "explosion") explosion ??= child
    else if (tag === "dPt") {
      const point = readDataPoint(child)
      if (point) (points ??= []).push(point)
    } else if (supportsTrends && tag === "trendline") {
      const trend = readTrendline(child)
      if (trend) (trends ??= []).push(trend)
    } else if (supportsTrends && tag === "errBars") {
      const error = readErrorBars(child)
      if (error) (errors ??= []).push(error)
    }
  }
  if (tx) setDefined(out, "name", readSeriesName(tx))
  setDefined(out, "valuesRef", formulaText(val) ?? formulaText(yVal))
  setDefined(out, "categoriesRef", formulaText(cat) ?? formulaText(xVal))
  if (spPr) setDefined(out, "color", parseSolidFill(spPr, "series"))
  if (dLbls) setDefined(out, "dataLabels", parseDataLabels(dLbls))
  if (line) {
    setDefined(out, "smooth", decode(smooth, seriesFlag))
    if (spPr) setDefined(out, "stroke", readStroke(spPr))
    if (marker) setDefined(out, "marker", readMarker(marker))
  }
  if (bar) setDefined(out, "invertIfNegative", decode(invertIfNegative, seriesFlag))
  if (kind === "pie" || kind === "pie3D" || kind === "doughnut" || kind === "ofPie") {
    setDefined(out, "explosion", decode(explosion, explosionFields.explosion))
  }
  if (points) out.dataPoints = points
  if (trends) out.trendlines = trends
  if (errors) out.errorBars = errors
  if (kind === "bubble") setDefined(out, "bubbleSizeRef", parseBubbleSizeRef(ser))
  if (kind === "bar3D") setDefined(out, "shape3D", parseShape3D(ser))
  return out
}

export function parseSeriesName(ser: XmlElement): string | undefined {
  const tx = findChild(ser, "tx")
  return tx && readSeriesName(tx)
}

function readSeriesName(tx: XmlElement) {
  const literal = findChild(tx, "v")
  const name = literal && elementText(literal).trim()
  if (name) return name
  const ref = findChild(tx, "strRef")
  const cache = ref && findChild(ref, "strCache")
  if (cache) {
    for (const pt of cache.children) {
      if (typeof pt === "string" || pt.local !== "pt") continue
      const value = findChild(pt, "v")
      const text = value && elementText(value).trim()
      if (text) return text
    }
  }
  return formulaText(ref)
}

export function parseSeriesColor(ser: XmlElement): ChartColor | undefined {
  const spPr = findChild(ser, "spPr")
  return spPr && parseSolidFill(spPr, "series")
}

export function parseSeriesStroke(ser: XmlElement): ChartLineStroke | undefined {
  const spPr = findChild(ser, "spPr")
  return spPr && readStroke(spPr)
}

function readStroke(spPr: XmlElement) {
  const line = findChild(spPr, "ln")
  if (!line) return undefined
  const out: ChartLineStroke = {}
  setDefined(out, "width", parseLineWidth(line))
  setDefined(out, "dash", parseLineDash(line, "series"))
  setDefined(out, "cap", parseLineCap(line))
  setDefined(out, "compound", parseLineCompound(line))
  return Object.keys(out).length ? out : undefined
}

function seriesRef(tag: string, ref: string, sheetName: string): string {
  if (!ref.includes("!")) ref = `${quoteSheetName(chartText(sheetName))}!${ref}`
  const formula = xmlElement("c:f", undefined, xmlEscape(chartText(ref)))
  const wrapper = tag === "cat" ? "c:strRef" : "c:numRef"
  return xmlElement("c:" + tag, undefined, xmlElement(wrapper, undefined, formula))
}

export function buildSeries(
  series: ChartSeries,
  index: number,
  sheetName: string,
  numericCategories: boolean,
  options: SeriesOptions,
): string {
  const children: string[] = [chartValue("idx", index), chartValue("order", index)]
  if (series.name) {
    children.push(
      xmlElement("c:tx", undefined, [
        xmlElement("c:v", undefined, xmlEscape(chartText(series.name))),
      ]),
    )
  }
  const spPr = buildSeriesSpPr(series.color, options.stroke)
  if (spPr) children.push(spPr)
  const marker = buildSeriesMarker(options.marker)
  if (marker) children.push(marker)
  writeFields(children, effects, options)
  const type = options.chartType
  for (const xml of buildDataPoints(options.dataPoints, type)) children.push(xml)
  const labels = buildSeriesDataLabels(series.dataLabels, options.dataLabels, type)
  if (labels) children.push(labels)
  if (type !== "pie" && type !== "doughnut") {
    if (options.trendlines && options.trendlines.length > 0) {
      for (const xml of buildTrendlines(options.trendlines)) children.push(xml)
    }
    if (options.errorBars && options.errorBars.length > 0) {
      for (const xml of buildAllErrorBars(options.errorBars)) children.push(xml)
    }
  }
  if (series.categories)
    children.push(seriesRef(numericCategories ? "xVal" : "cat", series.categories, sheetName))
  children.push(seriesRef(numericCategories ? "yVal" : "val", series.values, sheetName))
  writeFields(children, smoothFields, options)
  const shape = buildShape3D(options.shape3D)
  if (shape) children.push(shape)
  if (typeof options.bubbleSize === "string" && options.bubbleSize.length > 0) {
    children.push(seriesRef("bubbleSize", options.bubbleSize, sheetName))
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

function cloneStroke(source: ChartLineStroke): ChartLineStroke | undefined {
  const out: ChartLineStroke = {}
  if (source.dash !== undefined) out.dash = source.dash
  if (Number.isFinite(source.width)) out.width = source.width
  if (source.cap && VALID_LINE_CAPS.has(source.cap)) out.cap = source.cap
  if (source.compound && VALID_LINE_COMPOUNDS.has(source.compound)) {
    out.compound = source.compound
  }
  return Object.keys(out).length > 0 ? out : undefined
}

export const resolveShowLineMarkers: Override<boolean> = applyOverride

export function buildSeriesFromSource(
  source: Chart,
  overrides: ReadonlyArray<CloneChartSeriesOverride | undefined> | undefined,
): ChartSeries[] {
  const sourceSeries = source.series ?? []
  const length = Math.max(sourceSeries.length, overrides?.length ?? 0)
  const out: ChartSeries[] = []
  for (let i = 0; i < length; i++) {
    out.push(mergeSeries(sourceSeries[i], overrides?.[i], i))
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
  setDefined(out, "name", applyOverride(src?.name, ov?.name))
  setDefined(out, "categories", applyOverride(src?.categoriesRef, ov?.categories))
  setDefined(out, "color", applyOverride(src?.color, ov?.color))
  setDefined(out, "dataLabels", resolveSeriesDataLabels(src?.dataLabels, ov?.dataLabels))
  if (applyOverride(src?.smooth, ov?.smooth) === true) out.smooth = true
  const stroke = applyOverride(src?.stroke, ov?.stroke)
  if (stroke) setDefined(out, "stroke", cloneStroke(stroke))
  const marker = applyOverride(src?.marker, ov?.marker)
  if (marker) setDefined(out, "marker", cloneMarker(marker))
  if (applyOverride(src?.invertIfNegative, ov?.invertIfNegative) === true)
    out.invertIfNegative = true
  const explosion = applyOverride(src?.explosion, ov?.explosion)
  if (explosion !== undefined && Number.isFinite(explosion) && explosion > 0)
    out.explosion = explosion
  setDefined(out, "dataPoints", resolveDataPoints(src?.dataPoints, ov?.dataPoints))
  setDefined(out, "trendlines", resolveTrendlines(src?.trendlines, ov?.trendlines))
  setDefined(out, "errorBars", resolveErrorBars(src?.errorBars, ov?.errorBars))
  const bubbleSize = applyOverride(src?.bubbleSizeRef, ov?.bubbleSize)
  if (typeof bubbleSize === "string") out.bubbleSize = bubbleSize
  setDefined(out, "shape3D", applyOverride(src?.shape3D, ov?.shape3D))
  return out
}
