import type {
  ChartDataPoint,
  ChartErrorBarDirection,
  ChartErrorBarType,
  ChartErrorBarValType,
  ChartErrorBars,
  ChartKind,
  WriteChartKind,
  ChartShape3D,
  ChartTrendline,
  ChartTrendlineType,
} from "./types"
import type { XmlElement } from "../../xml/parser"
import { xmlElement } from "../../xml/writer"
import {
  parseSolidFill,
  parseLineWidth,
  parseLineDash,
  setDefined,
  buildSpPr,
  cloneColor,
  normalizeChartColor,
} from "./shape"
import { readChildText } from "../../xml/tree"
import { escapeXmlText, findChild, formulaText } from "./util"
import {
  chartValue,
  choices,
  finite,
  resolver,
  type Override,
  integer,
  readField,
  readFields,
  writeFields,
  xmlOrder,
  type Codec,
  type Fields,
} from "./fields"
import { buildSeriesMarker, cloneMarker, parseMarker } from "./marker"

export const VALID_SHAPE_3D: ReadonlySet<ChartShape3D> = new Set([
  "cone",
  "coneToMax",
  "box",
  "cylinder",
  "pyramid",
  "pyramidToMax",
])
export const VALID_TRENDLINE_TYPES: ReadonlySet<ChartTrendlineType> = new Set([
  "linear",
  "log",
  "exp",
  "power",
  "poly",
  "movingAvg",
])
export const VALID_ERR_DIRECTIONS: ReadonlySet<ChartErrorBarDirection> = new Set(["x", "y"])
export const VALID_ERR_TYPES: ReadonlySet<ChartErrorBarType> = new Set(["both", "minus", "plus"])
export const VALID_ERR_VAL_TYPES: ReadonlySet<ChartErrorBarValType> = new Set([
  "cust",
  "fixedVal",
  "percentage",
  "stdDev",
  "stdErr",
])
export const TRENDLINE_ORDER_MIN = 2
export const TRENDLINE_ORDER_MAX = 6
export const TRENDLINE_PERIOD_MIN = 2
export const TRENDLINE_PERIOD_MAX = 100

function selector<T extends string>(tag: string, values: ReadonlySet<T>) {
  return { tag, trim: true, ...choices(values) }
}

const decimal: Codec<number> = {
  read: (raw) => finite(Number.parseFloat(raw)),
  normalize: finite,
}

export const seriesFlag: Codec<boolean> = {
  read: (raw) => (raw === "1" || raw.toLowerCase() === "true" ? true : undefined),
  normalize: (value) => (value === true ? true : undefined),
}

function positive(value: unknown): number | undefined {
  const n = finite(value)
  return n !== undefined && n > 0 ? n : undefined
}

const explosionRange = integer(0, 400, "clamp")
const explosion: Codec<number> = {
  read: (raw: string) => positive(Math.round(Number.parseFloat(raw))),
  normalize: (value: unknown) => positive(explosionRange.normalize(value)),
}

export const explosionFields: { explosion: typeof explosion } = { explosion }
const pointFields = {
  explosion: { ...explosion, order: 1 },
  bubble3D: { ...seriesFlag, fallback: false },
} satisfies Fields<ChartDataPoint>
const pointXml = xmlOrder(pointFields)
const shape = selector("shape", VALID_SHAPE_3D)

export function parseShape3D(ser: XmlElement): ChartShape3D | undefined {
  return readField(ser, "shape", shape)
}

export function normalizeShape3D(value: ChartShape3D | undefined): ChartShape3D | undefined {
  return shape.normalize(value)
}

export function buildShape3D(value: ChartShape3D | undefined): string | undefined {
  const val = normalizeShape3D(value)
  return val && chartValue(shape.tag, val)
}

export function parseBubbleSizeRef(ser: XmlElement): string | undefined {
  return formulaText(findChild(ser, "bubbleSize"))
}

function readChildren<T>(ser: XmlElement, tag: string, read: (child: XmlElement) => T | undefined) {
  const out: T[] = []
  for (const child of ser.children) {
    if (typeof child === "string" || child.local !== tag) continue
    const item = read(child)
    if (item) out.push(item)
  }
  return out.length ? out : undefined
}

export function parseDataPoints(ser: XmlElement): ChartDataPoint[] | undefined {
  return readChildren(ser, "dPt", readDataPoint)
}

export function readDataPoint(child: XmlElement): ChartDataPoint | undefined {
  const idx = Number.parseInt(findChild(child, "idx")?.attrs.val ?? "", 10)
  if (!Number.isFinite(idx) || idx < 0) return undefined
  const dp: ChartDataPoint = { idx }
  readFields(child, pointFields, dp)
  const spPr = findChild(child, "spPr")
  if (spPr) {
    setDefined(dp, "fillColor", parseSolidFill(spPr))
    const line = findChild(spPr, "ln")
    if (line) {
      setDefined(dp, "borderColor", parseSolidFill(line))
      setDefined(dp, "borderWidth", parseLineWidth(line))
      setDefined(dp, "borderDash", parseLineDash(line))
    }
  }
  setDefined(dp, "marker", parseMarker(child))
  return dp
}

type SeriesLine = Pick<ChartTrendline, "lineColor" | "lineWidth" | "lineDash">

function parseSeriesLine(parent: XmlElement, out: SeriesLine): void {
  const spPr = findChild(parent, "spPr")
  const line = spPr && findChild(spPr, "ln")
  if (!line) return
  setDefined(out, "lineColor", parseSolidFill(line))
  setDefined(out, "lineWidth", parseLineWidth(line))
  setDefined(out, "lineDash", parseLineDash(line))
}

function buildSeriesLine(style: SeriesLine): string | undefined {
  return buildSpPr({
    color: normalizeChartColor(style.lineColor),
    width: style.lineWidth,
    dash: style.lineDash,
  })
}

function cloneSeriesLine(source: SeriesLine, out: SeriesLine): void {
  setDefined(out, "lineColor", cloneColor(source.lineColor))
  if (Number.isFinite(source.lineWidth)) out.lineWidth = source.lineWidth
  if (typeof source.lineDash === "string") out.lineDash = source.lineDash
}

export function buildDataPoints(
  dataPoints: ChartDataPoint[] | undefined,
  chartKind: ChartKind | WriteChartKind,
): string[] {
  if (!dataPoints || dataPoints.length === 0) return []
  const isPieFamily = chartKind === "pie" || chartKind === "doughnut" || chartKind === "pie3D"
  const out: string[] = []
  for (const dp of dataPoints) {
    if (!Number.isFinite(dp.idx) || dp.idx < 0) continue
    const children = [chartValue("idx", Math.floor(dp.idx))]
    const markerXml = buildSeriesMarker(dp.marker)
    if (markerXml) children.push(markerXml)
    writeFields(children, pointXml, isPieFamily ? dp : { bubble3D: dp.bubble3D })
    const shape = buildSpPr({
      fill: normalizeChartColor(dp.fillColor),
      color: normalizeChartColor(dp.borderColor),
      width: dp.borderWidth,
      dash: dp.borderDash,
    })
    if (shape) children.push(shape)
    out.push(xmlElement("c:dPt", undefined, children))
  }
  return out
}

export function cloneDataPoint(dp: ChartDataPoint): ChartDataPoint {
  const out: ChartDataPoint = { idx: dp.idx }
  if (Number.isFinite(dp.explosion)) out.explosion = dp.explosion
  if (dp.bubble3D === true) out.bubble3D = true
  setDefined(out, "fillColor", cloneColor(dp.fillColor))
  setDefined(out, "borderColor", cloneColor(dp.borderColor))
  if (Number.isFinite(dp.borderWidth)) out.borderWidth = dp.borderWidth
  if (typeof dp.borderDash === "string") out.borderDash = dp.borderDash
  if (dp.marker) setDefined(out, "marker", cloneMarker(dp.marker))
  return out
}

export function cloneDataPoints(arr: ChartDataPoint[] | undefined): ChartDataPoint[] | undefined {
  if (!arr || arr.length === 0) return undefined
  return arr.map(cloneDataPoint)
}

export const resolveDataPoints: Override<ChartDataPoint[]> = resolver(cloneDataPoints)

function collect<T, U>(arr: T[] | undefined, convert: (item: T) => U | undefined): U[] {
  const out: U[] = []
  if (!arr || arr.length === 0) return out
  for (const item of arr) {
    const value = convert(item)
    if (value !== undefined) out.push(value)
  }
  return out
}

function trendCount(min: number, max: number) {
  return {
    ...integer(min, max, "clamp"),
    read(raw: string) {
      const n = Math.round(Number.parseFloat(raw))
      return n >= min && n <= max ? n : undefined
    },
  }
}

const trendType = selector("trendlineType", VALID_TRENDLINE_TYPES)
const poly = { order: trendCount(TRENDLINE_ORDER_MIN, TRENDLINE_ORDER_MAX) }
const movingAvg = { period: trendCount(TRENDLINE_PERIOD_MIN, TRENDLINE_PERIOD_MAX) }
const forecasts = {
  forward: decimal,
  backward: decimal,
  intercept: decimal,
  dispEquation: { ...seriesFlag, tag: "dispEq", order: 1 },
  dispRSquared: { ...seriesFlag, tag: "dispRSqr" },
} satisfies Fields<ChartTrendline>
const trendFields = { ...poly, ...movingAvg, ...forecasts }
const forecastXml = xmlOrder(forecasts)

export function parseTrendlines(ser: XmlElement): ChartTrendline[] | undefined {
  return readChildren(ser, "trendline", readTrendline)
}

export function readTrendline(child: XmlElement): ChartTrendline | undefined {
  const type = readField(child, "type", trendType)
  if (!type) return undefined
  const t: ChartTrendline = { type }
  const name = readChildText(child, "name").trim()
  if (name) t.name = name
  readFields(child, trendFields, t)
  parseSeriesLine(child, t)
  return t
}

export function buildTrendline(t: ChartTrendline): string | undefined {
  const type = trendType.normalize(t.type)
  if (!type) return undefined
  const children: string[] = []
  if (typeof t.name === "string" && t.name.trim()) {
    children.push(xmlElement("c:name", undefined, escapeXmlText(t.name)))
  }
  const spPr = buildSeriesLine(t)
  if (spPr) children.push(spPr)
  children.push(chartValue(trendType.tag, type))
  if (type === "poly") writeFields(children, poly, t)
  if (type === "movingAvg") writeFields(children, movingAvg, t)
  writeFields(children, forecastXml, t)
  return xmlElement("c:trendline", undefined, children)
}

export function buildTrendlines(trendlines: ChartTrendline[] | undefined): string[] {
  return collect(trendlines, buildTrendline)
}

export function cloneTrendline(t: ChartTrendline): ChartTrendline | undefined {
  const type = trendType.normalize(t.type)
  if (!type) return undefined
  const out: ChartTrendline = { type }
  if (typeof t.name === "string" && t.name.length > 0) out.name = t.name
  if (Number.isFinite(t.order)) out.order = t.order
  if (Number.isFinite(t.period)) out.period = t.period
  if (Number.isFinite(t.forward)) out.forward = t.forward
  if (Number.isFinite(t.backward)) out.backward = t.backward
  if (Number.isFinite(t.intercept)) out.intercept = t.intercept
  if (t.dispEquation === true) out.dispEquation = true
  if (t.dispRSquared === true) out.dispRSquared = true
  cloneSeriesLine(t, out)
  return out
}

export function cloneTrendlines(arr: ChartTrendline[] | undefined): ChartTrendline[] | undefined {
  const out = collect(arr, cloneTrendline)
  return out.length ? out : undefined
}

export const resolveTrendlines: Override<ChartTrendline[]> = resolver(cloneTrendlines)

const errorSelectors = {
  direction: selector("errDir", VALID_ERR_DIRECTIONS),
  type: selector("errBarType", VALID_ERR_TYPES),
  valType: selector("errValType", VALID_ERR_VAL_TYPES),
} satisfies Fields<ChartErrorBars>
const errorFields = {
  value: { ...decimal, tag: "val", order: 1 },
  noEndCap: seriesFlag,
} satisfies Fields<ChartErrorBars>
const errorXml = xmlOrder(errorFields)
const allErrorFields = { ...errorSelectors, ...errorFields }

function validErrors(eb: Partial<ChartErrorBars>): eb is ChartErrorBars {
  return !!(
    errorSelectors.direction.normalize(eb.direction) &&
    errorSelectors.type.normalize(eb.type) &&
    errorSelectors.valType.normalize(eb.valType)
  )
}

export function parseErrorBars(ser: XmlElement): ChartErrorBars[] | undefined {
  return readChildren(ser, "errBars", readErrorBars)
}

export function readErrorBars(child: XmlElement): ChartErrorBars | undefined {
  const eb: Partial<ChartErrorBars> = {}
  readFields(child, allErrorFields, eb)
  if (!validErrors(eb)) return undefined
  parseSeriesLine(child, eb)
  return eb
}

export function buildErrorBars(eb: ChartErrorBars): string | undefined {
  if (!validErrors(eb)) return undefined
  const children: string[] = []
  writeFields(children, errorSelectors, eb)
  const omitValue = eb.valType === "stdErr" || eb.valType === "cust"
  writeFields(children, errorXml, omitValue ? { noEndCap: eb.noEndCap } : eb)
  const shape = buildSeriesLine(eb)
  if (shape) children.push(shape)
  return xmlElement("c:errBars", undefined, children)
}

export function buildAllErrorBars(arr: ChartErrorBars[] | undefined): string[] {
  return collect(arr, buildErrorBars)
}

export function cloneErrorBars(eb: ChartErrorBars): ChartErrorBars | undefined {
  if (!validErrors(eb)) return undefined
  const out: ChartErrorBars = { direction: eb.direction, type: eb.type, valType: eb.valType }
  if (Number.isFinite(eb.value)) out.value = eb.value
  if (eb.noEndCap === true) out.noEndCap = true
  cloneSeriesLine(eb, out)
  return out
}

export function cloneAllErrorBars(arr: ChartErrorBars[] | undefined): ChartErrorBars[] | undefined {
  const out = collect(arr, cloneErrorBars)
  return out.length ? out : undefined
}

export const resolveErrorBars: Override<ChartErrorBars[]> = resolver(cloneAllErrorBars)
