import type {
  ChartDataPoint,
  ChartErrorBarDirection,
  ChartErrorBarType,
  ChartErrorBarValType,
  ChartErrorBars,
  ChartKind,
  ChartShape3D,
  ChartTrendline,
  ChartTrendlineType,
} from "./types"
import type { XmlElement } from "../../xml/parser"
import { xmlElement, xmlSelfClose } from "../../xml/writer"
import {
  parseSolidFill,
  parseLineWidth,
  parseLineDash,
  setDefined,
  buildSpPr,
  normalizeRgbHex,
} from "./shape"
import { childElements, findChild, formulaText, readBoolAttr } from "./util"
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
const DPT_EXPLOSION_MAX = 400

export function parseShape3D(ser: XmlElement): ChartShape3D | undefined {
  const el = findChild(ser, "shape")
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  const trimmed = raw.trim() as ChartShape3D
  return VALID_SHAPE_3D.has(trimmed) ? trimmed : undefined
}

export function normalizeShape3D(value: ChartShape3D | undefined): ChartShape3D | undefined {
  if (typeof value !== "string") return undefined
  return VALID_SHAPE_3D.has(value) ? value : undefined
}

export function buildShape3D(value: ChartShape3D | undefined): string | undefined {
  const normalized = normalizeShape3D(value)
  if (normalized === undefined) return undefined
  return xmlSelfClose("c:shape", { val: normalized })
}

export function parseBubbleSizeRef(ser: XmlElement): string | undefined {
  return formulaText(findChild(ser, "bubbleSize"))
}

export function parseDataPoints(ser: XmlElement): ChartDataPoint[] | undefined {
  const out: ChartDataPoint[] = []
  for (const child of childElements(ser)) {
    if (child.local !== "dPt") continue
    const idxEl = findChild(child, "idx")
    if (!idxEl) continue
    const rawIdx = idxEl.attrs.val
    if (typeof rawIdx !== "string") continue
    const idx = Number.parseInt(rawIdx, 10)
    if (!Number.isFinite(idx) || idx < 0) continue
    const dp: ChartDataPoint = { idx }
    const explosionEl = findChild(child, "explosion")
    if (explosionEl) {
      const raw = explosionEl.attrs.val
      if (typeof raw === "string") {
        const n = Number.parseFloat(raw)
        if (Number.isFinite(n) && n > 0) {
          const rounded = Math.round(n)
          if (rounded > 0) dp.explosion = rounded
        }
      }
    }
    const bubble3DEl = findChild(child, "bubble3D")
    if (bubble3DEl) {
      const v = readBoolAttr(bubble3DEl)
      if (v === true) dp.bubble3D = true
    }

    const spPr = findChild(child, "spPr")
    if (spPr) {
      setDefined(dp, "fillColor", parseRgb(spPr))
      const line = findChild(spPr, "ln")
      if (line) {
        setDefined(dp, "borderColor", parseRgb(line))
        setDefined(dp, "borderWidth", parseLineWidth(line))
        setDefined(dp, "borderDash", parseLineDash(line))
      }
    }
    const marker = parseMarker(child)
    if (marker !== undefined) dp.marker = marker
    out.push(dp)
  }
  return out.length > 0 ? out : undefined
}

function parseRgb(parent: XmlElement): string | undefined {
  const color = parseSolidFill(parent, "rgb")
  return typeof color === "string" ? color : undefined
}

type SeriesLine = Pick<ChartTrendline, "lineColor" | "lineWidth" | "lineDash">

function parseSeriesLine(parent: XmlElement, out: SeriesLine): void {
  const spPr = findChild(parent, "spPr")
  const line = spPr && findChild(spPr, "ln")
  if (!line) return
  setDefined(out, "lineColor", parseRgb(line))
  setDefined(out, "lineWidth", parseLineWidth(line))
  setDefined(out, "lineDash", parseLineDash(line))
}

function buildSeriesLine(style: SeriesLine): string | undefined {
  return buildSpPr({
    color: normalizeRgbHex(style.lineColor),
    width: style.lineWidth,
    dash: style.lineDash,
  })
}

function cloneSeriesLine(source: SeriesLine, out: SeriesLine): void {
  if (typeof source.lineColor === "string") out.lineColor = source.lineColor
  if (Number.isFinite(source.lineWidth)) out.lineWidth = source.lineWidth
  if (typeof source.lineDash === "string") out.lineDash = source.lineDash
}

export function buildDataPoints(
  dataPoints: ChartDataPoint[] | undefined,
  chartKind: ChartKind | "bar" | "column" | "line" | "pie" | "doughnut" | "scatter" | "area",
): string[] {
  if (!dataPoints || dataPoints.length === 0) return []
  const isPieFamily = chartKind === "pie" || chartKind === "doughnut" || chartKind === "pie3D"
  const out: string[] = []
  for (const dp of dataPoints) {
    if (!Number.isFinite(dp.idx) || dp.idx < 0) continue
    const idx = Math.floor(dp.idx)
    const children: string[] = []
    children.push(xmlSelfClose("c:idx", { val: idx }))
    const markerXml = buildSeriesMarker(dp.marker)
    if (markerXml) children.push(markerXml)
    children.push(xmlSelfClose("c:bubble3D", { val: dp.bubble3D === true ? 1 : 0 }))
    if (isPieFamily && dp.explosion !== undefined && Number.isFinite(dp.explosion)) {
      const rounded = Math.max(0, Math.min(DPT_EXPLOSION_MAX, Math.round(dp.explosion)))
      if (rounded > 0) children.push(xmlSelfClose("c:explosion", { val: rounded }))
    }

    const shape = buildSpPr({
      fill: normalizeRgbHex(dp.fillColor),
      color: normalizeRgbHex(dp.borderColor),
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
  if (dp.explosion !== undefined && Number.isFinite(dp.explosion)) out.explosion = dp.explosion
  if (dp.bubble3D === true) out.bubble3D = true
  if (typeof dp.fillColor === "string") out.fillColor = dp.fillColor
  if (typeof dp.borderColor === "string") out.borderColor = dp.borderColor
  if (typeof dp.borderWidth === "number" && Number.isFinite(dp.borderWidth)) {
    out.borderWidth = dp.borderWidth
  }
  if (typeof dp.borderDash === "string") out.borderDash = dp.borderDash
  if (dp.marker) {
    const m = cloneMarker(dp.marker)
    if (m) out.marker = m
  }
  return out
}

export function cloneDataPoints(arr: ChartDataPoint[] | undefined): ChartDataPoint[] | undefined {
  if (!arr || arr.length === 0) return undefined
  const out = arr.map(cloneDataPoint)
  return out.length > 0 ? out : undefined
}

export function resolveDataPoints(
  source: ChartDataPoint[] | undefined,
  override: ChartDataPoint[] | null | undefined,
): ChartDataPoint[] | undefined {
  if (override === undefined) return cloneDataPoints(source)
  if (override === null) return undefined
  return cloneDataPoints(override)
}

export function parseTrendlines(ser: XmlElement): ChartTrendline[] | undefined {
  const out: ChartTrendline[] = []
  for (const child of childElements(ser)) {
    if (child.local !== "trendline") continue
    const typeEl = findChild(child, "trendlineType")
    if (!typeEl) continue
    const rawType = typeEl.attrs.val
    if (typeof rawType !== "string") continue
    const type = rawType.trim() as ChartTrendlineType
    if (!VALID_TRENDLINE_TYPES.has(type)) continue
    const t: ChartTrendline = { type }
    const nameEl = findChild(child, "name")
    if (nameEl) {
      let buf = ""
      for (const c of nameEl.children) {
        if (typeof c === "string") buf += c
      }
      const name = buf.trim()
      if (name.length > 0) t.name = name
    }
    const orderEl = findChild(child, "order")
    if (orderEl) {
      const v = parseFloat(String(orderEl.attrs.val ?? ""))
      if (Number.isFinite(v)) {
        const rounded = Math.round(v)
        if (rounded >= TRENDLINE_ORDER_MIN && rounded <= TRENDLINE_ORDER_MAX) t.order = rounded
      }
    }
    const periodEl = findChild(child, "period")
    if (periodEl) {
      const v = parseFloat(String(periodEl.attrs.val ?? ""))
      if (Number.isFinite(v)) {
        const rounded = Math.round(v)
        if (rounded >= TRENDLINE_PERIOD_MIN && rounded <= TRENDLINE_PERIOD_MAX) {
          t.period = rounded
        }
      }
    }
    const fwdEl = findChild(child, "forward")
    if (fwdEl) {
      const v = parseFloat(String(fwdEl.attrs.val ?? ""))
      if (Number.isFinite(v)) t.forward = v
    }
    const bwdEl = findChild(child, "backward")
    if (bwdEl) {
      const v = parseFloat(String(bwdEl.attrs.val ?? ""))
      if (Number.isFinite(v)) t.backward = v
    }
    const interceptEl = findChild(child, "intercept")
    if (interceptEl) {
      const v = parseFloat(String(interceptEl.attrs.val ?? ""))
      if (Number.isFinite(v)) t.intercept = v
    }
    const dispEqEl = findChild(child, "dispEq")
    if (dispEqEl) {
      const v = readBoolAttr(dispEqEl)
      if (v === true) t.dispEquation = true
    }
    const dispRSqrEl = findChild(child, "dispRSqr")
    if (dispRSqrEl) {
      const v = readBoolAttr(dispRSqrEl)
      if (v === true) t.dispRSquared = true
    }
    parseSeriesLine(child, t)
    out.push(t)
  }
  return out.length > 0 ? out : undefined
}

export function buildTrendline(t: ChartTrendline): string | undefined {
  const type = typeof t.type === "string" && VALID_TRENDLINE_TYPES.has(t.type) ? t.type : undefined
  if (type === undefined) return undefined
  const children: string[] = []
  if (typeof t.name === "string" && t.name.trim().length > 0) {
    children.push(xmlElement("c:name", undefined, escapeXmlText(t.name)))
  }
  const spPr = buildSeriesLine(t)
  if (spPr) children.push(spPr)
  children.push(xmlSelfClose("c:trendlineType", { val: type }))
  if (type === "poly" && typeof t.order === "number" && Number.isFinite(t.order)) {
    const rounded = Math.max(
      TRENDLINE_ORDER_MIN,
      Math.min(TRENDLINE_ORDER_MAX, Math.round(t.order)),
    )
    children.push(xmlSelfClose("c:order", { val: rounded }))
  }
  if (type === "movingAvg" && typeof t.period === "number" && Number.isFinite(t.period)) {
    const rounded = Math.max(
      TRENDLINE_PERIOD_MIN,
      Math.min(TRENDLINE_PERIOD_MAX, Math.round(t.period)),
    )
    children.push(xmlSelfClose("c:period", { val: rounded }))
  }
  if (typeof t.forward === "number" && Number.isFinite(t.forward)) {
    children.push(xmlSelfClose("c:forward", { val: t.forward }))
  }
  if (typeof t.backward === "number" && Number.isFinite(t.backward)) {
    children.push(xmlSelfClose("c:backward", { val: t.backward }))
  }
  if (typeof t.intercept === "number" && Number.isFinite(t.intercept)) {
    children.push(xmlSelfClose("c:intercept", { val: t.intercept }))
  }
  if (t.dispRSquared === true) {
    children.push(xmlSelfClose("c:dispRSqr", { val: 1 }))
  }
  if (t.dispEquation === true) {
    children.push(xmlSelfClose("c:dispEq", { val: 1 }))
  }
  return xmlElement("c:trendline", undefined, children)
}

export function buildTrendlines(trendlines: ChartTrendline[] | undefined): string[] {
  if (!trendlines || trendlines.length === 0) return []
  const out: string[] = []
  for (const t of trendlines) {
    const xml = buildTrendline(t)
    if (xml) out.push(xml)
  }
  return out
}

export function cloneTrendline(t: ChartTrendline): ChartTrendline | undefined {
  if (!VALID_TRENDLINE_TYPES.has(t.type)) return undefined
  const out: ChartTrendline = { type: t.type }
  if (typeof t.name === "string" && t.name.length > 0) out.name = t.name
  if (typeof t.order === "number" && Number.isFinite(t.order)) out.order = t.order
  if (typeof t.period === "number" && Number.isFinite(t.period)) out.period = t.period
  if (typeof t.forward === "number" && Number.isFinite(t.forward)) out.forward = t.forward
  if (typeof t.backward === "number" && Number.isFinite(t.backward)) out.backward = t.backward
  if (typeof t.intercept === "number" && Number.isFinite(t.intercept)) out.intercept = t.intercept
  if (t.dispEquation === true) out.dispEquation = true
  if (t.dispRSquared === true) out.dispRSquared = true
  cloneSeriesLine(t, out)
  return out
}

export function cloneTrendlines(arr: ChartTrendline[] | undefined): ChartTrendline[] | undefined {
  if (!arr || arr.length === 0) return undefined
  const out: ChartTrendline[] = []
  for (const t of arr) {
    const c = cloneTrendline(t)
    if (c) out.push(c)
  }
  return out.length > 0 ? out : undefined
}

export function resolveTrendlines(
  source: ChartTrendline[] | undefined,
  override: ChartTrendline[] | null | undefined,
): ChartTrendline[] | undefined {
  if (override === undefined) return cloneTrendlines(source)
  if (override === null) return undefined
  return cloneTrendlines(override)
}

export function parseErrorBars(ser: XmlElement): ChartErrorBars[] | undefined {
  const out: ChartErrorBars[] = []
  for (const child of childElements(ser)) {
    if (child.local !== "errBars") continue
    const dirEl = findChild(child, "errDir")
    if (!dirEl) continue
    const rawDir = dirEl.attrs.val
    if (typeof rawDir !== "string") continue
    const direction = rawDir.trim() as ChartErrorBarDirection
    if (!VALID_ERR_DIRECTIONS.has(direction)) continue
    const typeEl = findChild(child, "errBarType")
    if (!typeEl) continue
    const rawType = typeEl.attrs.val
    if (typeof rawType !== "string") continue
    const type = rawType.trim() as ChartErrorBarType
    if (!VALID_ERR_TYPES.has(type)) continue
    const valTypeEl = findChild(child, "errValType")
    if (!valTypeEl) continue
    const rawVT = valTypeEl.attrs.val
    if (typeof rawVT !== "string") continue
    const valType = rawVT.trim() as ChartErrorBarValType
    if (!VALID_ERR_VAL_TYPES.has(valType)) continue
    const eb: ChartErrorBars = { direction, type, valType }
    const valEl = findChild(child, "val")
    if (valEl) {
      const v = parseFloat(String(valEl.attrs.val ?? ""))
      if (Number.isFinite(v)) eb.value = v
    }
    const noEndCapEl = findChild(child, "noEndCap")
    if (noEndCapEl) {
      const v = readBoolAttr(noEndCapEl)
      if (v === true) eb.noEndCap = true
    }
    parseSeriesLine(child, eb)
    out.push(eb)
  }
  return out.length > 0 ? out : undefined
}

export function buildErrorBars(eb: ChartErrorBars): string | undefined {
  if (!VALID_ERR_DIRECTIONS.has(eb.direction)) return undefined
  if (!VALID_ERR_TYPES.has(eb.type)) return undefined
  if (!VALID_ERR_VAL_TYPES.has(eb.valType)) return undefined
  const children: string[] = [
    xmlSelfClose("c:errDir", { val: eb.direction }),
    xmlSelfClose("c:errBarType", { val: eb.type }),
    xmlSelfClose("c:errValType", { val: eb.valType }),
  ]
  if (eb.noEndCap === true) {
    children.push(xmlSelfClose("c:noEndCap", { val: 1 }))
  }
  if (eb.valType !== "stdErr" && eb.valType !== "cust") {
    if (typeof eb.value === "number" && Number.isFinite(eb.value)) {
      children.push(xmlSelfClose("c:val", { val: eb.value }))
    }
  }

  const shape = buildSeriesLine(eb)
  if (shape) children.push(shape)
  return xmlElement("c:errBars", undefined, children)
}

export function buildAllErrorBars(arr: ChartErrorBars[] | undefined): string[] {
  if (!arr || arr.length === 0) return []
  const out: string[] = []
  for (const eb of arr) {
    const xml = buildErrorBars(eb)
    if (xml) out.push(xml)
  }
  return out
}

export function cloneErrorBars(eb: ChartErrorBars): ChartErrorBars | undefined {
  if (!VALID_ERR_DIRECTIONS.has(eb.direction)) return undefined
  if (!VALID_ERR_TYPES.has(eb.type)) return undefined
  if (!VALID_ERR_VAL_TYPES.has(eb.valType)) return undefined
  const out: ChartErrorBars = {
    direction: eb.direction,
    type: eb.type,
    valType: eb.valType,
  }
  if (typeof eb.value === "number" && Number.isFinite(eb.value)) out.value = eb.value
  if (eb.noEndCap === true) out.noEndCap = true
  cloneSeriesLine(eb, out)
  return out
}

export function cloneAllErrorBars(arr: ChartErrorBars[] | undefined): ChartErrorBars[] | undefined {
  if (!arr || arr.length === 0) return undefined
  const out: ChartErrorBars[] = []
  for (const eb of arr) {
    const c = cloneErrorBars(eb)
    if (c) out.push(c)
  }
  return out.length > 0 ? out : undefined
}

export function resolveErrorBars(
  source: ChartErrorBars[] | undefined,
  override: ChartErrorBars[] | null | undefined,
): ChartErrorBars[] | undefined {
  if (override === undefined) return cloneAllErrorBars(source)
  if (override === null) return undefined
  return cloneAllErrorBars(override)
}

function escapeXmlText(s: string): string {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
}
