import type {
  ChartAxisCrossBetween,
  ChartAxisInfo,
  ChartBarGrouping,
  ChartKind,
  ChartLineAreaGrouping,
  Chart,
  WriteChartKind,
  SheetChart,
} from "../../_types"
import type { XmlElement } from "../../xml/parser"
import { xmlElement, xmlSelfClose } from "../../xml/writer"
import { buildShape, setDefined } from "./shape"
import { buildManualLayout, normalizeManualLayout } from "./layout"
import {
  AXIS_ID_CAT,
  AXIS_ID_VAL,
  AXIS_ID_VAL_X,
  AXIS_ID_VAL_Y,
  buildBarAxes,
  buildScatterAxes,
  parseAxisInfo,
} from "./axis"
import { buildDataTable, resolveDataTable } from "./dataTable"
import { buildChartLevelDataLabels, parseDataLabels } from "./dataLabels"
import { buildSeries } from "./series"
import {
  chartValue,
  presence,
  readFields,
  replaceFields,
  cloneFields,
  choice,
  flag,
  integer,
  readField,
  writeFields,
  type Reader,
} from "./fields"
import type { CloneChartOptions } from "../chart-clone"
import { findChild, applyOverride, readBoolVal } from "./util"

const VARY_COLORS_DEFAULT_TRUE: ReadonlySet<ChartKind> = new Set([
  "pie",
  "pie3D",
  "doughnut",
  "ofPie",
])
export function parseAxes(
  plotArea: XmlElement,
): { x?: ChartAxisInfo; y?: ChartAxisInfo } | undefined {
  let catAx: XmlElement | undefined
  let first: XmlElement | undefined
  let second: XmlElement | undefined
  for (const child of plotArea.children) {
    if (typeof child === "string") continue
    if (child.local === "catAx") {
      catAx ??= child
    } else if (child.local === "valAx") {
      if (!first) first = child
      else second ??= child
    }
  }
  const xAxis = catAx ?? first
  const yAxis = catAx ? first : second
  const familyDefaultCrossBetween: ChartAxisCrossBetween = catAx ? "between" : "midCat"
  const x = xAxis ? parseAxisInfo(xAxis, familyDefaultCrossBetween) : undefined
  const y = yAxis ? parseAxisInfo(yAxis, familyDefaultCrossBetween) : undefined
  if (!x && !y) return undefined
  const out: { x?: ChartAxisInfo; y?: ChartAxisInfo } = {}
  if (x) out.x = x
  if (y) out.y = y
  return out
}

const grouping = {
  ...choice("stacked", "percentStacked"),
  tag: "grouping",
  fallback: "standard" as const,
}
const lineGrouping = { lineGrouping: grouping }
const areaGrouping = { areaGrouping: grouping }
const barGrouping = {
  ...choice("clustered", "stacked", "percentStacked"),
  tag: "grouping",
  fallback: "clustered" as const,
}
const gap = { ...integer(0, 500, "clamp"), omit: 150 }
const barOverlap = { ...integer(-100, 100, "clamp"), omit: 0 }
const drops = { dropLines: presence }
const highLow = { hiLowLines: presence }
const connectors = { serLines: presence }
const lineExtras = { ...drops, ...highLow }
const barFields = { barGrouping, gapWidth: gap, overlap: barOverlap }
const upDownGap = {
  upDownBarsGapWidth: {
    ...integer(0, 500, "round"),
    tag: "gapWidth",
    raw: true,
    fallback: gap.omit,
  },
}

const scatter = {
  scatterStyle: {
    ...choice("none", "line", "lineMarker", "marker", "smooth", "smoothMarker"),
    fallback: "lineMarker" as const,
    raw: true,
  },
}

const markers = {
  showLineMarkers: { ...flag, tag: "marker", raw: true, omit: true, fallback: true },
}
const hole = {
  holeSize: { ...integer(10, 90, "clamp"), read: integer(1, 99, "round").read, fallback: 50 },
}

const slice = {
  firstSliceAng: { read: integer(1, 359, "round").read, normalize: clampFirstSliceAng },
}

const doughnut = { firstSliceAng: { ...slice.firstSliceAng, fallback: 0 }, ...hole }

export const parseBarGrouping: Reader<ChartBarGrouping> = (el) =>
  readField(el, "barGrouping", barGrouping)
export const parseLineAreaGrouping: Reader<ChartLineAreaGrouping> = (el) =>
  readField(el, "lineGrouping", grouping)
export const parseGapWidth: Reader<number> = (el) => readField(el, "gapWidth", gap)
export { parseGapWidth as parseUpDownBarsGapWidth }
export const parseOverlap: Reader<number> = (el) => readField(el, "overlap", barOverlap)
export const parseFirstSliceAng: Reader<number> = (el) =>
  readField(el, "firstSliceAng", slice.firstSliceAng)
export const parseHoleSize: Reader<number> = (el) => readField(el, "holeSize", hole.holeSize)

function clampFirstSliceAng(value: unknown) {
  if (typeof value !== "number" || !Number.isFinite(value)) return undefined
  const n = Math.round(value) % 360
  return n < 0 ? n + 360 : n || undefined
}

type Plot = Partial<Chart>
export function readPlotOptions(child: XmlElement, kind: ChartKind, out: Plot): void {
  const pie = VARY_COLORS_DEFAULT_TRUE.has(kind)
  if (out.varyColors === undefined) {
    const value = readBoolVal(findChild(child, "varyColors")?.attrs.val)
    if (value !== pie) out.varyColors = value
  }
  if (kind === "bar" || kind === "bar3D") readFields(child, barFields, out, true)
  const line = kind === "line" || kind === "line3D"
  const area = kind === "area" || kind === "area3D"
  if (line) out.lineGrouping ??= parseLineAreaGrouping(child)
  if (area) out.areaGrouping ??= parseLineAreaGrouping(child)
  if (kind === "doughnut") readFields(child, hole, out, true)
  if (pie) readFields(child, slice, out, true)
  if (kind === "scatter") readFields(child, scatter, out, true)
  if (line || area) readFields(child, drops, out)
  if (kind === "bar" || kind === "ofPie") readFields(child, connectors, out)
  if (line || kind === "stock") {
    readFields(child, highLow, out)
    const bars = findChild(child, "upDownBars")
    if (!out.upDownBars && bars) {
      out.upDownBars = true
      out.upDownBarsGapWidth = parseGapWidth(bars)
    }
  }
  if (kind === "line") readFields(child, markers, out, true)
  if (!out.dataLabels) {
    const labels = findChild(child, "dLbls")
    if (labels) out.dataLabels = parseDataLabels(labels)
  }
}

export function storePlotOptions(chart: Chart, values: Plot): void {
  for (const key of [
    "barGrouping",
    "lineGrouping",
    "areaGrouping",
    "dataLabels",
    "holeSize",
    "gapWidth",
    "overlap",
    "firstSliceAng",
    "varyColors",
    "scatterStyle",
    "dropLines",
    "hiLowLines",
    "serLines",
    "upDownBars",
    "upDownBarsGapWidth",
    "showLineMarkers",
  ] as const) {
    setDefined(chart, key, values[key])
  }
}

export function clonePlotOptions(source: Chart, options: CloneChartOptions, out: SheetChart): void {
  const type = out.type
  if (type === "bar" || type === "column") {
    replaceFields(barFields, source, options, out)
    cloneFields(connectors, source, options, out)
  }
  if (type === "line" || type === "area") {
    if (type === "line") replaceFields(lineGrouping, source, options, out)
    else replaceFields(areaGrouping, source, options, out)
    cloneFields(type === "line" ? lineExtras : drops, source, options, out)
  }
  if (type === "doughnut") replaceFields(hole, source, options, out)
  if (type === "pie" || type === "doughnut") replaceFields(slice, source, options, out)
}

export function clonePlotExtras(source: Chart, options: CloneChartOptions, out: SheetChart): void {
  if (out.type === "scatter") cloneFields(scatter, source, options, out)
  if (out.type === "line") {
    setDefined(out, "upDownBars", applyOverride(source.upDownBars, options.upDownBars))
    if (out.upDownBars === true) cloneFields(upDownGap, source, options, out)
    cloneFields(markers, source, options, out)
  }
}

function addSeries(children: string[], chart: SheetChart, sheetName: string, type: WriteChartKind) {
  const line = type === "line" || type === "scatter"
  const pie = type === "pie" || type === "doughnut"
  const vary = typeof chart.varyColors === "boolean" ? chart.varyColors : pie
  children.push(chartValue("varyColors", vary ? 1 : 0))
  for (let i = 0; i < chart.series.length; i++) {
    const s = chart.series[i]
    children.push(
      buildSeries(s, i, sheetName, type === "scatter", {
        chartType: chart.type,
        dataLabels: chart.dataLabels,
        smooth:
          type === "line"
            ? s.smooth === true
            : type === "scatter" && s.smooth === true
              ? true
              : undefined,
        stroke: line ? s.stroke : undefined,
        marker: line ? s.marker : undefined,
        invertIfNegative: (type === "bar" || type === "column") && s.invertIfNegative === true,
        explosion: pie ? s.explosion : undefined,
        dataPoints: s.dataPoints,
        trendlines: pie ? undefined : s.trendlines,
        errorBars: pie ? undefined : s.errorBars,
      }),
    )
    if (type === "pie") break
  }
  const labels = buildChartLevelDataLabels(chart)
  if (labels) children.push(labels)
}

function buildKind(chart: SheetChart, sheetName: string, type: WriteChartKind) {
  const children: string[] = []
  const bar = type === "column" || type === "bar"
  const bars = chart.barGrouping ?? barGrouping.fallback
  if (bar) {
    children.push(chartValue("barDir", type === "bar" ? "bar" : "col"))
    children.push(chartValue(barGrouping.tag, bars))
  } else if (type === "line" || type === "area") {
    const value = type === "line" ? chart.lineGrouping : chart.areaGrouping
    children.push(chartValue(grouping.tag, value ?? grouping.fallback))
  } else if (type === "scatter") writeFields(children, scatter, chart)
  else if (type !== "pie" && type !== "doughnut")
    throw new Error(`Unsupported chart type: ${String(type)}`)
  addSeries(children, chart, sheetName, type)
  if (type === "pie" || type === "doughnut") {
    writeFields(children, type === "pie" ? slice : doughnut, chart)
  } else {
    if (bar) {
      const stacked = bars === "stacked" || bars === "percentStacked"
      writeFields(children, stacked ? stackedBar : clusteredBar, chart)
      writeFields(children, connectors, chart)
    }
    if (type === "line" || type === "area")
      writeFields(children, type === "line" ? lineExtras : drops, chart)
    if (type === "line") {
      if (chart.upDownBars === true) {
        const body: string[] = []
        writeFields(body, upDownGap, chart)
        children.push(xmlElement("c:upDownBars", undefined, body))
      }
      writeFields(children, markers, chart)
    }
    children.push(chartValue("axId", type === "scatter" ? AXIS_ID_VAL_X : AXIS_ID_CAT))
    children.push(chartValue("axId", type === "scatter" ? AXIS_ID_VAL_Y : AXIS_ID_VAL))
  }
  return xmlElement("c:" + (bar ? "bar" : type) + "Chart", undefined, children)
}

const stackedBar = { gapWidth: gap, overlap: { ...barOverlap, fallback: 100 } }
const clusteredBar = { gapWidth: { ...gap, fallback: gap.omit }, overlap: barOverlap }

export function buildPieChart(chart: SheetChart, sheetName: string): string {
  return buildKind(chart, sheetName, "pie")
}

export function buildPlotArea(chart: SheetChart, sheetName: string): string {
  const layout = buildManualLayout(normalizeManualLayout(chart.plotAreaLayout))
  const children = [layout ?? xmlSelfClose("c:layout"), buildKind(chart, sheetName, chart.type)]
  if (chart.type === "scatter") children.push(...buildScatterAxes(chart.axes))
  else if (chart.type !== "pie" && chart.type !== "doughnut")
    children.push(...buildBarAxes(chart.type === "bar" ? "bar" : "column", chart.axes))
  const table = resolveDataTable(chart)
  if (table !== undefined) children.push(buildDataTable(table))
  const shape = buildShape(chart, "plotArea")
  if (shape) children.push(shape)
  return xmlElement("c:plotArea", undefined, children)
}
