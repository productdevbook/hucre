import type {
  ChartAxisCrossBetween,
  ChartAxisInfo,
  ChartBarGrouping,
  ChartKind,
  ChartLineAreaGrouping,
  ChartScatterStyle,
  SheetChart,
} from "../../_types"
import type { XmlElement } from "../../xml/parser"
import { xmlElement, xmlSelfClose } from "../../xml/writer"
import { buildShape } from "./shape"
import { buildManualLayout, normalizeManualLayout } from "./layout"
import { childElements, findChild } from "./util"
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
import { buildChartLevelDataLabels } from "./dataLabels"
import { buildSeries } from "./series"
const VARY_COLORS_DEFAULT_TRUE: ReadonlySet<ChartKind> = new Set([
  "pie",
  "pie3D",
  "doughnut",
  "ofPie",
])
const VALID_SCATTER_STYLES: ReadonlySet<ChartScatterStyle> = new Set([
  "none",
  "line",
  "lineMarker",
  "marker",
  "smooth",
  "smoothMarker",
])
const DOUGHNUT_HOLE_DEFAULT = 50
const DOUGHNUT_HOLE_MIN = 10
const DOUGHNUT_HOLE_MAX = 90
const VARY_COLORS_DEFAULT_TRUE_TYPES: ReadonlySet<import("../../_types").WriteChartKind> = new Set([
  "pie",
  "doughnut",
])
const SCATTER_STYLE_VALUES: ReadonlySet<ChartScatterStyle> = new Set([
  "none",
  "line",
  "lineMarker",
  "marker",
  "smooth",
  "smoothMarker",
])

export function parseAxes(
  plotArea: XmlElement,
): { x?: ChartAxisInfo; y?: ChartAxisInfo } | undefined {
  let catAx: XmlElement | undefined
  const valAxes: XmlElement[] = []
  for (const child of childElements(plotArea)) {
    if (child.local === "catAx") {
      catAx ??= child
    } else if (child.local === "valAx") {
      valAxes.push(child)
    }
  }
  let xAxis: XmlElement | undefined
  let yAxis: XmlElement | undefined
  if (catAx) {
    xAxis = catAx
    yAxis = valAxes[0]
  } else {
    xAxis = valAxes[0]
    yAxis = valAxes[1]
  }
  const familyDefaultCrossBetween: ChartAxisCrossBetween = catAx ? "between" : "midCat"
  const x = xAxis ? parseAxisInfo(xAxis, familyDefaultCrossBetween) : undefined
  const y = yAxis ? parseAxisInfo(yAxis, familyDefaultCrossBetween) : undefined
  if (!x && !y) return undefined
  const out: { x?: ChartAxisInfo; y?: ChartAxisInfo } = {}
  if (x) out.x = x
  if (y) out.y = y
  return out
}

export function parseVaryColors(chartTypeEl: XmlElement, kind: ChartKind): boolean | undefined {
  const el = findChild(chartTypeEl, "varyColors")
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  const familyDefaultsTrue = VARY_COLORS_DEFAULT_TRUE.has(kind)
  let parsed: boolean
  switch (raw) {
    case "1":
    case "true":
      parsed = true
      break
    case "0":
    case "false":
      parsed = false
      break
    default:
      return undefined
  }
  if (parsed === familyDefaultsTrue) return undefined
  return parsed
}

export function parseScatterStyle(scatterChart: XmlElement): ChartScatterStyle | undefined {
  const el = findChild(scatterChart, "scatterStyle")
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  if (!VALID_SCATTER_STYLES.has(raw as ChartScatterStyle)) return undefined
  return raw as ChartScatterStyle
}

export function parseDropLines(chartTypeEl: XmlElement): boolean | undefined {
  return findChild(chartTypeEl, "dropLines") ? true : undefined
}

export function parseHiLowLines(chartTypeEl: XmlElement): boolean | undefined {
  return findChild(chartTypeEl, "hiLowLines") ? true : undefined
}

export function parseSerLines(chartTypeEl: XmlElement): boolean | undefined {
  return findChild(chartTypeEl, "serLines") ? true : undefined
}

export function parseShowLineMarkers(lineChart: XmlElement): boolean | undefined {
  const el = findChild(lineChart, "marker")
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  switch (raw) {
    case "0":
    case "false":
      return false
    case "1":
    case "true":
      return undefined
    default:
      return undefined
  }
}

export function parseBarGrouping(barChart: XmlElement): ChartBarGrouping | undefined {
  const grouping = findChild(barChart, "grouping")
  if (!grouping) return undefined
  const val = grouping.attrs.val
  if (typeof val !== "string") return undefined
  switch (val) {
    case "stacked":
      return "stacked"
    case "percentStacked":
      return "percentStacked"
    case "clustered":
      return "clustered"
    case "standard":
      return undefined
    default:
      return undefined
  }
}

export function parseHoleSize(doughnut: XmlElement): number | undefined {
  const el = findChild(doughnut, "holeSize")
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  const parsed = Number.parseInt(raw, 10)
  if (!Number.isFinite(parsed)) return undefined
  if (parsed < 1 || parsed > 99) return undefined
  return parsed
}

export function parseGapWidth(barChart: XmlElement): number | undefined {
  const el = findChild(barChart, "gapWidth")
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  const parsed = Number.parseInt(raw, 10)
  if (!Number.isFinite(parsed)) return undefined
  if (parsed < 0 || parsed > 500) return undefined
  if (parsed === 150) return undefined
  return parsed
}

export function parseUpDownBarsGapWidth(upDownBars: XmlElement): number | undefined {
  const el = findChild(upDownBars, "gapWidth")
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  const parsed = Number.parseInt(raw, 10)
  if (!Number.isFinite(parsed)) return undefined
  if (parsed < 0 || parsed > 500) return undefined
  if (parsed === 150) return undefined
  return parsed
}

export function parseOverlap(barChart: XmlElement): number | undefined {
  const el = findChild(barChart, "overlap")
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  const parsed = Number.parseInt(raw, 10)
  if (!Number.isFinite(parsed)) return undefined
  if (parsed < -100 || parsed > 100) return undefined
  if (parsed === 0) return undefined
  return parsed
}

export function parseFirstSliceAng(chartType: XmlElement): number | undefined {
  const el = findChild(chartType, "firstSliceAng")
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  const parsed = Number.parseInt(raw, 10)
  if (!Number.isFinite(parsed)) return undefined
  if (parsed < 0 || parsed > 360) return undefined
  if (parsed === 0 || parsed === 360) return undefined
  return parsed
}

export function parseLineAreaGrouping(chartType: XmlElement): ChartLineAreaGrouping | undefined {
  const grouping = findChild(chartType, "grouping")
  if (!grouping) return undefined
  const val = grouping.attrs.val
  if (typeof val !== "string") return undefined
  switch (val) {
    case "stacked":
      return "stacked"
    case "percentStacked":
      return "percentStacked"
    case "standard":
      return undefined
    default:
      return undefined
  }
}

export function buildPlotArea(chart: SheetChart, sheetName: string): string {
  const plotAreaLayoutXml = buildManualLayout(normalizeManualLayout(chart.plotAreaLayout))
  const children: string[] = [plotAreaLayoutXml ?? xmlSelfClose("c:layout")]
  switch (chart.type) {
    case "bar":
    case "column": {
      children.push(buildBarChart(chart, sheetName))
      children.push(...buildBarAxes(chart.type, chart.axes))
      break
    }
    case "line": {
      children.push(buildLineChart(chart, sheetName))
      children.push(...buildBarAxes("column", chart.axes))
      break
    }
    case "area": {
      children.push(buildAreaChart(chart, sheetName))
      children.push(...buildBarAxes("column", chart.axes))
      break
    }
    case "pie": {
      children.push(buildPieChart(chart, sheetName))
      break
    }
    case "doughnut": {
      children.push(buildDoughnutChart(chart, sheetName))
      break
    }
    case "scatter": {
      children.push(buildScatterChart(chart, sheetName))
      children.push(...buildScatterAxes(chart.axes))
      break
    }
    default: {
      const _exhaustive: never = chart.type
      throw new Error(`Unsupported chart type: ${String(_exhaustive)}`)
    }
  }
  const dTable = resolveDataTable(chart)
  if (dTable !== undefined) {
    children.push(buildDataTable(dTable))
  }
  const plotAreaSpPr = buildShape(chart, "plotArea")
  if (plotAreaSpPr !== undefined) {
    children.push(plotAreaSpPr)
  }
  return xmlElement("c:plotArea", undefined, children)
}

function buildBarChart(chart: SheetChart, sheetName: string): string {
  const grouping = chart.barGrouping ?? "clustered"
  const barDir = chart.type === "bar" ? "bar" : "col"
  const isStacked = grouping === "percentStacked" || grouping === "stacked"
  const children: string[] = [
    xmlSelfClose("c:barDir", { val: barDir }),
    xmlSelfClose("c:grouping", { val: grouping }),
    xmlSelfClose("c:varyColors", { val: resolveVaryColors(chart) ? 1 : 0 }),
  ]
  for (let i = 0; i < chart.series.length; i++) {
    children.push(
      buildSeries(chart.series[i], i, sheetName, false, {
        chartType: chart.type,
        dataLabels: chart.dataLabels,
        invertIfNegative: chart.series[i].invertIfNegative === true,
        dataPoints: chart.series[i].dataPoints,
        trendlines: chart.series[i].trendlines,
        errorBars: chart.series[i].errorBars,
      }),
    )
  }
  const chartLevelDLbls = buildChartLevelDataLabels(chart)
  if (chartLevelDLbls) children.push(chartLevelDLbls)
  const explicitGapWidth = clampGapWidth(chart.gapWidth)
  const explicitOverlap = clampOverlap(chart.overlap)
  const emitGapWidth = explicitGapWidth ?? (isStacked ? undefined : 150)
  if (emitGapWidth !== undefined) {
    children.push(xmlSelfClose("c:gapWidth", { val: emitGapWidth }))
  }
  const emitOverlap = explicitOverlap ?? (isStacked ? 100 : undefined)
  if (emitOverlap !== undefined) {
    children.push(xmlSelfClose("c:overlap", { val: emitOverlap }))
  }
  if (chart.serLines === true) {
    children.push(xmlElement("c:serLines", undefined, []))
  }
  children.push(xmlSelfClose("c:axId", { val: AXIS_ID_CAT }))
  children.push(xmlSelfClose("c:axId", { val: AXIS_ID_VAL }))
  return xmlElement("c:barChart", undefined, children)
}

function clampGapWidth(value: number | undefined): number | undefined {
  if (value === undefined || !Number.isFinite(value)) return undefined
  const rounded = Math.round(value)
  if (rounded < 0) return 0
  if (rounded > 500) return 500
  return rounded
}

function clampOverlap(value: number | undefined): number | undefined {
  if (value === undefined || !Number.isFinite(value)) return undefined
  const rounded = Math.round(value)
  if (rounded < -100) return -100
  if (rounded > 100) return 100
  return rounded
}

function buildLineChart(chart: SheetChart, sheetName: string): string {
  const grouping = chart.lineGrouping ?? "standard"
  const children: string[] = [
    xmlSelfClose("c:grouping", { val: grouping }),
    xmlSelfClose("c:varyColors", { val: resolveVaryColors(chart) ? 1 : 0 }),
  ]
  for (let i = 0; i < chart.series.length; i++) {
    const seriesXml = buildSeries(chart.series[i], i, sheetName, false, {
      chartType: chart.type,
      smooth: chart.series[i].smooth === true,
      dataLabels: chart.dataLabels,
      stroke: chart.series[i].stroke,
      marker: chart.series[i].marker,
      dataPoints: chart.series[i].dataPoints,
      trendlines: chart.series[i].trendlines,
      errorBars: chart.series[i].errorBars,
    })
    children.push(seriesXml)
  }
  const chartLevelDLbls = buildChartLevelDataLabels(chart)
  if (chartLevelDLbls) children.push(chartLevelDLbls)
  if (chart.dropLines === true) {
    children.push(xmlElement("c:dropLines", undefined, []))
  }
  if (chart.hiLowLines === true) {
    children.push(xmlElement("c:hiLowLines", undefined, []))
  }
  if (chart.upDownBars === true) {
    children.push(buildUpDownBars(chart.upDownBarsGapWidth))
  }
  children.push(xmlSelfClose("c:marker", { val: chart.showLineMarkers === false ? 0 : 1 }))
  children.push(xmlSelfClose("c:axId", { val: AXIS_ID_CAT }))
  children.push(xmlSelfClose("c:axId", { val: AXIS_ID_VAL }))
  return xmlElement("c:lineChart", undefined, children)
}

function buildUpDownBars(gapWidth: number | undefined): string {
  const resolved = clampUpDownBarsGapWidth(gapWidth) ?? 150
  return xmlElement("c:upDownBars", undefined, [xmlSelfClose("c:gapWidth", { val: resolved })])
}

function clampUpDownBarsGapWidth(value: number | undefined): number | undefined {
  if (value === undefined || !Number.isFinite(value)) return undefined
  const rounded = Math.round(value)
  if (rounded < 0 || rounded > 500) return undefined
  return rounded
}

function buildAreaChart(chart: SheetChart, sheetName: string): string {
  const grouping = chart.areaGrouping ?? "standard"
  const children: string[] = [
    xmlSelfClose("c:grouping", { val: grouping }),
    xmlSelfClose("c:varyColors", { val: resolveVaryColors(chart) ? 1 : 0 }),
  ]
  for (let i = 0; i < chart.series.length; i++) {
    children.push(
      buildSeries(chart.series[i], i, sheetName, false, {
        chartType: chart.type,
        dataLabels: chart.dataLabels,
        dataPoints: chart.series[i].dataPoints,
        trendlines: chart.series[i].trendlines,
        errorBars: chart.series[i].errorBars,
      }),
    )
  }
  const chartLevelDLbls = buildChartLevelDataLabels(chart)
  if (chartLevelDLbls) children.push(chartLevelDLbls)
  if (chart.dropLines === true) {
    children.push(xmlElement("c:dropLines", undefined, []))
  }
  children.push(xmlSelfClose("c:axId", { val: AXIS_ID_CAT }))
  children.push(xmlSelfClose("c:axId", { val: AXIS_ID_VAL }))
  return xmlElement("c:areaChart", undefined, children)
}

export function buildPieChart(chart: SheetChart, sheetName: string): string {
  const children: string[] = [
    xmlSelfClose("c:varyColors", { val: resolveVaryColors(chart) ? 1 : 0 }),
  ]
  if (chart.series.length > 0) {
    children.push(
      buildSeries(chart.series[0], 0, sheetName, false, {
        chartType: chart.type,
        dataLabels: chart.dataLabels,
        explosion: chart.series[0].explosion,
        dataPoints: chart.series[0].dataPoints,
      }),
    )
  }
  const chartLevelDLbls = buildChartLevelDataLabels(chart)
  if (chartLevelDLbls) children.push(chartLevelDLbls)
  const sliceAng = clampFirstSliceAng(chart.firstSliceAng)
  if (sliceAng !== undefined) {
    children.push(xmlSelfClose("c:firstSliceAng", { val: sliceAng }))
  }
  return xmlElement("c:pieChart", undefined, children)
}

function buildDoughnutChart(chart: SheetChart, sheetName: string): string {
  const children: string[] = [
    xmlSelfClose("c:varyColors", { val: resolveVaryColors(chart) ? 1 : 0 }),
  ]
  for (let i = 0; i < chart.series.length; i++) {
    children.push(
      buildSeries(chart.series[i], i, sheetName, false, {
        chartType: chart.type,
        dataLabels: chart.dataLabels,
        explosion: chart.series[i].explosion,
        dataPoints: chart.series[i].dataPoints,
      }),
    )
  }
  const chartLevelDLbls = buildChartLevelDataLabels(chart)
  if (chartLevelDLbls) children.push(chartLevelDLbls)
  children.push(
    xmlSelfClose("c:firstSliceAng", { val: clampFirstSliceAng(chart.firstSliceAng) ?? 0 }),
  )
  children.push(xmlSelfClose("c:holeSize", { val: clampHoleSize(chart.holeSize) }))
  return xmlElement("c:doughnutChart", undefined, children)
}

export function clampFirstSliceAng(value: number | undefined): number | undefined {
  if (value === undefined || !Number.isFinite(value)) return undefined
  const rounded = Math.round(value)
  let normalized = rounded % 360
  if (normalized < 0) normalized += 360
  if (normalized === 0) return undefined
  return normalized
}

export function clampHoleSize(value: number | undefined): number {
  if (value === undefined || !Number.isFinite(value)) return DOUGHNUT_HOLE_DEFAULT
  const rounded = Math.round(value)
  if (rounded < DOUGHNUT_HOLE_MIN) return DOUGHNUT_HOLE_MIN
  if (rounded > DOUGHNUT_HOLE_MAX) return DOUGHNUT_HOLE_MAX
  return rounded
}

function buildScatterChart(chart: SheetChart, sheetName: string): string {
  const children: string[] = [
    xmlSelfClose("c:scatterStyle", { val: resolveScatterStyle(chart) }),
    xmlSelfClose("c:varyColors", { val: resolveVaryColors(chart) ? 1 : 0 }),
  ]
  for (let i = 0; i < chart.series.length; i++) {
    children.push(
      buildSeries(chart.series[i], i, sheetName, true, {
        chartType: chart.type,
        smooth: chart.series[i].smooth === true ? true : undefined,
        dataLabels: chart.dataLabels,
        stroke: chart.series[i].stroke,
        marker: chart.series[i].marker,
        dataPoints: chart.series[i].dataPoints,
        trendlines: chart.series[i].trendlines,
        errorBars: chart.series[i].errorBars,
      }),
    )
  }
  const chartLevelDLbls = buildChartLevelDataLabels(chart)
  if (chartLevelDLbls) children.push(chartLevelDLbls)
  children.push(xmlSelfClose("c:axId", { val: AXIS_ID_VAL_X }))
  children.push(xmlSelfClose("c:axId", { val: AXIS_ID_VAL_Y }))
  return xmlElement("c:scatterChart", undefined, children)
}

function resolveVaryColors(chart: SheetChart): boolean {
  if (typeof chart.varyColors === "boolean") return chart.varyColors
  return VARY_COLORS_DEFAULT_TRUE_TYPES.has(chart.type)
}

function resolveScatterStyle(chart: SheetChart): ChartScatterStyle {
  const raw = chart.scatterStyle
  if (raw && SCATTER_STYLE_VALUES.has(raw)) return raw
  return "lineMarker"
}

export function resolveCloneVaryColors(
  sourceValue: boolean | undefined,
  override: boolean | null | undefined,
): boolean | undefined {
  if (override === undefined) return sourceValue
  if (override === null) return undefined
  return override
}

export function resolveCloneUpDownBars(
  sourceValue: boolean | undefined,
  override: boolean | null | undefined,
): boolean | undefined {
  if (override === undefined) return sourceValue
  if (override === null) return undefined
  return override
}

export function resolveCloneUpDownBarsGapWidth(
  sourceValue: number | undefined,
  override: number | null | undefined,
): number | undefined {
  if (override === undefined) return sourceValue
  if (override === null) return undefined
  return override
}

export function resolveCloneDropLines(
  sourceValue: boolean | undefined,
  override: boolean | null | undefined,
): boolean | undefined {
  if (override === undefined) {
    return sourceValue === true ? true : undefined
  }
  if (override === null) return undefined
  return override === true ? true : undefined
}

export function resolveCloneHiLowLines(
  sourceValue: boolean | undefined,
  override: boolean | null | undefined,
): boolean | undefined {
  if (override === undefined) {
    return sourceValue === true ? true : undefined
  }
  if (override === null) return undefined
  return override === true ? true : undefined
}

export function resolveCloneSerLines(
  sourceValue: boolean | undefined,
  override: boolean | null | undefined,
): boolean | undefined {
  if (override === undefined) {
    return sourceValue === true ? true : undefined
  }
  if (override === null) return undefined
  return override === true ? true : undefined
}

export function resolveCloneScatterStyle(
  sourceValue: ChartScatterStyle | undefined,
  override: ChartScatterStyle | null | undefined,
): ChartScatterStyle | undefined {
  if (override === undefined) return sourceValue
  if (override === null) return undefined
  return override
}
