import type {
  Chart,
  ChartBarGrouping,
  ChartDataLabelsInfo,
  ChartDisplayBlanksAs,
  ChartKind,
  ChartLineAreaGrouping,
  ChartProtection,
  ChartScatterStyle,
  ChartSeriesInfo,
} from "../_types"
import { parseManualLayout } from "./chart/layout"
import { parseXml } from "../xml/parser"
import type { XmlElement } from "../xml/parser"
import { parseShape } from "./chart/shape"
import {
  parseBackWallThickness,
  parseFloorThickness,
  parseSideWallThickness,
  parseView3D,
} from "./chart/walls"
import { parseTitle, parseTitleStyle, parseRun } from "./chart/title"
import { parseLegend, parseLegendEntries, parseLegendOverlay } from "./chart/legend"
import { parseDataTable } from "./chart/dataTable"
import { parseDataLabels } from "./chart/dataLabels"
import { parseSeries } from "./chart/series"
import { parseAutoTitleDeleted } from "./chart/axis"
import {
  parseAxes,
  parseBarGrouping,
  parseDropLines,
  parseFirstSliceAng,
  parseGapWidth,
  parseHiLowLines,
  parseHoleSize,
  parseLineAreaGrouping,
  parseOverlap,
  parseScatterStyle,
  parseSerLines,
  parseShowLineMarkers,
  parseUpDownBarsGapWidth,
  parseVaryColors,
} from "./chart/plotArea"
import { childElements, findChild, findDescendant } from "./chart/util"
const CHART_KIND_TAGS: ReadonlyMap<string, ChartKind> = new Map([
  ["barChart", "bar"],
  ["bar3DChart", "bar3D"],
  ["lineChart", "line"],
  ["line3DChart", "line3D"],
  ["pieChart", "pie"],
  ["pie3DChart", "pie3D"],
  ["doughnutChart", "doughnut"],
  ["areaChart", "area"],
  ["area3DChart", "area3D"],
  ["scatterChart", "scatter"],
  ["bubbleChart", "bubble"],
  ["radarChart", "radar"],
  ["surfaceChart", "surface"],
  ["surface3DChart", "surface3D"],
  ["stockChart", "stock"],
  ["ofPieChart", "ofPie"],
])

export function parseChart(xml: string): Chart | undefined {
  const root = parseXml(xml)
  const chartSpace = root.local === "chartSpace" ? root : findDescendant(root, "chartSpace")
  if (!chartSpace) return undefined
  const chartEl = findChild(chartSpace, "chart")
  if (!chartEl) return { kinds: [], seriesCount: 0 }
  const out: Chart = { kinds: [], seriesCount: 0 }
  function set<K extends keyof Chart>(key: K, value: Chart[K] | undefined) {
    if (value !== undefined) out[key] = value
  }
  set("title", parseTitle(chartEl))
  parseTitleStyle(chartEl, out, "title")
  set("autoTitleDeleted", parseAutoTitleDeleted(chartEl))
  const plotArea = findChild(chartEl, "plotArea")
  if (plotArea) {
    let seriesCount = 0
    const series: ChartSeriesInfo[] = []
    let barGrouping: ChartBarGrouping | undefined
    let lineGrouping: ChartLineAreaGrouping | undefined
    let areaGrouping: ChartLineAreaGrouping | undefined
    let chartLevelLabels: ChartDataLabelsInfo | undefined
    let holeSize: number | undefined
    let gapWidth: number | undefined
    let overlap: number | undefined
    let firstSliceAng: number | undefined
    let varyColors: boolean | undefined
    let scatterStyle: ChartScatterStyle | undefined
    let dropLines: boolean | undefined
    let hiLowLines: boolean | undefined
    let serLines: boolean | undefined
    let upDownBars: boolean | undefined
    let upDownBarsGapWidth: number | undefined
    let showLineMarkers: boolean | undefined
    for (const child of childElements(plotArea)) {
      const kind = CHART_KIND_TAGS.get(child.local)
      if (!kind) continue
      if (!out.kinds.includes(kind)) out.kinds.push(kind)
      if (varyColors === undefined) {
        varyColors = parseVaryColors(child, kind)
      }
      if (barGrouping === undefined && (kind === "bar" || kind === "bar3D")) {
        barGrouping = parseBarGrouping(child)
      }
      if (gapWidth === undefined && (kind === "bar" || kind === "bar3D")) {
        gapWidth = parseGapWidth(child)
      }
      if (overlap === undefined && (kind === "bar" || kind === "bar3D")) {
        overlap = parseOverlap(child)
      }
      if (lineGrouping === undefined && (kind === "line" || kind === "line3D")) {
        lineGrouping = parseLineAreaGrouping(child)
      }
      if (areaGrouping === undefined && (kind === "area" || kind === "area3D")) {
        areaGrouping = parseLineAreaGrouping(child)
      }
      if (holeSize === undefined && kind === "doughnut") {
        holeSize = parseHoleSize(child)
      }
      if (
        firstSliceAng === undefined &&
        (kind === "pie" || kind === "pie3D" || kind === "doughnut" || kind === "ofPie")
      ) {
        firstSliceAng = parseFirstSliceAng(child)
      }
      if (scatterStyle === undefined && kind === "scatter") {
        scatterStyle = parseScatterStyle(child)
      }
      if (
        dropLines === undefined &&
        (kind === "line" || kind === "line3D" || kind === "area" || kind === "area3D")
      ) {
        dropLines = parseDropLines(child)
      }
      if (hiLowLines === undefined && (kind === "line" || kind === "line3D" || kind === "stock")) {
        hiLowLines = parseHiLowLines(child)
      }
      if (serLines === undefined && (kind === "bar" || kind === "ofPie")) {
        serLines = parseSerLines(child)
      }
      if (upDownBars === undefined && (kind === "line" || kind === "line3D" || kind === "stock")) {
        const udb = findChild(child, "upDownBars")
        if (udb !== undefined) {
          upDownBars = true
          upDownBarsGapWidth = parseUpDownBarsGapWidth(udb)
        }
      }
      if (showLineMarkers === undefined && kind === "line") {
        showLineMarkers = parseShowLineMarkers(child)
      }
      let localIndex = 0
      for (const ser of childElements(child)) {
        if (ser.local !== "ser") continue
        seriesCount++
        series.push(parseSeries(ser, kind, localIndex))
        localIndex++
      }
      if (chartLevelLabels === undefined) {
        const dLbls = findChild(child, "dLbls")
        if (dLbls) {
          const parsed = parseDataLabels(dLbls)
          if (parsed) chartLevelLabels = parsed
        }
      }
    }
    out.seriesCount = seriesCount
    if (series.length > 0) out.series = series
    set("barGrouping", barGrouping)
    set("lineGrouping", lineGrouping)
    set("areaGrouping", areaGrouping)
    if (chartLevelLabels) out.dataLabels = chartLevelLabels
    set("holeSize", holeSize)
    set("gapWidth", gapWidth)
    set("overlap", overlap)
    set("firstSliceAng", firstSliceAng)
    set("varyColors", varyColors)
    set("scatterStyle", scatterStyle)
    set("dropLines", dropLines)
    set("hiLowLines", hiLowLines)
    set("serLines", serLines)
    set("upDownBars", upDownBars)
    set("upDownBarsGapWidth", upDownBarsGapWidth)
    set("showLineMarkers", showLineMarkers)
    set("axes", parseAxes(plotArea))
    set("dataTable", parseDataTable(plotArea))
    set("plotAreaLayout", parseManualLayout(plotArea))
    parseShape(plotArea, out, "plotArea")
  }
  const legend = parseLegend(chartEl)
  set("legend", legend)
  if (legend !== undefined && legend !== false) {
    set("legendOverlay", parseLegendOverlay(chartEl))
    set("legendEntries", parseLegendEntries(chartEl))

    const el = findChild(chartEl, "legend")
    if (el) {
      parseRun(el, out, "legend")
      set("legendLayout", parseManualLayout(el))
      parseShape(el, out, "legend")
    }
  }
  set("dispBlanksAs", parseDispBlanksAs(chartEl))
  set("plotVisOnly", parsePlotVisOnly(chartEl))
  set("showDLblsOverMax", parseShowDLblsOverMax(chartEl))
  set("roundedCorners", parseRoundedCorners(chartSpace))
  set("style", parseStyle(chartSpace))
  set("lang", parseLang(chartSpace))
  set("date1904", parseDate1904(chartSpace))
  set("protection", parseProtection(chartSpace))
  set("view3D", parseView3D(chartEl))
  set("floorThickness", parseFloorThickness(chartEl))
  set("sideWallThickness", parseSideWallThickness(chartEl))
  set("backWallThickness", parseBackWallThickness(chartEl))
  parseShape(chartSpace, out, "chartSpace")
  return out
}

function parseDispBlanksAs(chartEl: XmlElement): ChartDisplayBlanksAs | undefined {
  const el = findChild(chartEl, "dispBlanksAs")
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  switch (raw) {
    case "zero":
      return "zero"
    case "span":
      return "span"
    case "gap":
      return undefined
    default:
      return undefined
  }
}

function parsePlotVisOnly(chartEl: XmlElement): boolean | undefined {
  const el = findChild(chartEl, "plotVisOnly")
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

function parseShowDLblsOverMax(chartEl: XmlElement): boolean | undefined {
  const el = findChild(chartEl, "showDLblsOverMax")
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

function parseRoundedCorners(chartSpace: XmlElement): boolean | undefined {
  const el = findChild(chartSpace, "roundedCorners")
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  switch (raw) {
    case "1":
    case "true":
      return true
    case "0":
    case "false":
      return undefined
    default:
      return undefined
  }
}

function parseStyle(chartSpace: XmlElement): number | undefined {
  const el = findChild(chartSpace, "style")
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  if (!/^\d+$/.test(raw)) return undefined
  const n = Number(raw)
  if (!Number.isInteger(n)) return undefined
  if (n < 1 || n > 48) return undefined
  return n
}

function parseLang(chartSpace: XmlElement): string | undefined {
  const el = findChild(chartSpace, "lang")
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  if (!/^[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8})*$/.test(raw)) return undefined
  return raw
}

function parseDate1904(chartSpace: XmlElement): boolean | undefined {
  const el = findChild(chartSpace, "date1904")
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  switch (raw) {
    case "1":
    case "true":
      return true
    case "0":
    case "false":
      return undefined
    default:
      return undefined
  }
}

function parseProtection(chartSpace: XmlElement): ChartProtection | undefined {
  const el = findChild(chartSpace, "protection")
  if (!el) return undefined
  const out: ChartProtection = {}
  const chartObject = parseProtectionFlag(el, "chartObject")
  if (chartObject !== undefined) out.chartObject = chartObject
  const data = parseProtectionFlag(el, "data")
  if (data !== undefined) out.data = data
  const formatting = parseProtectionFlag(el, "formatting")
  if (formatting !== undefined) out.formatting = formatting
  const selection = parseProtectionFlag(el, "selection")
  if (selection !== undefined) out.selection = selection
  const userInterface = parseProtectionFlag(el, "userInterface")
  if (userInterface !== undefined) out.userInterface = userInterface
  return out
}

function parseProtectionFlag(protection: XmlElement, local: string): boolean | undefined {
  const el = findChild(protection, local)
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  switch (raw) {
    case "1":
    case "true":
      return true
    case "0":
    case "false":
      return false
    default:
      return undefined
  }
}
