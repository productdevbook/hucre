import type { Chart, ChartKind, ChartSeriesInfo } from "../_types"
import { parseManualLayout } from "./chart/layout"
import { parseXml } from "../xml/parser"
import { readChartSettings } from "./chart/chartSpace"
import { parseShape, setDefined } from "./chart/shape"
import { wallFields, parseThickness, parseView3D } from "./chart/walls"
import { parseTitle, parseTitleStyle, parseRun } from "./chart/title"
import { parseLegend, parseLegendEntries, parseLegendOverlay } from "./chart/legend"
import { parseDataTable } from "./chart/dataTable"
import { parseSeries } from "./chart/series"
import { parseAutoTitleDeleted } from "./chart/axis"
import { parseAxes, readPlotOptions, storePlotOptions } from "./chart/plotArea"
import { findChild, findDescendant } from "./chart/util"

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
  const out: Chart = { kinds: [], seriesCount: 0 }
  if (!chartEl) return out
  setDefined(out, "title", parseTitle(chartEl))
  parseTitleStyle(chartEl, out, "title")
  setDefined(out, "autoTitleDeleted", parseAutoTitleDeleted(chartEl))
  const plotArea = findChild(chartEl, "plotArea")
  if (plotArea) {
    const series: ChartSeriesInfo[] = []
    const values: Partial<Chart> = {}
    for (const child of plotArea.children) {
      if (typeof child === "string") continue
      const kind = CHART_KIND_TAGS.get(child.local)
      if (!kind) continue
      if (!out.kinds.includes(kind)) out.kinds.push(kind)
      readPlotOptions(child, kind, values)
      let localIndex = 0
      for (const ser of child.children) {
        if (typeof ser === "string" || ser.local !== "ser") continue

        series.push(parseSeries(ser, kind, localIndex))
        localIndex++
      }
    }
    out.seriesCount = series.length
    if (series.length) out.series = series
    storePlotOptions(out, values)
    setDefined(out, "axes", parseAxes(plotArea))
    setDefined(out, "dataTable", parseDataTable(plotArea))
    setDefined(out, "plotAreaLayout", parseManualLayout(plotArea))
    parseShape(plotArea, out, "plotArea")
  }
  const legend = parseLegend(chartEl)
  setDefined(out, "legend", legend)
  if (legend !== undefined && legend !== false) {
    setDefined(out, "legendOverlay", parseLegendOverlay(chartEl))
    setDefined(out, "legendEntries", parseLegendEntries(chartEl))

    const el = findChild(chartEl, "legend")
    if (el) {
      parseRun(el, out, "legend")
      setDefined(out, "legendLayout", parseManualLayout(el))
      parseShape(el, out, "legend")
    }
  }
  readChartSettings(chartEl, chartSpace, out)
  setDefined(out, "view3D", parseView3D(chartEl))
  for (const { wall, key } of wallFields) setDefined(out, key, parseThickness(chartEl, wall))
  parseShape(chartSpace, out, "chartSpace")
  return out
}
