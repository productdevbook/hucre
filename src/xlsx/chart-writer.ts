import { chartValue } from "./chart/fields"
import type { SheetChart, WriteChartKind } from "../_types"
import { xmlDocument, xmlDeclaration } from "../xml/writer"
import { writeChartSettings } from "./chart/chartSpace"
import { buildShape } from "./chart/shape"
import { wallFields, buildThickness, buildView3D } from "./chart/walls"
import { buildLegend, resolveLegendPosition } from "./chart/legend"
import { buildTitle } from "./chart/title"
import { resolveAutoTitleDeleted } from "./chart/axis"
import { buildPlotArea } from "./chart/plotArea"

const NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
const NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
const NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
const NS_RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships"

const chartStart =
  xmlDeclaration() + `<c:chartSpace xmlns:c="${NS_C}" xmlns:a="${NS_A}" xmlns:r="${NS_R}">`
const chartRels = xmlDocument("Relationships", { xmlns: NS_RELATIONSHIPS }, [])

export interface ChartWriteResult {
  /** Chart part XML, including the XML declaration. */
  chartXml: string
  /** Relationship part for the generated chart. */
  chartRels: string
}

export function writeChart(chart: SheetChart, sheetName: string): ChartWriteResult {
  const showTitle = chart.showTitle ?? Boolean(chart.title)
  const legendPos = resolveLegendPosition(chart)
  const chartChildren: string[] = []
  if (showTitle && chart.title) {
    chartChildren.push(buildTitle(chart.title, chart, "title"))
  }
  chartChildren.push(chartValue("autoTitleDeleted", resolveAutoTitleDeleted(chart) ? 1 : 0))
  const view3DXml = buildView3D(chart.view3D)
  if (view3DXml !== undefined) {
    chartChildren.push(view3DXml)
  }
  for (const { wall, key } of wallFields) {
    const xml = buildThickness(wall, chart[key])
    if (xml) chartChildren.push(xml)
  }
  chartChildren.push(buildPlotArea(chart, sheetName))
  if (legendPos) chartChildren.push(buildLegend(legendPos, chart))
  const chartSpaceChildren: string[] = []
  writeChartSettings(chart, chartChildren, chartSpaceChildren)
  const shape = buildShape(chart, "chartSpace") ?? ""
  const chartXml =
    chartStart +
    chartSpaceChildren.join("") +
    "<c:chart>" +
    chartChildren.join("") +
    "</c:chart>" +
    shape +
    "</c:chartSpace>"
  return { chartXml, chartRels }
}

export function chartKindElement(kind: WriteChartKind): string {
  switch (kind) {
    case "bar":
    case "column":
      return "c:barChart"
    case "line":
      return "c:lineChart"
    case "pie":
      return "c:pieChart"
    case "doughnut":
      return "c:doughnutChart"
    case "scatter":
      return "c:scatterChart"
    case "area":
      return "c:areaChart"
  }
}
