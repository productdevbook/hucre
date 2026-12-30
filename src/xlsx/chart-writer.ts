import type { ChartDisplayBlanksAs, SheetChart, WriteChartKind } from "../_types"
import { xmlDocument, xmlElement, xmlSelfClose } from "../xml/writer"
import { buildShape } from "./chart/shape"
import { WALLS, buildThickness, buildView3D } from "./chart/walls"
import { buildLegend, resolveLegendPosition } from "./chart/legend"
import { buildTitle } from "./chart/title"
import { resolveAutoTitleDeleted } from "./chart/axis"
import { buildPlotArea } from "./chart/plotArea"
const NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
const NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
const NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
const NS_RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships"

export interface ChartWriteResult {
  chartXml: string
  chartRels: string
}

export function writeChart(chart: SheetChart, sheetName: string): ChartWriteResult {
  const showTitle = chart.showTitle ?? Boolean(chart.title)
  const legendPos = resolveLegendPosition(chart)
  const chartChildren: string[] = []
  if (showTitle && chart.title) {
    chartChildren.push(buildTitle(chart.title, chart, "title"))
  }
  chartChildren.push(
    xmlSelfClose("c:autoTitleDeleted", { val: resolveAutoTitleDeleted(chart) ? 1 : 0 }),
  )
  const view3DXml = buildView3D(chart.view3D)
  if (view3DXml !== undefined) {
    chartChildren.push(view3DXml)
  }
  for (const wall of WALLS) {
    const xml = buildThickness(wall, chart[`${wall}Thickness`])
    if (xml) chartChildren.push(xml)
  }
  chartChildren.push(buildPlotArea(chart, sheetName))
  if (legendPos) chartChildren.push(buildLegend(legendPos, chart))
  chartChildren.push(xmlSelfClose("c:plotVisOnly", { val: resolvePlotVisOnly(chart) ? 1 : 0 }))
  chartChildren.push(xmlSelfClose("c:dispBlanksAs", { val: resolveDispBlanksAs(chart) }))
  chartChildren.push(
    xmlSelfClose("c:showDLblsOverMax", { val: resolveShowDLblsOverMax(chart) ? 1 : 0 }),
  )
  const chartElement = xmlElement("c:chart", undefined, chartChildren)
  const chartSpaceChildren: string[] = []
  if (resolveDate1904(chart)) {
    chartSpaceChildren.push(xmlSelfClose("c:date1904", { val: 1 }))
  }
  const langVal = resolveLang(chart)
  if (langVal !== undefined) {
    chartSpaceChildren.push(xmlSelfClose("c:lang", { val: langVal }))
  }
  chartSpaceChildren.push(
    xmlSelfClose("c:roundedCorners", { val: resolveRoundedCorners(chart) ? 1 : 0 }),
  )
  const styleVal = resolveStyle(chart)
  if (styleVal !== undefined) {
    chartSpaceChildren.push(xmlSelfClose("c:style", { val: styleVal }))
  }
  const protection = resolveProtection(chart)
  if (protection !== undefined) {
    chartSpaceChildren.push(buildProtection(protection))
  }
  chartSpaceChildren.push(chartElement)
  const chartSpaceSpPrXml = buildShape(chart, "chartSpace")
  if (chartSpaceSpPrXml !== undefined) {
    chartSpaceChildren.push(chartSpaceSpPrXml)
  }
  const chartXml = xmlDocument(
    "c:chartSpace",
    {
      "xmlns:c": NS_C,
      "xmlns:a": NS_A,
      "xmlns:r": NS_R,
    },
    chartSpaceChildren,
  )
  const chartRels = xmlDocument("Relationships", { xmlns: NS_RELATIONSHIPS }, [])
  return { chartXml, chartRels }
}

function resolveProtection(chart: SheetChart):
  | {
      chartObject: boolean
      data: boolean
      formatting: boolean
      selection: boolean
      userInterface: boolean
    }
  | undefined {
  const raw = chart.protection
  if (raw === undefined || raw === false) return undefined
  if (raw === true) {
    return {
      chartObject: false,
      data: false,
      formatting: false,
      selection: false,
      userInterface: false,
    }
  }
  return {
    chartObject: raw.chartObject === true,
    data: raw.data === true,
    formatting: raw.formatting === true,
    selection: raw.selection === true,
    userInterface: raw.userInterface === true,
  }
}

function buildProtection(protection: {
  chartObject: boolean
  data: boolean
  formatting: boolean
  selection: boolean
  userInterface: boolean
}): string {
  return xmlElement("c:protection", undefined, [
    xmlSelfClose("c:chartObject", { val: protection.chartObject ? 1 : 0 }),
    xmlSelfClose("c:data", { val: protection.data ? 1 : 0 }),
    xmlSelfClose("c:formatting", { val: protection.formatting ? 1 : 0 }),
    xmlSelfClose("c:selection", { val: protection.selection ? 1 : 0 }),
    xmlSelfClose("c:userInterface", { val: protection.userInterface ? 1 : 0 }),
  ])
}
const DISP_BLANKS_AS_VALUES: ReadonlySet<ChartDisplayBlanksAs> = new Set(["gap", "zero", "span"])

function resolveDispBlanksAs(chart: SheetChart): ChartDisplayBlanksAs {
  const raw = chart.dispBlanksAs
  if (raw && DISP_BLANKS_AS_VALUES.has(raw)) return raw
  return "gap"
}

function resolvePlotVisOnly(chart: SheetChart): boolean {
  if (typeof chart.plotVisOnly === "boolean") return chart.plotVisOnly
  return true
}

function resolveShowDLblsOverMax(chart: SheetChart): boolean {
  if (typeof chart.showDLblsOverMax === "boolean") return chart.showDLblsOverMax
  return true
}

function resolveRoundedCorners(chart: SheetChart): boolean {
  if (typeof chart.roundedCorners === "boolean") return chart.roundedCorners
  return false
}

function resolveStyle(chart: SheetChart): number | undefined {
  const raw = chart.style
  if (typeof raw !== "number") return undefined
  if (!Number.isInteger(raw)) return undefined
  if (raw < 1 || raw > 48) return undefined
  return raw
}

function resolveDate1904(chart: SheetChart): boolean {
  return chart.date1904 === true
}

function resolveLang(chart: SheetChart): string | undefined {
  const raw = chart.lang
  if (typeof raw !== "string") return undefined
  if (!/^[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8})*$/.test(raw)) return undefined
  return raw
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
