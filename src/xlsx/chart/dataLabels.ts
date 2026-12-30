import type {
  ChartAxisNumberFormat,
  ChartColor,
  ChartDataLabels,
  ChartDataLabelPosition,
  ChartDataLabelsInfo,
  WriteChartKind,
} from "../../_types"
import type { XmlElement } from "../../xml/parser"
import { xmlElement, xmlEscape, xmlSelfClose } from "../../xml/writer"
import { parseShape, buildShape } from "./shape"
import { elementText, findChild, readBoolAttr } from "./util"
import { parseRun, readRun, buildTxPr } from "./title"
import type { SheetChart } from "../../_types"
const VALID_DLBL_POSITIONS: ReadonlySet<ChartDataLabelPosition> = new Set([
  "t",
  "b",
  "l",
  "r",
  "ctr",
  "inEnd",
  "inBase",
  "outEnd",
  "bestFit",
])

export function parseDataLabels(el: XmlElement): ChartDataLabelsInfo | undefined {
  const deleteEl = findChild(el, "delete")
  if (deleteEl && readBoolAttr(deleteEl) === true) return undefined
  const out: ChartDataLabelsInfo = {}
  const pos = findChild(el, "dLblPos")
  if (pos) {
    const val = pos.attrs.val
    if (typeof val === "string" && VALID_DLBL_POSITIONS.has(val as ChartDataLabelPosition)) {
      out.position = val as ChartDataLabelPosition
    }
  }
  const showLeg = findChild(el, "showLegendKey")
  if (showLeg && readBoolAttr(showLeg) === true) out.showLegendKey = true
  const showVal = findChild(el, "showVal")
  if (showVal && readBoolAttr(showVal) === true) out.showValue = true
  const showCat = findChild(el, "showCatName")
  if (showCat && readBoolAttr(showCat) === true) out.showCategoryName = true
  const showSer = findChild(el, "showSerName")
  if (showSer && readBoolAttr(showSer) === true) out.showSeriesName = true
  const showPct = findChild(el, "showPercent")
  if (showPct && readBoolAttr(showPct) === true) out.showPercent = true
  const sep = findChild(el, "separator")
  if (sep) {
    const text = elementText(sep)
    if (text.length > 0) out.separator = text
  }
  const numFmt = parseDataLabelsNumberFormat(el)
  if (numFmt) out.numberFormat = numFmt
  const showLeader = findChild(el, "showLeaderLines")
  if (showLeader) {
    const v = showLeader.attrs.val
    if (typeof v === "string" && (v === "0" || v.toLowerCase() === "false")) {
      out.showLeaderLines = false
    }
  }

  parseRun(el, out, "data")
  parseShape(el, out, "data")
  return Object.keys(out).length ? out : undefined
}

export function parseDataLabelsFontSize(dLbls: XmlElement): number | undefined {
  return readRun(dLbls, "data")?.fontSize
}

export function parseDataLabelsFontColor(dLbls: XmlElement): ChartColor | undefined {
  return readRun(dLbls, "data")?.color
}

export function parseDataLabelsBold(dLbls: XmlElement): boolean | undefined {
  return readRun(dLbls, "data")?.bold
}

export function parseDataLabelsItalic(dLbls: XmlElement): boolean | undefined {
  return readRun(dLbls, "data")?.italic
}

export function parseDataLabelsUnderline(dLbls: XmlElement): boolean | undefined {
  return readRun(dLbls, "data")?.underline
}

export function parseDataLabelsStrikethrough(dLbls: XmlElement): boolean | undefined {
  return readRun(dLbls, "data")?.strikethrough
}

export function parseDataLabelsFontFamily(dLbls: XmlElement): string | undefined {
  return readRun(dLbls, "data")?.fontFamily
}

function parseDataLabelsNumberFormat(el: XmlElement): ChartAxisNumberFormat | undefined {
  const numFmt = findChild(el, "numFmt")
  if (!numFmt) return undefined
  const formatCode = numFmt.attrs.formatCode
  if (typeof formatCode !== "string" || formatCode.length === 0) return undefined
  const out: ChartAxisNumberFormat = { formatCode }
  const sourceLinked = numFmt.attrs.sourceLinked
  if (typeof sourceLinked === "string") {
    if (sourceLinked === "1" || sourceLinked.toLowerCase() === "true") {
      out.sourceLinked = true
    }
  }
  return out
}

export function buildSeriesDataLabels(
  seriesDLbls: ChartDataLabels | false | undefined,
  chartDLbls: ChartDataLabels | undefined,
  chartType: WriteChartKind,
): string | undefined {
  if (seriesDLbls === false) {
    return xmlElement("c:dLbls", undefined, [
      xmlElement("c:dLbl", undefined, [
        xmlSelfClose("c:idx", { val: 0 }),
        xmlSelfClose("c:delete", { val: 1 }),
      ]),
      xmlSelfClose("c:delete", { val: 1 }),
    ])
  }
  if (seriesDLbls) {
    return buildDataLabelsBody(seriesDLbls, chartType)
  }
  void chartDLbls
  return undefined
}

export function buildChartLevelDataLabels(chart: SheetChart): string | undefined {
  if (!chart.dataLabels) return undefined
  return buildDataLabelsBody(chart.dataLabels, chart.type)
}

export function buildDataLabelsBody(dl: ChartDataLabels, chartType: WriteChartKind): string {
  const children: string[] = []
  const numFmt = resolveDataLabelsNumberFormat(dl.numberFormat)
  if (numFmt) {
    children.push(
      xmlSelfClose("c:numFmt", {
        formatCode: numFmt.formatCode,
        sourceLinked: numFmt.sourceLinked === true ? 1 : 0,
      }),
    )
  }

  const spPrXml = buildShape(dl, "data")
  if (spPrXml) children.push(spPrXml)
  const txPrXml = buildTxPr(dl, "data")
  if (txPrXml !== undefined) {
    children.push(txPrXml)
  }
  if (dl.position) {
    children.push(xmlSelfClose("c:dLblPos", { val: dl.position }))
  }
  children.push(xmlSelfClose("c:showLegendKey", { val: dl.showLegendKey === true ? 1 : 0 }))
  children.push(xmlSelfClose("c:showVal", { val: dl.showValue ? 1 : 0 }))
  children.push(xmlSelfClose("c:showCatName", { val: dl.showCategoryName ? 1 : 0 }))
  children.push(xmlSelfClose("c:showSerName", { val: dl.showSeriesName ? 1 : 0 }))
  children.push(xmlSelfClose("c:showPercent", { val: dl.showPercent ? 1 : 0 }))
  children.push(xmlSelfClose("c:showBubbleSize", { val: 0 }))
  if (dl.separator !== undefined) {
    children.push(xmlElement("c:separator", undefined, xmlEscape(dl.separator)))
  }
  if ((chartType === "pie" || chartType === "doughnut") && dl.showLeaderLines === false) {
    children.push(xmlSelfClose("c:showLeaderLines", { val: 0 }))
  }
  return xmlElement("c:dLbls", undefined, children)
}

function resolveDataLabelsNumberFormat(
  value: ChartAxisNumberFormat | undefined,
): ChartAxisNumberFormat | undefined {
  if (!value) return undefined
  const formatCode = value.formatCode
  if (typeof formatCode !== "string" || formatCode.length === 0) return undefined
  const out: ChartAxisNumberFormat = { formatCode }
  if (value.sourceLinked === true) out.sourceLinked = true
  return out
}

export function resolveChartDataLabels(
  sourceLabels: ChartDataLabelsInfo | undefined,
  override: ChartDataLabels | null | undefined,
): ChartDataLabels | undefined {
  return resolveSeriesDataLabels(sourceLabels, override)
}

export function resolveSeriesDataLabels(
  source: ChartDataLabelsInfo | undefined,
  override: ChartDataLabels | null | undefined,
): ChartDataLabels | undefined
export function resolveSeriesDataLabels(
  source: ChartDataLabelsInfo | undefined,
  override: ChartDataLabels | false | null | undefined,
): ChartDataLabels | false | undefined
export function resolveSeriesDataLabels(
  sourceLabels: ChartDataLabelsInfo | undefined,
  override: ChartDataLabels | false | null | undefined,
): ChartDataLabels | false | undefined {
  if (override === undefined) {
    return sourceLabels ? { ...sourceLabels } : undefined
  }
  if (override === null) return undefined
  return override
}
