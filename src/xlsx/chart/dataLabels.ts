import type { ChartColor, ChartDataLabels, ChartDataLabelsInfo, WriteChartKind } from "../../_types"
import type { XmlElement } from "../../xml/parser"
import { xmlElement, xmlEscape } from "../../xml/writer"
import { parseShape, buildShape } from "./shape"
import { elementText, findChild, readBoolAttr } from "./util"
import { parseRun, readRunField, buildTxPr } from "./title"
import type { SheetChart } from "../../_types"
import { parseNumberFormat, buildNumberFormat } from "./numberFormat"
import { type Reader, chartValue, choice, readFields, writeFields, type Fields } from "./fields"

const truthy = {
  read: (v: string) => (v === "1" || v.toLowerCase() === "true" ? true : undefined),
  normalize: Boolean,
}

const flags = {
  showLegendKey: { ...truthy, normalize: (v: unknown) => v === true },
  showValue: { ...truthy, tag: "showVal" },
  showCategoryName: { ...truthy, tag: "showCatName" },
  showSeriesName: { ...truthy, tag: "showSerName" },
  showPercent: truthy,
} satisfies Fields<ChartDataLabels>
const labelFields = {
  position: {
    ...choice("t", "b", "l", "r", "ctr", "inEnd", "inBase", "outEnd", "bestFit"),
    tag: "dLblPos",
  },
  ...flags,
}

export function parseDataLabels(el: XmlElement): ChartDataLabelsInfo | undefined {
  const deleteEl = findChild(el, "delete")
  if (deleteEl && readBoolAttr(deleteEl) === true) return undefined
  const out: ChartDataLabelsInfo = {}
  readFields(el, labelFields, out)
  const sep = findChild(el, "separator")
  if (sep) {
    const text = elementText(sep)
    if (text.length > 0) out.separator = text
  }
  const numFmt = parseNumberFormat(el, truthy.read)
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

export const parseDataLabelsFontSize: Reader<number> = (host) =>
  readRunField(host, "data", (style) => style.fontSize)
export const parseDataLabelsFontColor: Reader<ChartColor> = (host) =>
  readRunField(host, "data", (style) => style.color)
export const parseDataLabelsBold: Reader<boolean> = (host) =>
  readRunField(host, "data", (style) => style.bold)
export const parseDataLabelsItalic: Reader<boolean> = (host) =>
  readRunField(host, "data", (style) => style.italic)
export const parseDataLabelsUnderline: Reader<boolean> = (host) =>
  readRunField(host, "data", (style) => style.underline)
export const parseDataLabelsStrikethrough: Reader<boolean> = (host) =>
  readRunField(host, "data", (style) => style.strikethrough)
export const parseDataLabelsFontFamily: Reader<string> = (host) =>
  readRunField(host, "data", (style) => style.fontFamily)

export function buildSeriesDataLabels(
  seriesDLbls: ChartDataLabels | false | undefined,
  chartDLbls: ChartDataLabels | undefined,
  chartType: WriteChartKind,
): string | undefined {
  if (seriesDLbls === false) {
    return xmlElement("c:dLbls", undefined, [
      xmlElement("c:dLbl", undefined, [chartValue("idx", 0), chartValue("delete", 1)]),
      chartValue("delete", 1),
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
  buildNumberFormat(children, dl.numberFormat)
  const spPrXml = buildShape(dl, "data")
  if (spPrXml) children.push(spPrXml)
  const txPrXml = buildTxPr(dl, "data")
  if (txPrXml !== undefined) {
    children.push(txPrXml)
  }
  if (dl.position) {
    children.push(chartValue("dLblPos", dl.position))
  }
  writeFields(children, flags, dl)
  children.push(chartValue("showBubbleSize", 0))
  if (dl.separator !== undefined) {
    children.push(xmlElement("c:separator", undefined, xmlEscape(dl.separator)))
  }
  if ((chartType === "pie" || chartType === "doughnut") && dl.showLeaderLines === false) {
    children.push(chartValue("showLeaderLines", 0))
  }
  return xmlElement("c:dLbls", undefined, children)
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
