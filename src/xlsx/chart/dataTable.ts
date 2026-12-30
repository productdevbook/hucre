import type { ChartColor, ChartDataTable, SheetChart } from "../../_types"
import type { XmlElement } from "../../xml/parser"
import { xmlElement, xmlSelfClose } from "../../xml/writer"
import { parseShape, buildShape } from "./shape"
import { findChild, readBoolVal } from "./util"
import { parseRun, readRun, buildTxPr } from "./title"

export function parseDataTable(plotArea: XmlElement): ChartDataTable | undefined {
  const el = findChild(plotArea, "dTable")
  if (!el) return undefined
  const out: ChartDataTable = {}
  const showHorzBorder = parseDataTableFlag(el, "showHorzBorder")
  if (showHorzBorder !== undefined) out.showHorzBorder = showHorzBorder
  const showVertBorder = parseDataTableFlag(el, "showVertBorder")
  if (showVertBorder !== undefined) out.showVertBorder = showVertBorder
  const showOutline = parseDataTableFlag(el, "showOutline")
  if (showOutline !== undefined) out.showOutline = showOutline
  const showKeys = parseDataTableFlag(el, "showKeys")
  if (showKeys !== undefined) out.showKeys = showKeys

  parseRun(el, out, "table")
  parseShape(el, out, "data")
  return out
}

export function parseDataTableBold(dTable: XmlElement): boolean | undefined {
  return readRun(dTable, "table")?.bold
}

export function parseDataTableItalic(dTable: XmlElement): boolean | undefined {
  return readRun(dTable, "table")?.italic
}

export function parseDataTableUnderline(dTable: XmlElement): boolean | undefined {
  return readRun(dTable, "table")?.underline
}

export function parseDataTableStrikethrough(dTable: XmlElement): boolean | undefined {
  return readRun(dTable, "table")?.strikethrough
}

export function parseDataTableFontFamily(dTable: XmlElement): string | undefined {
  return readRun(dTable, "table")?.fontFamily
}

export function parseDataTableFontColor(dTable: XmlElement): ChartColor | undefined {
  return readRun(dTable, "table")?.color
}

export function parseDataTableFontSize(dTable: XmlElement): number | undefined {
  return readRun(dTable, "table")?.fontSize
}

export function parseDataTableFlag(dTable: XmlElement, local: string): boolean | undefined {
  return readBoolVal(findChild(dTable, local)?.attrs.val)
}

export function resolveDataTable(chart: SheetChart): ChartDataTable | undefined {
  if (chart.type === "pie" || chart.type === "doughnut") return undefined
  const raw = chart.dataTable
  if (raw === undefined || raw === false) return undefined
  return raw === true ? {} : raw
}

export function buildDataTable(table: ChartDataTable): string {
  const children: string[] = [
    xmlSelfClose("c:showHorzBorder", { val: table.showHorzBorder !== false ? 1 : 0 }),
    xmlSelfClose("c:showVertBorder", { val: table.showVertBorder !== false ? 1 : 0 }),
    xmlSelfClose("c:showOutline", { val: table.showOutline !== false ? 1 : 0 }),
    xmlSelfClose("c:showKeys", { val: table.showKeys !== false ? 1 : 0 }),
  ]

  const shape = buildShape(table, "data")
  if (shape) children.push(shape)
  const text = buildTxPr(table, "data")
  if (text) children.push(text)
  return xmlElement("c:dTable", undefined, children)
}

export function resolveCloneDataTable(
  sourceValue: ChartDataTable | undefined,
  override: ChartDataTable | boolean | null | undefined,
): ChartDataTable | boolean | undefined {
  if (override === undefined) {
    return sourceValue
  }
  if (override === null) {
    return undefined
  }
  if (override === false) {
    return undefined
  }
  return override
}
