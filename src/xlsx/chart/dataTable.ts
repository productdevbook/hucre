import type { ChartColor, ChartDataTable, SheetChart } from "../../_types"
import type { XmlElement } from "../../xml/parser"
import { xmlElement } from "../../xml/writer"
import { parseShape, buildShape } from "./shape"
import { findChild, readBoolVal } from "./util"
import { parseRun, readRunField, buildTxPr } from "./title"
import { type Reader, type Fields, flag, readFields, writeFields } from "./fields"

const enabled = { ...flag, fallback: true }
const borders = {
  showHorzBorder: enabled,
  showVertBorder: enabled,
  showOutline: enabled,
  showKeys: enabled,
} satisfies Fields<ChartDataTable>

export function parseDataTable(plotArea: XmlElement): ChartDataTable | undefined {
  const el = findChild(plotArea, "dTable")
  if (!el) return undefined
  const out: ChartDataTable = {}
  readFields(el, borders, out)
  parseRun(el, out, "table")
  parseShape(el, out, "data")
  return out
}

export const parseDataTableBold: Reader<boolean> = (host) =>
  readRunField(host, "table", (style) => style.bold)
export const parseDataTableItalic: Reader<boolean> = (host) =>
  readRunField(host, "table", (style) => style.italic)
export const parseDataTableUnderline: Reader<boolean> = (host) =>
  readRunField(host, "table", (style) => style.underline)
export const parseDataTableStrikethrough: Reader<boolean> = (host) =>
  readRunField(host, "table", (style) => style.strikethrough)
export const parseDataTableFontFamily: Reader<string> = (host) =>
  readRunField(host, "table", (style) => style.fontFamily)
export const parseDataTableFontColor: Reader<ChartColor> = (host) =>
  readRunField(host, "table", (style) => style.color)
export const parseDataTableFontSize: Reader<number> = (host) =>
  readRunField(host, "table", (style) => style.fontSize)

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
  const children: string[] = []
  writeFields(children, borders, table)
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
