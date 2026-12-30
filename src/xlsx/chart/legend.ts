import { type Reader, chartValue } from "./fields"
import type {
  Chart,
  ChartBorderDash,
  ChartColor,
  ChartLegendEntry,
  ChartLegendPosition,
  ChartLineCap,
  ChartLineCompound,
  ChartManualLayout,
  SheetChart,
} from "../../_types"
import type { XmlElement } from "../../xml/parser"
import { xmlElement } from "../../xml/writer"
import { parseShape, buildShape, setDefined } from "./shape"
import { buildManualLayout, normalizeManualLayout, parseManualLayout } from "./layout"
import { findChild, readBoolVal } from "./util"
import { parseOverlay, parseRun, readRunField, buildTxPr, cloneRun } from "./title"

export type LegendPos = "t" | "b" | "l" | "r" | "tr"

export interface ResolvedLegendEntry extends ChartLegendEntry {
  delete: boolean
}

const positions = new Map<ChartLegendPosition, LegendPos>([
  ["top", "t"],
  ["bottom", "b"],
  ["left", "l"],
  ["right", "r"],
  ["topRight", "tr"],
])
const positionNames = new Map<string, ChartLegendPosition>()
for (const [name, token] of positions) positionNames.set(token, name)

export function readLegend(chartEl: XmlElement, out: Chart): void {
  const legend = findChild(chartEl, "legend")
  if (!legend) return
  const position = legendPosition(legend)
  if (position === undefined) return
  out.legend = position
  if (position === false) return
  setDefined(out, "legendOverlay", parseOverlay(legend))
  setDefined(out, "legendEntries", legendEntries(legend))
  parseRun(legend, out, "legend")
  setDefined(out, "legendLayout", parseManualLayout(legend))
  parseShape(legend, out, "legend")
}

export function parseLegend(chartEl: XmlElement): false | ChartLegendPosition | undefined {
  const legend = findChild(chartEl, "legend")
  return legend && legendPosition(legend)
}

function legendPosition(legend: XmlElement) {
  const del = findChild(legend, "delete")
  if (del && readBoolVal(del.attrs.val) === true) return false
  return positionNames.get(findChild(legend, "legendPos")?.attrs.val ?? "r")
}

export function parseLegendOverlay(chartEl: XmlElement): boolean | undefined {
  const legend = findChild(chartEl, "legend")
  return legend && parseOverlay(legend)
}

export function parseLegendEntries(chartEl: XmlElement): ChartLegendEntry[] | undefined {
  const legend = findChild(chartEl, "legend")
  return legend && legendEntries(legend)
}

function legendEntries(legend: XmlElement) {
  let seen: Set<number> | undefined
  let out: ChartLegendEntry[] | undefined
  for (const child of legend.children) {
    if (typeof child === "string" || child.local !== "legendEntry") continue
    const idxEl = findChild(child, "idx")
    if (!idxEl) continue
    const raw = idxEl.attrs.val
    if (typeof raw !== "string") continue
    const idx = Number.parseInt(raw, 10)
    if (!Number.isFinite(idx) || idx < 0) continue
    seen ??= new Set()
    if (seen.has(idx)) continue
    seen.add(idx)
    const deleteEl = findChild(child, "delete")
    const deleteFlag = deleteEl !== undefined ? readBoolVal(deleteEl.attrs.val) === true : false
    const entry: ChartLegendEntry = { idx, delete: deleteFlag }
    parseRun(child, entry, "entry")
    out ??= []
    out.push(entry)
  }
  return out
}

export const parseLegendFontSize: Reader<number> = (host) =>
  readRunField(host, "legend", "fontSize")
export const parseLegendBold: Reader<boolean> = (host) => readRunField(host, "legend", "bold")
export const parseLegendItalic: Reader<boolean> = (host) => readRunField(host, "legend", "italic")
export const parseLegendUnderline: Reader<boolean> = (host) =>
  readRunField(host, "legend", "underline")
export const parseLegendStrikethrough: Reader<boolean> = (host) =>
  readRunField(host, "legend", "strikethrough")
export const parseLegendFontColor: Reader<ChartColor> = (host) =>
  readRunField(host, "legend", "color")
export const parseLegendFontFamily: Reader<string> = (host) =>
  readRunField(host, "legend", "fontFamily")

export function parseLegendLayout(chartEl: XmlElement): ChartManualLayout | undefined {
  const legend = findChild(chartEl, "legend")
  if (!legend) return undefined
  return parseManualLayout(legend)
}

function legendShape(chart: XmlElement) {
  const legend = findChild(chart, "legend")
  if (!legend) return undefined
  const out: Partial<SheetChart> = {}
  parseShape(legend, out, "legend")
  return out
}

export const parseLegendFillColor: Reader<ChartColor> = (host) => legendShape(host)?.legendFillColor
export const parseLegendBorderColor: Reader<ChartColor> = (host) =>
  legendShape(host)?.legendBorderColor
export const parseLegendBorderWidth: Reader<number> = (host) => legendShape(host)?.legendBorderWidth
export const parseLegendBorderDash: Reader<ChartBorderDash> = (host) =>
  legendShape(host)?.legendBorderDash
export const parseLegendBorderCap: Reader<ChartLineCap> = (host) =>
  legendShape(host)?.legendBorderCap
export const parseLegendBorderCompound: Reader<ChartLineCompound> = (host) =>
  legendShape(host)?.legendBorderCompound

export function resolveLegendPosition(chart: SheetChart): LegendPos | null {
  if (chart.legend === false) return null
  if (chart.legend === undefined) {
    return chart.type === "scatter" ? "b" : "r"
  }
  return positions.get(chart.legend) ?? null
}

export function buildLegend(pos: LegendPos, chart: SheetChart): string {
  const entries = resolveLegendEntries(chart)
  const children: string[] = [chartValue("legendPos", pos)]
  for (const entry of entries) {
    const entryChildren: string[] = [
      chartValue("idx", entry.idx),
      chartValue("delete", entry.delete ? 1 : 0),
    ]
    const tx = buildTxPr(entry, "entry")
    if (tx) entryChildren.push(tx)
    children.push(xmlElement("c:legendEntry", undefined, entryChildren))
  }
  const layout = buildManualLayout(normalizeManualLayout(chart.legendLayout))
  if (layout) children.push(layout)
  children.push(chartValue("overlay", chart.legendOverlay === true ? 1 : 0))
  const shape = buildShape(chart, "legend")
  if (shape) children.push(shape)
  const text = buildTxPr(chart, "legend")
  if (text) children.push(text)
  return xmlElement("c:legend", undefined, children)
}

export function resolveLegendEntries(chart: SheetChart): ResolvedLegendEntry[] {
  const raw = chart.legendEntries
  if (!Array.isArray(raw) || raw.length === 0) return []
  const byIdx = new Map<number, ResolvedLegendEntry>()
  for (const entry of raw) {
    if (!entry || typeof entry !== "object") continue
    const idx = entry.idx
    if (typeof idx !== "number" || !Number.isFinite(idx)) continue
    if (!Number.isInteger(idx) || idx < 0) continue
    const resolved: ResolvedLegendEntry = { idx, delete: entry.delete === true }
    cloneRun(entry, undefined, resolved, "entry")
    byIdx.set(idx, resolved)
  }
  return Array.from(byIdx.values()).sort((a, b) => a.idx - b.idx)
}

export function resolveCloneLegendEntries(
  sourceValue: ChartLegendEntry[] | undefined,
  override: ChartLegendEntry[] | null | undefined,
): ChartLegendEntry[] | undefined {
  if (override === undefined) {
    if (!sourceValue || sourceValue.length === 0) return undefined
    return sourceValue.map((entry) => ({ ...entry }))
  }
  if (override === null) return undefined
  if (!Array.isArray(override) || override.length === 0) return undefined
  return override.map((entry) => ({ ...entry }))
}
