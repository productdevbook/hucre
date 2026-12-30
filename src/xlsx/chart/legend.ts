import type {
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
import { xmlElement, xmlSelfClose } from "../../xml/writer"
import { parseShape, buildShape } from "./shape"
import { buildManualLayout, normalizeManualLayout, parseManualLayout } from "./layout"
import { childElements, findChild, readBoolVal } from "./util"
import { parseOverlay, parseRun, readRun, buildTxPr, cloneRun } from "./title"

export type LegendPos = "t" | "b" | "l" | "r" | "tr"

export interface ResolvedLegendEntry extends ChartLegendEntry {
  delete: boolean
}

export function parseLegend(chartEl: XmlElement): false | ChartLegendPosition | undefined {
  const legend = findChild(chartEl, "legend")
  if (!legend) return undefined
  const del = findChild(legend, "delete")
  if (del && readBoolVal(del.attrs.val) === true) return false
  const pos = findChild(legend, "legendPos")
  if (!pos) {
    return "right"
  }
  const val = pos.attrs.val
  if (typeof val !== "string") return "right"
  switch (val) {
    case "t":
      return "top"
    case "b":
      return "bottom"
    case "l":
      return "left"
    case "r":
      return "right"
    case "tr":
      return "topRight"
    default:
      return undefined
  }
}

export function parseLegendOverlay(chartEl: XmlElement): boolean | undefined {
  const legend = findChild(chartEl, "legend")
  return legend && parseOverlay(legend)
}

export function parseLegendEntries(chartEl: XmlElement): ChartLegendEntry[] | undefined {
  const legend = findChild(chartEl, "legend")
  if (!legend) return undefined
  const seen = new Set<number>()
  const out: ChartLegendEntry[] = []
  for (const child of childElements(legend)) {
    if (child.local !== "legendEntry") continue
    const idxEl = findChild(child, "idx")
    if (!idxEl) continue
    const raw = idxEl.attrs.val
    if (typeof raw !== "string") continue
    const idx = Number.parseInt(raw, 10)
    if (!Number.isFinite(idx) || idx < 0) continue
    if (seen.has(idx)) continue
    seen.add(idx)
    const deleteEl = findChild(child, "delete")
    const deleteFlag = deleteEl !== undefined ? readBoolVal(deleteEl.attrs.val) === true : false
    const entry: ChartLegendEntry = { idx, delete: deleteFlag }
    parseRun(child, entry, "entry")
    out.push(entry)
  }
  return out.length ? out : undefined
}

function legendRun(chartEl: XmlElement) {
  const legend = findChild(chartEl, "legend")
  return legend && readRun(legend, "legend")
}

export function parseLegendFontSize(chartEl: XmlElement): number | undefined {
  return legendRun(chartEl)?.fontSize
}

export function parseLegendBold(chartEl: XmlElement): boolean | undefined {
  return legendRun(chartEl)?.bold
}

export function parseLegendItalic(chartEl: XmlElement): boolean | undefined {
  return legendRun(chartEl)?.italic
}

export function parseLegendUnderline(chartEl: XmlElement): boolean | undefined {
  return legendRun(chartEl)?.underline
}

export function parseLegendStrikethrough(chartEl: XmlElement): boolean | undefined {
  return legendRun(chartEl)?.strikethrough
}

export function parseLegendFontColor(chartEl: XmlElement): ChartColor | undefined {
  return legendRun(chartEl)?.color
}

export function parseLegendFontFamily(chartEl: XmlElement): string | undefined {
  return legendRun(chartEl)?.fontFamily
}

export function parseLegendLayout(chartEl: XmlElement): ChartManualLayout | undefined {
  const legend = findChild(chartEl, "legend")
  if (!legend) return undefined
  return parseManualLayout(legend)
}

function legendShape(chartEl: XmlElement): Partial<SheetChart> {
  const legend = findChild(chartEl, "legend")
  const out: Partial<SheetChart> = {}
  if (legend) parseShape(legend, out, "legend")
  return out
}

export function parseLegendFillColor(chartEl: XmlElement): ChartColor | undefined {
  return legendShape(chartEl).legendFillColor
}

export function parseLegendBorderColor(chartEl: XmlElement): ChartColor | undefined {
  return legendShape(chartEl).legendBorderColor
}

export function parseLegendBorderWidth(chartEl: XmlElement): number | undefined {
  return legendShape(chartEl).legendBorderWidth
}

export function parseLegendBorderDash(chartEl: XmlElement): ChartBorderDash | undefined {
  return legendShape(chartEl).legendBorderDash
}

export function parseLegendBorderCap(chartEl: XmlElement): ChartLineCap | undefined {
  return legendShape(chartEl).legendBorderCap
}

export function parseLegendBorderCompound(chartEl: XmlElement): ChartLineCompound | undefined {
  return legendShape(chartEl).legendBorderCompound
}

export function resolveLegendPosition(chart: SheetChart): LegendPos | null {
  if (chart.legend === false) return null
  if (chart.legend === undefined) {
    return chart.type === "scatter" ? "b" : "r"
  }
  switch (chart.legend) {
    case "top":
      return "t"
    case "bottom":
      return "b"
    case "left":
      return "l"
    case "right":
      return "r"
    case "topRight":
      return "tr"
  }
}

export function buildLegend(pos: LegendPos, chart: SheetChart): string {
  const entries = resolveLegendEntries(chart)
  const children: string[] = [xmlSelfClose("c:legendPos", { val: pos })]
  for (const entry of entries) {
    const entryChildren: string[] = [
      xmlSelfClose("c:idx", { val: entry.idx }),
      xmlSelfClose("c:delete", { val: entry.delete ? 1 : 0 }),
    ]
    const tx = buildTxPr(entry, "entry")
    if (tx) entryChildren.push(tx)
    children.push(xmlElement("c:legendEntry", undefined, entryChildren))
  }
  const layout = buildManualLayout(normalizeManualLayout(chart.legendLayout))
  if (layout) children.push(layout)
  children.push(xmlSelfClose("c:overlay", { val: chart.legendOverlay === true ? 1 : 0 }))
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
