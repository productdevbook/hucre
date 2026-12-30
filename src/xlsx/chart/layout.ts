import type { ChartManualLayout } from "./types"
import type { XmlElement } from "../../xml/parser"
import { findChild } from "./util"
import { xmlElement } from "../../xml/writer"
import { chartValue, cloneFields, readFields } from "./fields"

export type ResolvedManualLayout = ChartManualLayout

export function normalizeLayoutCoordinate(raw: unknown): number | undefined {
  return typeof raw === "number" && raw >= 0 && raw <= 1 ? raw : undefined
}

const coordinate = {
  read: (raw: string) => (raw.trim() ? normalizeLayoutCoordinate(Number(raw)) : undefined),
  normalize: normalizeLayoutCoordinate,
}

const axes = ["x", "y", "w", "h"] as const
const coordinates = { x: coordinate, y: coordinate, w: coordinate, h: coordinate }

export function readLayoutCoordinate(el: XmlElement | undefined): number | undefined {
  const raw = el?.attrs.val
  return raw === undefined ? undefined : coordinate.read(raw)
}

export function parseManualLayout(parent: XmlElement): ChartManualLayout | undefined {
  const layout = findChild(parent, "layout")
  const manual = layout && findChild(layout, "manualLayout")
  if (!manual) return undefined
  const out: ChartManualLayout = {}
  readFields(manual, coordinates, out)
  return Object.keys(out).length ? out : undefined
}

export function normalizeManualLayout(
  raw: ChartManualLayout | undefined,
): ResolvedManualLayout | undefined {
  if (!raw || typeof raw !== "object") return undefined
  const out: ChartManualLayout = {}
  cloneFields(coordinates, raw, undefined, out)
  return Object.keys(out).length ? out : undefined
}

export function buildManualLayout(layout: ResolvedManualLayout | undefined): string | undefined {
  if (!layout) return undefined
  const children: string[] = []
  for (const key of axes) {
    if (layout[key] !== undefined) children.push(chartValue(key + "Mode", "edge"))
  }
  for (const key of axes) {
    const value = layout[key]
    if (value !== undefined) children.push(chartValue(key, value))
  }
  return children.length
    ? xmlElement("c:layout", undefined, [xmlElement("c:manualLayout", undefined, children)])
    : undefined
}
