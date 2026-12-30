import type { ChartView3D } from "./types"
import type { XmlElement } from "../../xml/parser"
import { findChild } from "./util"
import { xmlElement } from "../../xml/writer"
import {
  chartValue,
  type Fields,
  integer,
  flag,
  readFields,
  writeFields,
  readField,
} from "./fields"

const view = {
  rotX: integer(-90, 90),
  hPercent: integer(5, 500),
  rotY: integer(0, 360),
  depthPercent: integer(20, 2000),
  rAngAx: flag,
  perspective: integer(0, 240),
} satisfies Fields<ChartView3D>
const thickness = integer(1, 100)

export function parseView3D(chartEl: XmlElement): ChartView3D | undefined {
  const el = findChild(chartEl, "view3D")
  if (!el) return undefined
  const out: ChartView3D = {}
  readFields(el, view, out)
  return out
}

export function buildView3D(view3D: ChartView3D | undefined): string | undefined {
  if (view3D === undefined) return undefined
  const children: string[] = []
  writeFields(children, view, view3D)
  return xmlElement("c:view3D", undefined, children)
}

export const WALLS = ["floor", "sideWall", "backWall"] as const
type Wall = (typeof WALLS)[number]
export const wallFields: readonly { wall: Wall; key: `${Wall}Thickness` }[] = WALLS.map((wall) => ({
  wall,
  key: `${wall}Thickness`,
}))

export function parseThickness(chart: XmlElement, wall: Wall): number | undefined {
  const el = findChild(chart, wall)
  return el && readField(el, "thickness", thickness)
}

export function parseFloorThickness(chart: XmlElement): number | undefined {
  return parseThickness(chart, "floor")
}

export function parseSideWallThickness(chart: XmlElement): number | undefined {
  return parseThickness(chart, "sideWall")
}

export function parseBackWallThickness(chart: XmlElement): number | undefined {
  return parseThickness(chart, "backWall")
}

export function buildThickness(wall: Wall, value: number | undefined): string | undefined {
  const val = thickness.normalize(value)
  if (val === undefined) return undefined
  return xmlElement(`c:${wall}`, undefined, chartValue("thickness", val))
}

export function buildFloorThickness(value: number | undefined): string | undefined {
  return buildThickness("floor", value)
}

export function resolveView3D(
  sourceValue: ChartView3D | undefined,
  override: ChartView3D | null | undefined,
): ChartView3D | undefined {
  if (override === undefined) {
    if (sourceValue === undefined) return undefined
    return { ...sourceValue }
  }
  if (override === null) {
    return undefined
  }
  return { ...override }
}
