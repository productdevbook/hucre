import type { ChartView3D } from "./types"
import type { XmlElement } from "../../xml/parser"
import { findChild, readBoolVal } from "./util"
import { xmlElement, xmlSelfClose } from "../../xml/writer"

export function parseView3D(chartEl: XmlElement): ChartView3D | undefined {
  const el = findChild(chartEl, "view3D")
  if (!el) return undefined
  const out: ChartView3D = {}
  const rotX = parseView3DInt(el, "rotX", -90, 90)
  if (rotX !== undefined) out.rotX = rotX
  const hPercent = parseView3DInt(el, "hPercent", 5, 500)
  if (hPercent !== undefined) out.hPercent = hPercent
  const rotY = parseView3DInt(el, "rotY", 0, 360)
  if (rotY !== undefined) out.rotY = rotY
  const depthPercent = parseView3DInt(el, "depthPercent", 20, 2000)
  if (depthPercent !== undefined) out.depthPercent = depthPercent
  const rAngAx = readBoolVal(findChild(el, "rAngAx")?.attrs.val)
  if (rAngAx !== undefined) out.rAngAx = rAngAx
  const perspective = parseView3DInt(el, "perspective", 0, 240)
  if (perspective !== undefined) out.perspective = perspective
  return out
}

function parseView3DInt(
  view3D: XmlElement,
  local: string,
  min: number,
  max: number,
): number | undefined {
  const el = findChild(view3D, local)
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  if (!/^-?\d+$/.test(raw)) return undefined
  return boundedInteger(Number(raw), min, max)
}

type Wall = "floor" | "sideWall" | "backWall"
export const WALLS: readonly Wall[] = ["floor", "sideWall", "backWall"]

function parseThickness(chart: XmlElement, wall: Wall): number | undefined {
  const el = findChild(chart, wall)
  const raw = el && findChild(el, "thickness")?.attrs.val
  if (!raw || !/^\d+$/.test(raw)) return undefined
  return boundedInteger(Number(raw), 1, 100)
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
  const val = boundedInteger(value, 1, 100)
  if (val === undefined) return undefined
  return xmlElement(`c:${wall}`, undefined, [xmlSelfClose("c:thickness", { val })])
}

export function buildFloorThickness(value: number | undefined): string | undefined {
  return buildThickness("floor", value)
}

export function buildView3D(view3D: ChartView3D | undefined): string | undefined {
  if (view3D === undefined) return undefined
  const children: string[] = []
  const rotX = boundedInteger(view3D.rotX, -90, 90)
  if (rotX !== undefined) children.push(xmlSelfClose("c:rotX", { val: rotX }))
  const hPercent = boundedInteger(view3D.hPercent, 5, 500)
  if (hPercent !== undefined) {
    children.push(xmlSelfClose("c:hPercent", { val: hPercent }))
  }
  const rotY = boundedInteger(view3D.rotY, 0, 360)
  if (rotY !== undefined) children.push(xmlSelfClose("c:rotY", { val: rotY }))
  const depthPercent = boundedInteger(view3D.depthPercent, 20, 2000)
  if (depthPercent !== undefined) {
    children.push(xmlSelfClose("c:depthPercent", { val: depthPercent }))
  }
  if (view3D.rAngAx === true) {
    children.push(xmlSelfClose("c:rAngAx", { val: 1 }))
  } else if (view3D.rAngAx === false) {
    children.push(xmlSelfClose("c:rAngAx", { val: 0 }))
  }
  const perspective = boundedInteger(view3D.perspective, 0, 240)
  if (perspective !== undefined) {
    children.push(xmlSelfClose("c:perspective", { val: perspective }))
  }
  return xmlElement("c:view3D", undefined, children)
}

function boundedInteger(value: number | undefined, min: number, max: number): number | undefined {
  if (typeof value !== "number") return undefined
  if (!Number.isFinite(value)) return undefined
  if (!Number.isInteger(value)) return undefined
  if (value < min || value > max) return undefined
  return value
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
