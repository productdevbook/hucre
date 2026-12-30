import type {
  Chart,
  ChartAxisCrossBetween,
  ChartAxisCrosses,
  ChartAxisDispUnit,
  ChartAxisDispUnits,
  ChartAxisGridlines,
  ChartAxisInfo,
  ChartAxisLabelAlign,
  ChartAxisNumberFormat,
  ChartAxisScale,
  ChartAxisTickLabelPosition,
  ChartAxisTickMark,
  SheetChart,
  ChartColor,
  WriteChartKind,
} from "../../_types"
import type { CloneChartOptions } from "../chart-clone"
import type { XmlElement } from "../../xml/parser"

import { normalizeBoolFlag, normalizeFontFamily } from "./text"
import {
  parseTitleStyle,
  parseTitle,
  parseOverlay,
  cloneRun,
  cloneTitleStyle,
  buildTitle,
  buildTxPr,
  parseRun,
  readRun,
  parseRotation,
  normalizeTitleRotation,
  normalizeTitleFontSize,
} from "./title"
import { applyOverride, findChild, parseBoolAttr, parseNumericChildVal } from "./util"
import { xmlElement, xmlSelfClose } from "../../xml/writer"
import { setDefined, resolveChartColor } from "./shape"
export {
  parseTitle as parseAxisTitle,
  parseTitleRotation as parseAxisTitleRotation,
  parseTitleFontSize as parseAxisTitleFontSize,
  parseTitleBold as parseAxisTitleBold,
  parseTitleItalic as parseAxisTitleItalic,
  parseTitleColor as parseAxisTitleColor,
  parseTitleUnderline as parseAxisTitleUnderline,
  parseTitleStrike as parseAxisTitleStrike,
  parseTitleFontFamily as parseAxisTitleFontFamily,
} from "./title"
const VALID_TICK_MARKS: ReadonlySet<ChartAxisTickMark> = new Set(["none", "in", "out", "cross"])
const VALID_TICK_LBL_POSITIONS: ReadonlySet<ChartAxisTickLabelPosition> = new Set([
  "nextTo",
  "low",
  "high",
  "none",
])
const VALID_LBL_ALIGNS: ReadonlySet<ChartAxisLabelAlign> = new Set(["ctr", "l", "r"])
const VALID_CROSSES: ReadonlySet<ChartAxisCrosses> = new Set(["autoZero", "min", "max"])
const VALID_DISP_UNITS: ReadonlySet<ChartAxisDispUnit> = new Set([
  "hundreds",
  "thousands",
  "tenThousands",
  "hundredThousands",
  "millions",
  "tenMillions",
  "hundredMillions",
  "billions",
  "trillions",
])
const VALID_CROSS_BETWEEN: ReadonlySet<ChartAxisCrossBetween> = new Set(["between", "midCat"])

export function parseAxisInfo(
  axis: XmlElement,
  familyDefaultCrossBetween: ChartAxisCrossBetween,
): ChartAxisInfo | undefined {
  const out: ChartAxisInfo = {}
  function set<K extends keyof ChartAxisInfo>(key: K, value: ChartAxisInfo[K]) {
    if (value !== undefined) out[key] = value
  }
  set("title", parseTitle(axis))
  parseTitleStyle(axis, out, "axisTitle")
  set("gridlines", parseAxisGridlines(axis))
  set("scale", parseAxisScale(axis))
  set("numberFormat", parseAxisNumberFormat(axis))
  set("majorTickMark", parseAxisTickMark(axis, "majorTickMark", "out"))
  set("minorTickMark", parseAxisTickMark(axis, "minorTickMark", "none"))
  set("tickLblPos", parseAxisTickLblPos(axis))
  set("labelRotation", parseAxisLabelRotation(axis))
  parseRun(axis, out, "label")
  set("reverse", parseAxisReverse(axis))
  const isCategoryAxis = axis.local === "catAx" || axis.local === "dateAx"
  set("tickLblSkip", isCategoryAxis ? parseAxisSkip(axis, "tickLblSkip") : undefined)
  set("tickMarkSkip", isCategoryAxis ? parseAxisSkip(axis, "tickMarkSkip") : undefined)
  set("lblOffset", isCategoryAxis ? parseAxisLblOffset(axis) : undefined)
  set("lblAlgn", isCategoryAxis ? parseAxisLblAlgn(axis) : undefined)
  set("noMultiLvlLbl", axis.local === "catAx" ? parseAxisNoMultiLvlLbl(axis) : undefined)
  set("auto", axis.local === "catAx" ? parseAxisAuto(axis) : undefined)
  set("hidden", parseAxisHidden(axis))
  const crossesPair = parseAxisCrosses(axis)
  set("crosses", crossesPair.crosses)
  set("crossesAt", crossesPair.crossesAt)
  set("dispUnits", axis.local === "valAx" ? parseAxisDispUnits(axis) : undefined)
  const parsedCrossBetween = axis.local === "valAx" ? parseAxisCrossBetween(axis) : undefined
  set(
    "crossBetween",
    parsedCrossBetween === familyDefaultCrossBetween ? undefined : parsedCrossBetween,
  )
  return Object.keys(out).length ? out : undefined
}

export function parseAxisTickMark(
  axis: XmlElement,
  localName: "majorTickMark" | "minorTickMark",
  defaultValue: ChartAxisTickMark,
): ChartAxisTickMark | undefined {
  const el = findChild(axis, localName)
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  const value = raw.trim() as ChartAxisTickMark
  if (!VALID_TICK_MARKS.has(value)) return undefined
  return value === defaultValue ? undefined : value
}

export function parseAxisTickLblPos(axis: XmlElement): ChartAxisTickLabelPosition | undefined {
  const el = findChild(axis, "tickLblPos")
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  const value = raw.trim() as ChartAxisTickLabelPosition
  if (!VALID_TICK_LBL_POSITIONS.has(value)) return undefined
  return value === "nextTo" ? undefined : value
}

export function parseAxisReverse(axis: XmlElement): boolean | undefined {
  const scaling = findChild(axis, "scaling")
  if (!scaling) return undefined
  const orientation = findChild(scaling, "orientation")
  if (!orientation) return undefined
  const raw = orientation.attrs.val
  if (typeof raw !== "string") return undefined
  const value = raw.trim()
  if (value === "maxMin") return true
  return undefined
}

export function parseAxisSkip(
  axis: XmlElement,
  localName: "tickLblSkip" | "tickMarkSkip",
): number | undefined {
  const el = findChild(axis, localName)
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  const trimmed = raw.trim()
  if (trimmed.length === 0) return undefined
  const parsed = Number.parseInt(trimmed, 10)
  if (!Number.isFinite(parsed)) return undefined
  if (parsed < 1 || parsed > 32767) return undefined
  if (parsed === 1) return undefined
  return parsed
}

export function parseAxisLblOffset(axis: XmlElement): number | undefined {
  const el = findChild(axis, "lblOffset")
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  const trimmed = raw.trim()
  if (trimmed.length === 0) return undefined
  const parsed = Number.parseInt(trimmed, 10)
  if (!Number.isFinite(parsed)) return undefined
  if (parsed < 0 || parsed > 1000) return undefined
  if (parsed === 100) return undefined
  return parsed
}

export function parseAxisLblAlgn(axis: XmlElement): ChartAxisLabelAlign | undefined {
  const el = findChild(axis, "lblAlgn")
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  const value = raw.trim() as ChartAxisLabelAlign
  if (!VALID_LBL_ALIGNS.has(value)) return undefined
  return value === "ctr" ? undefined : value
}

export function parseAxisNoMultiLvlLbl(axis: XmlElement): boolean | undefined {
  const el = findChild(axis, "noMultiLvlLbl")
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  switch (raw.trim()) {
    case "1":
    case "true":
      return true
    case "0":
    case "false":
      return undefined
    default:
      return undefined
  }
}

export function parseAxisAuto(axis: XmlElement): boolean | undefined {
  const el = findChild(axis, "auto")
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  switch (raw.trim()) {
    case "0":
    case "false":
      return false
    case "1":
    case "true":
      return undefined
    default:
      return undefined
  }
}

export function parseAxisHidden(axis: XmlElement): boolean | undefined {
  const el = findChild(axis, "delete")
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  switch (raw.trim()) {
    case "1":
    case "true":
      return true
    case "0":
    case "false":
      return undefined
    default:
      return undefined
  }
}

export function parseAxisLabelRotation(axis: XmlElement): number | undefined {
  return parseRotation(findChild(axis, "txPr"))
}

export function parseAxisTitleOverlay(axis: XmlElement): boolean | undefined {
  const title = findChild(axis, "title")
  return title && parseOverlay(title)
}

export function parseAxisLabelFontSize(axis: XmlElement): number | undefined {
  return readRun(axis, "label")?.fontSize
}

export function parseAxisLabelBold(axis: XmlElement): boolean | undefined {
  return readRun(axis, "label")?.bold
}

export function parseAxisLabelItalic(axis: XmlElement): boolean | undefined {
  return readRun(axis, "label")?.italic
}

export function parseAxisLabelColor(axis: XmlElement): ChartColor | undefined {
  return readRun(axis, "label")?.color
}

export function parseAxisLabelStrike(axis: XmlElement): boolean | undefined {
  return readRun(axis, "label")?.strikethrough
}

export function parseAxisLabelUnderline(axis: XmlElement): boolean | undefined {
  return readRun(axis, "label")?.underline
}

export function parseAxisLabelFontFamily(axis: XmlElement): string | undefined {
  return readRun(axis, "label")?.fontFamily
}

export function parseAxisCrosses(axis: XmlElement): {
  crosses?: ChartAxisCrosses
  crossesAt?: number
} {
  const crossesAtEl = findChild(axis, "crossesAt")
  if (crossesAtEl) {
    const raw = crossesAtEl.attrs.val
    if (typeof raw === "string") {
      const trimmed = raw.trim()
      if (trimmed.length > 0) {
        const parsed = Number.parseFloat(trimmed)
        if (Number.isFinite(parsed)) {
          return { crossesAt: parsed }
        }
      }
    }
  }
  const crossesEl = findChild(axis, "crosses")
  if (!crossesEl) return {}
  const raw = crossesEl.attrs.val
  if (typeof raw !== "string") return {}
  const value = raw.trim() as ChartAxisCrosses
  if (!VALID_CROSSES.has(value)) return {}
  if (value === "autoZero") return {}
  return { crosses: value }
}

export function parseAxisDispUnits(axis: XmlElement): ChartAxisDispUnits | undefined {
  const dispUnits = findChild(axis, "dispUnits")
  if (!dispUnits) return undefined
  const out: ChartAxisDispUnits = {}
  const custUnit = findChild(dispUnits, "custUnit")
  if (custUnit) {
    const raw = custUnit.attrs.val
    if (typeof raw === "string") {
      const parsed = Number.parseFloat(raw.trim())
      if (Number.isFinite(parsed) && parsed > 0) {
        out.custUnit = parsed
      }
    }
  }
  if (out.custUnit === undefined) {
    const builtInUnit = findChild(dispUnits, "builtInUnit")
    if (builtInUnit) {
      const raw = builtInUnit.attrs.val
      if (typeof raw === "string") {
        const trimmed = raw.trim() as ChartAxisDispUnit
        if (VALID_DISP_UNITS.has(trimmed)) {
          out.unit = trimmed
        }
      }
    }
  }
  if (out.unit === undefined && out.custUnit === undefined) return undefined
  const lbl = findChild(dispUnits, "dispUnitsLbl")
  if (lbl) {
    out.showLabel = true
    const tx = findChild(lbl, "tx")
    if (tx) {
      const rich = findChild(tx, "rich")
      if (rich) {
        const buf: string[] = []
        for (const p of rich.children) {
          if (typeof p === "string") continue
          if (p.local !== "p") continue
          const paraBuf: string[] = []
          for (const r of p.children) {
            if (typeof r === "string") continue
            if (r.local !== "r") continue
            for (const t of r.children) {
              if (typeof t === "string") continue
              if (t.local !== "t") continue
              let text = ""
              for (const c of t.children) {
                if (typeof c === "string") text += c
              }
              paraBuf.push(text)
            }
          }
          if (paraBuf.length > 0) buf.push(paraBuf.join(""))
        }
        const joined = buf.join("\n").trim()
        if (joined.length > 0) out.customLabel = joined
      }
    }
  }
  return out
}

export function parseAxisCrossBetween(axis: XmlElement): ChartAxisCrossBetween | undefined {
  const el = findChild(axis, "crossBetween")
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  const trimmed = raw.trim() as ChartAxisCrossBetween
  if (!VALID_CROSS_BETWEEN.has(trimmed)) return undefined
  return trimmed
}

export function parseAxisScale(axis: XmlElement): ChartAxisScale | undefined {
  const out: ChartAxisScale = {}
  const scaling = findChild(axis, "scaling")
  if (scaling) {
    const min = parseNumericChildVal(scaling, "min")
    if (min !== undefined) out.min = min
    const max = parseNumericChildVal(scaling, "max")
    if (max !== undefined) out.max = max
    const logBase = parseNumericChildVal(scaling, "logBase")
    if (logBase !== undefined) out.logBase = logBase
  }
  const majorUnit = parseNumericChildVal(axis, "majorUnit")
  if (majorUnit !== undefined && majorUnit > 0) out.majorUnit = majorUnit
  const minorUnit = parseNumericChildVal(axis, "minorUnit")
  if (minorUnit !== undefined && minorUnit > 0) out.minorUnit = minorUnit
  return Object.keys(out).length > 0 ? out : undefined
}

export function parseAxisNumberFormat(axis: XmlElement): ChartAxisNumberFormat | undefined {
  const numFmt = findChild(axis, "numFmt")
  if (!numFmt) return undefined
  const formatCode = numFmt.attrs.formatCode
  if (typeof formatCode !== "string" || formatCode.length === 0) return undefined
  const out: ChartAxisNumberFormat = { formatCode }
  const sourceLinked = numFmt.attrs.sourceLinked
  if (sourceLinked !== undefined && parseBoolAttr(sourceLinked) === true) {
    out.sourceLinked = true
  }
  return out
}

export function parseAxisGridlines(axis: XmlElement): ChartAxisGridlines | undefined {
  const major = findChild(axis, "majorGridlines") !== undefined
  const minor = findChild(axis, "minorGridlines") !== undefined
  if (!major && !minor) return undefined
  const out: ChartAxisGridlines = {}
  if (major) out.major = true
  if (minor) out.minor = true
  return out
}

export function parseAutoTitleDeleted(chartEl: XmlElement): boolean | undefined {
  const el = findChild(chartEl, "autoTitleDeleted")
  if (!el) return undefined
  const raw = el.attrs.val
  if (typeof raw !== "string") return undefined
  switch (raw) {
    case "1":
    case "true":
      return true
    case "0":
    case "false":
      return undefined
    default:
      return undefined
  }
}

type WriteAxis = NonNullable<SheetChart["axes"]>["x"]
type ResolvedAxisCrosses =
  | { kind: "default" }
  | { kind: "semantic"; value: ChartAxisCrosses }
  | { kind: "numeric"; value: number }
export const AXIS_ID_CAT = 111111111
export const AXIS_ID_VAL = 222222222
export const AXIS_ID_VAL_X = 333333333
export const AXIS_ID_VAL_Y = 444444444
export function resolveAutoTitleDeleted(chart: SheetChart): boolean {
  if (chart.autoTitleDeleted === true) return true
  if (chart.autoTitleDeleted === false) return false
  const showTitle = chart.showTitle ?? Boolean(chart.title)
  return !(showTitle && chart.title)
}

export function normalizeAxisTitle(value: string | undefined): string | undefined {
  if (typeof value !== "string") return undefined
  const trimmed = value.trim()
  return trimmed.length > 0 ? trimmed : undefined
}

export function normalizeAxisGridlines(
  value: ChartAxisGridlines | undefined,
): { major: boolean; minor: boolean } | undefined {
  if (!value) return undefined
  const major = value.major === true
  const minor = value.minor === true
  if (!major && !minor) return undefined
  return { major, minor }
}

function buildAxisGridlines(gridlines: { major: boolean; minor: boolean } | undefined): string[] {
  if (!gridlines) return []
  const out: string[] = []
  if (gridlines.major) out.push(xmlElement("c:majorGridlines", undefined, []))
  if (gridlines.minor) out.push(xmlElement("c:minorGridlines", undefined, []))
  return out
}

export function normalizeAxisScale(value: ChartAxisScale | undefined): ChartAxisScale | undefined {
  if (!value) return undefined
  const out: ChartAxisScale = {}
  if (typeof value.min === "number" && Number.isFinite(value.min)) out.min = value.min
  if (typeof value.max === "number" && Number.isFinite(value.max)) out.max = value.max
  if (out.min !== undefined && out.max !== undefined && out.min >= out.max) {
    delete out.max
  }
  if (
    typeof value.majorUnit === "number" &&
    Number.isFinite(value.majorUnit) &&
    value.majorUnit > 0
  ) {
    out.majorUnit = value.majorUnit
  }
  if (
    typeof value.minorUnit === "number" &&
    Number.isFinite(value.minorUnit) &&
    value.minorUnit > 0
  ) {
    out.minorUnit = value.minorUnit
  }
  if (
    typeof value.logBase === "number" &&
    Number.isFinite(value.logBase) &&
    value.logBase >= 2 &&
    value.logBase <= 1000
  ) {
    out.logBase = value.logBase
  }
  return Object.keys(out).length > 0 ? out : undefined
}

export function normalizeAxisNumberFormat(
  value: ChartAxisNumberFormat | undefined,
): ChartAxisNumberFormat | undefined {
  if (!value) return undefined
  const formatCode = typeof value.formatCode === "string" ? value.formatCode : ""
  if (formatCode.length === 0) return undefined
  const out: ChartAxisNumberFormat = { formatCode }
  if (value.sourceLinked === true) out.sourceLinked = true
  return out
}

export function normalizeAxisSkip(value: number | undefined): number | undefined {
  if (value === undefined || !Number.isFinite(value)) return undefined
  const rounded = Math.round(value)
  if (rounded < 1 || rounded > 32767) return undefined
  if (rounded === 1) return undefined
  return rounded
}

export function normalizeAxisLblOffset(value: number | undefined): number | undefined {
  if (value === undefined || !Number.isFinite(value)) return undefined
  const rounded = Math.round(value)
  if (rounded < 0 || rounded > 1000) return undefined
  if (rounded === 100) return undefined
  return rounded
}

export function normalizeAxisLblAlgn(
  value: ChartAxisLabelAlign | undefined,
): ChartAxisLabelAlign | undefined {
  if (value === undefined) return undefined
  if (value !== "ctr" && value !== "l" && value !== "r") return undefined
  if (value === "ctr") return undefined
  return value
}

export function normalizeAxisCrosses(
  semantic: ChartAxisCrosses | undefined,
  numeric: number | undefined,
): ResolvedAxisCrosses {
  if (typeof numeric === "number" && Number.isFinite(numeric)) {
    return { kind: "numeric", value: numeric }
  }
  if (semantic !== undefined && VALID_CROSSES.has(semantic) && semantic !== "autoZero") {
    return { kind: "semantic", value: semantic }
  }
  return { kind: "default" }
}

function buildAxisCrosses(resolved: ResolvedAxisCrosses): string {
  switch (resolved.kind) {
    case "numeric":
      return xmlSelfClose("c:crossesAt", { val: resolved.value })
    case "semantic":
      return xmlSelfClose("c:crosses", { val: resolved.value })
    case "default":
      return xmlSelfClose("c:crosses", { val: "autoZero" })
  }
}

function buildAxisScalingExtras(scale: ChartAxisScale | undefined): {
  before: string[]
  after: string[]
} {
  if (!scale) return { before: [], after: [] }
  const before: string[] = []
  const after: string[] = []
  if (scale.logBase !== undefined) {
    before.push(xmlSelfClose("c:logBase", { val: scale.logBase }))
  }
  if (scale.max !== undefined) after.push(xmlSelfClose("c:max", { val: scale.max }))
  if (scale.min !== undefined) after.push(xmlSelfClose("c:min", { val: scale.min }))
  return { before, after }
}

function buildAxisScaling(scale: ChartAxisScale | undefined, reverse: boolean = false): string {
  const { before, after } = buildAxisScalingExtras(scale)
  const children: string[] = [
    ...before,
    xmlSelfClose("c:orientation", { val: reverse ? "maxMin" : "minMax" }),
    ...after,
  ]
  return xmlElement("c:scaling", undefined, children)
}

function buildAxisTickUnits(scale: ChartAxisScale | undefined): string[] {
  if (!scale) return []
  const out: string[] = []
  if (scale.majorUnit !== undefined) {
    out.push(xmlSelfClose("c:majorUnit", { val: scale.majorUnit }))
  }
  if (scale.minorUnit !== undefined) {
    out.push(xmlSelfClose("c:minorUnit", { val: scale.minorUnit }))
  }
  return out
}

export function normalizeAxisDispUnits(
  value: ChartAxisDispUnits | ChartAxisDispUnit | undefined,
): ChartAxisDispUnits | undefined {
  if (value === undefined) return undefined
  if (typeof value === "string") {
    return VALID_DISP_UNITS.has(value as ChartAxisDispUnit)
      ? { unit: value as ChartAxisDispUnit }
      : undefined
  }
  if (typeof value !== "object" || value === null) return undefined
  const out: ChartAxisDispUnits = {}
  const unit = value.unit
  if (typeof unit === "string" && VALID_DISP_UNITS.has(unit as ChartAxisDispUnit)) {
    out.unit = unit as ChartAxisDispUnit
  }
  const custUnit = value.custUnit
  if (typeof custUnit === "number" && Number.isFinite(custUnit) && custUnit > 0) {
    out.custUnit = custUnit
  }
  if (out.unit === undefined && out.custUnit === undefined) return undefined
  if (value.showLabel === true) out.showLabel = true
  if (typeof value.customLabel === "string") {
    const trimmed = value.customLabel.trim()
    if (trimmed.length > 0) out.customLabel = trimmed
  }
  return out
}

export function buildAxisDispUnits(dispUnits: ChartAxisDispUnits | undefined): string[] {
  if (!dispUnits) return []
  const children: string[] = []
  if (dispUnits.custUnit !== undefined) {
    children.push(xmlSelfClose("c:custUnit", { val: dispUnits.custUnit }))
  } else if (dispUnits.unit !== undefined) {
    children.push(xmlSelfClose("c:builtInUnit", { val: dispUnits.unit }))
  } else {
    return []
  }
  if (
    dispUnits.showLabel === true ||
    (typeof dispUnits.customLabel === "string" && dispUnits.customLabel.trim().length > 0)
  ) {
    const customLabel =
      typeof dispUnits.customLabel === "string" ? dispUnits.customLabel.trim() : ""
    if (customLabel.length > 0) {
      const escaped = customLabel.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
      const richBlock = xmlElement("c:rich", undefined, [
        xmlSelfClose("a:bodyPr"),
        xmlSelfClose("a:lstStyle"),
        xmlElement("a:p", undefined, [
          xmlElement("a:r", undefined, [xmlElement("a:t", undefined, escaped)]),
        ]),
      ])
      const txBlock = xmlElement("c:tx", undefined, [richBlock])
      children.push(xmlElement("c:dispUnitsLbl", undefined, [txBlock]))
    } else {
      children.push(xmlSelfClose("c:dispUnitsLbl"))
    }
  }
  return [xmlElement("c:dispUnits", undefined, children)]
}

export function normalizeAxisCrossBetween(
  value: ChartAxisCrossBetween | undefined,
): ChartAxisCrossBetween | undefined {
  if (typeof value !== "string") return undefined
  return VALID_CROSS_BETWEEN.has(value as ChartAxisCrossBetween)
    ? (value as ChartAxisCrossBetween)
    : undefined
}

function buildAxisNumFmt(numFmt: ChartAxisNumberFormat | undefined): string[] {
  if (!numFmt) return []
  const sourceLinked = numFmt.sourceLinked === true ? 1 : 0
  return [xmlSelfClose("c:numFmt", { formatCode: numFmt.formatCode, sourceLinked })]
}

export function normalizeTickMark(
  value: ChartAxisTickMark | undefined,
): ChartAxisTickMark | undefined {
  if (value === undefined) return undefined
  return VALID_TICK_MARKS.has(value) ? value : undefined
}

export function normalizeTickLblPos(
  value: ChartAxisTickLabelPosition | undefined,
): ChartAxisTickLabelPosition | undefined {
  if (value === undefined) return undefined
  return VALID_TICK_LBL_POSITIONS.has(value) ? value : undefined
}

function buildAxisTickRendering(
  majorTickMark: ChartAxisTickMark | undefined,
  minorTickMark: ChartAxisTickMark | undefined,
  tickLblPos: ChartAxisTickLabelPosition | undefined,
): string[] {
  const out: string[] = []
  if (majorTickMark !== undefined) {
    out.push(xmlSelfClose("c:majorTickMark", { val: majorTickMark }))
  }
  if (minorTickMark !== undefined) {
    out.push(xmlSelfClose("c:minorTickMark", { val: minorTickMark }))
  }
  if (tickLblPos !== undefined) {
    out.push(xmlSelfClose("c:tickLblPos", { val: tickLblPos }))
  }
  return out
}

function buildAxisSkips(
  tickLblSkip: number | undefined,
  tickMarkSkip: number | undefined,
): string[] {
  const out: string[] = []
  if (tickLblSkip !== undefined) {
    out.push(xmlSelfClose("c:tickLblSkip", { val: tickLblSkip }))
  }
  if (tickMarkSkip !== undefined) {
    out.push(xmlSelfClose("c:tickMarkSkip", { val: tickMarkSkip }))
  }
  return out
}

export function buildBarAxes(orientation: "bar" | "column", axes: SheetChart["axes"]): string[] {
  const column = orientation === "column"
  return [
    buildAxis(axes?.x, AXIS_ID_CAT, AXIS_ID_VAL, column ? "b" : "l", "category"),
    buildAxis(axes?.y, AXIS_ID_VAL, AXIS_ID_CAT, column ? "l" : "b", "between"),
  ]
}
export function buildScatterAxes(axes: SheetChart["axes"]): string[] {
  return [
    buildAxis(axes?.x, AXIS_ID_VAL_X, AXIS_ID_VAL_Y, "b", "midCat"),
    buildAxis(axes?.y, AXIS_ID_VAL_Y, AXIS_ID_VAL_X, "l", "midCat"),
  ]
}
function buildAxis(
  axis: WriteAxis,
  id: number,
  crossId: number,
  position: "b" | "l",
  mode: "category" | ChartAxisCrossBetween,
): string {
  const scale = normalizeAxisScale(axis?.scale)
  const children = [
    xmlSelfClose("c:axId", { val: id }),
    buildAxisScaling(scale, axis?.reverse === true),
    xmlSelfClose("c:delete", { val: axis?.hidden === true ? 1 : 0 }),
    xmlSelfClose("c:axPos", { val: position }),
    ...buildAxisGridlines(normalizeAxisGridlines(axis?.gridlines)),
  ]
  const title = normalizeAxisTitle(axis?.title)
  if (axis && title) children.push(buildTitle(title, axis, "axisTitle"))
  children.push(
    ...buildAxisNumFmt(normalizeAxisNumberFormat(axis?.numberFormat)),
    ...buildAxisTickRendering(
      normalizeTickMark(axis?.majorTickMark),
      normalizeTickMark(axis?.minorTickMark),
      normalizeTickLblPos(axis?.tickLblPos),
    ),
  )
  if (axis) {
    const labels = buildTxPr(axis, "label", normalizeTitleRotation(axis.labelRotation))
    if (labels) children.push(labels)
  }
  children.push(
    xmlSelfClose("c:crossAx", { val: crossId }),
    buildAxisCrosses(normalizeAxisCrosses(axis?.crosses, axis?.crossesAt)),
  )
  if (mode === "category") {
    children.push(
      xmlSelfClose("c:auto", { val: axis?.auto === false ? 0 : 1 }),
      xmlSelfClose("c:lblAlgn", { val: normalizeAxisLblAlgn(axis?.lblAlgn) ?? "ctr" }),
      xmlSelfClose("c:lblOffset", { val: normalizeAxisLblOffset(axis?.lblOffset) ?? 100 }),
      ...buildAxisSkips(
        normalizeAxisSkip(axis?.tickLblSkip),
        normalizeAxisSkip(axis?.tickMarkSkip),
      ),
      xmlSelfClose("c:noMultiLvlLbl", { val: axis?.noMultiLvlLbl === true ? 1 : 0 }),
    )
    return xmlElement("c:catAx", undefined, children)
  }
  children.push(
    xmlSelfClose("c:crossBetween", { val: normalizeAxisCrossBetween(axis?.crossBetween) ?? mode }),
    ...buildAxisTickUnits(scale),
    ...buildAxisDispUnits(normalizeAxisDispUnits(axis?.dispUnits)),
  )
  return xmlElement("c:valAx", undefined, children)
}

interface CrossesPairSource {
  crosses?: ChartAxisCrosses
  crossesAt?: number
}

interface CrossesPairOverride {
  crosses?: ChartAxisCrosses | null
  crossesAt?: number | null
}

interface CrossesPair {
  crosses?: ChartAxisCrosses
  crossesAt?: number
}

export function resolveCloneAutoTitleDeleted(
  sourceValue: boolean | undefined,
  override: boolean | null | undefined,
): boolean | undefined {
  if (override === undefined) return sourceValue
  if (override === null) return undefined
  return override
}

export function resolveAxes(
  sourceAxes: Chart["axes"],
  overrides: CloneChartOptions["axes"],
  type: WriteChartKind,
): SheetChart["axes"] | undefined {
  const x = cloneAxis(sourceAxes?.x, overrides?.x, "x", type !== "scatter")
  const y = cloneAxis(sourceAxes?.y, overrides?.y, "y", false)
  if (!x && !y) return undefined
  const out: NonNullable<SheetChart["axes"]> = {}
  if (x) out.x = x
  if (y) out.y = y
  return out
}

type AxisOverride = NonNullable<CloneChartOptions["axes"]>["x"]

function cloneAxis(
  source: ChartAxisInfo | undefined,
  override: AxisOverride,
  side: "x" | "y",
  category: boolean,
): ChartAxisInfo | undefined {
  if (!source && !override) return undefined
  const from = source ?? {}
  const opts = override ?? {}
  const out: ChartAxisInfo = {}
  const title = applyOverride(from.title, opts.title)
  if (title !== undefined) {
    out.title = title
    cloneTitleStyle(from, opts, out, "axisTitle")
  }
  setDefined(out, "gridlines", applyGridlinesOverride(from.gridlines, opts.gridlines))
  setDefined(out, "scale", applyScaleOverride(from.scale, opts.scale))
  setDefined(out, "numberFormat", applyNumberFormatOverride(from.numberFormat, opts.numberFormat))
  setDefined(out, "majorTickMark", applyTickMarkOverride(from.majorTickMark, opts.majorTickMark))
  setDefined(out, "minorTickMark", applyTickMarkOverride(from.minorTickMark, opts.minorTickMark))
  setDefined(out, "tickLblPos", applyTickLblPosOverride(from.tickLblPos, opts.tickLblPos))
  setDefined(
    out,
    "labelRotation",
    normalizeTitleRotation(applyOverride(from.labelRotation, opts.labelRotation)),
  )
  cloneRun(from, opts, out, "label")
  const reverse = applyReverseOverride(from.reverse, opts.reverse)
  if (side === "x") setDefined(out, "reverse", reverse)
  if (category) {
    setDefined(out, "tickLblSkip", applySkipOverride(from.tickLblSkip, opts.tickLblSkip))
    setDefined(out, "tickMarkSkip", applySkipOverride(from.tickMarkSkip, opts.tickMarkSkip))
    setDefined(out, "lblOffset", applyLblOffsetOverride(from.lblOffset, opts.lblOffset))
    setDefined(out, "lblAlgn", applyLblAlgnOverride(from.lblAlgn, opts.lblAlgn))
    setDefined(
      out,
      "noMultiLvlLbl",
      applyNoMultiLvlLblOverride(from.noMultiLvlLbl, opts.noMultiLvlLbl),
    )
    setDefined(out, "auto", applyAutoOverride(from.auto, opts.auto))
  }
  setDefined(out, "hidden", applyHiddenOverride(from.hidden, opts.hidden))
  if (side === "y") setDefined(out, "reverse", reverse)
  const pair = applyCrossesOverride(from, opts)
  setDefined(out, "crosses", pair.crosses)
  setDefined(out, "crossesAt", pair.crossesAt)
  if (!category) {
    setDefined(out, "dispUnits", applyDispUnitsOverride(from.dispUnits, opts.dispUnits))
    setDefined(out, "crossBetween", applyCrossBetweenOverride(from.crossBetween, opts.crossBetween))
  }
  return Object.keys(out).length ? out : undefined
}

export function applySkipOverride(
  source: number | undefined,
  override: number | null | undefined,
): number | undefined {
  return normalizeAxisSkip(applyOverride(source, override))
}

export function applyLblOffsetOverride(
  source: number | undefined,
  override: number | null | undefined,
): number | undefined {
  return normalizeAxisLblOffset(applyOverride(source, override))
}

export function applyLblAlgnOverride(
  source: ChartAxisLabelAlign | undefined,
  override: ChartAxisLabelAlign | null | undefined,
): ChartAxisLabelAlign | undefined {
  return normalizeAxisLblAlgn(applyOverride(source, override))
}

export function applyNoMultiLvlLblOverride(
  source: boolean | undefined,
  override: boolean | null | undefined,
): boolean | undefined {
  if (override === undefined) {
    return source === true ? true : undefined
  }
  if (override === null) return undefined
  return override === true ? true : undefined
}

export function applyAutoOverride(
  source: boolean | undefined,
  override: boolean | null | undefined,
): boolean | undefined {
  if (override === undefined) {
    return source === false ? false : undefined
  }
  if (override === null) return undefined
  return override === false ? false : undefined
}

export function applyHiddenOverride(
  source: boolean | undefined,
  override: boolean | null | undefined,
): boolean | undefined {
  if (override === undefined) {
    return source === true ? true : undefined
  }
  if (override === null) return undefined
  return override === true ? true : undefined
}

export function applyGridlinesOverride(
  source: ChartAxisGridlines | undefined,
  override: ChartAxisGridlines | null | undefined,
): ChartAxisGridlines | undefined {
  if (override === undefined) {
    if (!source) return undefined
    const out: ChartAxisGridlines = {}
    if (source.major) out.major = true
    if (source.minor) out.minor = true
    return out.major || out.minor ? out : undefined
  }
  if (override === null) return undefined
  const out: ChartAxisGridlines = {}
  if (override.major === true) out.major = true
  if (override.minor === true) out.minor = true
  return out.major || out.minor ? out : undefined
}

export function applyScaleOverride(
  source: ChartAxisScale | undefined,
  override: ChartAxisScale | null | undefined,
): ChartAxisScale | undefined {
  if (override === undefined) {
    if (!source) return undefined
    return cloneScale(source)
  }
  if (override === null) return undefined
  return cloneScale(override)
}

export function cloneScale(source: ChartAxisScale): ChartAxisScale | undefined {
  const out: ChartAxisScale = {}
  if (typeof source.min === "number" && Number.isFinite(source.min)) out.min = source.min
  if (typeof source.max === "number" && Number.isFinite(source.max)) out.max = source.max
  if (
    typeof source.majorUnit === "number" &&
    Number.isFinite(source.majorUnit) &&
    source.majorUnit > 0
  ) {
    out.majorUnit = source.majorUnit
  }
  if (
    typeof source.minorUnit === "number" &&
    Number.isFinite(source.minorUnit) &&
    source.minorUnit > 0
  ) {
    out.minorUnit = source.minorUnit
  }
  if (typeof source.logBase === "number" && Number.isFinite(source.logBase)) {
    out.logBase = source.logBase
  }
  return Object.keys(out).length > 0 ? out : undefined
}

export function applyNumberFormatOverride(
  source: ChartAxisNumberFormat | undefined,
  override: ChartAxisNumberFormat | null | undefined,
): ChartAxisNumberFormat | undefined {
  return normalizeAxisNumberFormat(applyOverride(source, override))
}

export function applyTickMarkOverride(
  source: ChartAxisTickMark | undefined,
  override: ChartAxisTickMark | null | undefined,
): ChartAxisTickMark | undefined {
  return normalizeTickMark(applyOverride(source, override))
}

export function applyTickLblPosOverride(
  source: ChartAxisTickLabelPosition | undefined,
  override: ChartAxisTickLabelPosition | null | undefined,
): ChartAxisTickLabelPosition | undefined {
  return normalizeTickLblPos(applyOverride(source, override))
}

export function applyLabelFontSizeOverride(
  source: number | undefined,
  override: number | null | undefined,
): number | undefined {
  return normalizeTitleFontSize(applyOverride(source, override))
}

export function applyLabelFontFamilyOverride(
  source: string | undefined,
  override: string | null | undefined,
): string | undefined {
  return normalizeFontFamily(applyOverride(source, override))
}

function applyFlag(
  source: boolean | undefined,
  override: boolean | null | undefined,
): boolean | undefined {
  return normalizeBoolFlag(applyOverride(source, override))
}
export {
  resolveChartColor as applyLabelColorOverride,
  applyFlag as applyLabelBoldOverride,
  applyFlag as applyLabelItalicOverride,
  applyFlag as applyLabelStrikeOverride,
  applyFlag as applyLabelUnderlineOverride,
  applyFlag as applyAxisTitleBoldOverride,
  applyFlag as applyAxisTitleItalicOverride,
  applyFlag as applyAxisTitleStrikeOverride,
  applyFlag as applyAxisTitleUnderlineOverride,
  applyFlag as applyAxisTitleOverlayOverride,
}

function applyReverseOverride(
  source: boolean | undefined,
  override: boolean | null | undefined,
): boolean | undefined {
  if (override === undefined) {
    return source === true ? true : undefined
  }
  if (override === null) return undefined
  return override === true ? true : undefined
}

export function applyCrossesOverride(
  source: CrossesPairSource,
  override: CrossesPairOverride,
): CrossesPair {
  const out: CrossesPair = {}
  if (override.crosses !== undefined) {
    if (override.crosses !== null) {
      const value = override.crosses
      if (VALID_CROSSES.has(value) && value !== "autoZero") {
        out.crosses = value
      }
    }
  } else if (source.crosses !== undefined) {
    if (VALID_CROSSES.has(source.crosses) && source.crosses !== "autoZero") {
      out.crosses = source.crosses
    }
  }
  if (override.crossesAt !== undefined) {
    if (
      override.crossesAt !== null &&
      typeof override.crossesAt === "number" &&
      Number.isFinite(override.crossesAt)
    ) {
      out.crossesAt = override.crossesAt
    }
  } else if (typeof source.crossesAt === "number" && Number.isFinite(source.crossesAt)) {
    out.crossesAt = source.crossesAt
  }
  return out
}

export { normalizeAxisDispUnits as normalizeDispUnits }

export function applyDispUnitsOverride(
  source: ChartAxisDispUnits | undefined,
  override: ChartAxisDispUnits | ChartAxisDispUnit | null | undefined,
): ChartAxisDispUnits | undefined {
  return normalizeAxisDispUnits(applyOverride(source, override))
}

export function applyCrossBetweenOverride(
  source: ChartAxisCrossBetween | undefined,
  override: ChartAxisCrossBetween | null | undefined,
): ChartAxisCrossBetween | undefined {
  return normalizeAxisCrossBetween(applyOverride(source, override))
}
