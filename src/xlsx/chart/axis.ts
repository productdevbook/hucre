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
import { normalizeBoolFlag, normalizeFontFamily, resolveParagraphDefRPr } from "./text"
import {
  readTitle,
  parseOverlay,
  cloneRun,
  cloneTitleStyle,
  buildTitle,
  buildTxPr,
  readRun,
  readRunField,
  parseRotation,
  normalizeTitleRotation,
  normalizeTitleFontSize,
} from "./title"
import { escapeXmlText, applyOverride, findChild, parseBoolAttr, childElements } from "./util"
import { xmlElement } from "../../xml/writer"
import { setDefined, resolveChartColor } from "./shape"
import {
  chartValue,
  presence,
  choice,
  cloneFields,
  finite,
  flag,
  integer,
  nonDefault,
  readField,
  readFields,
  resolver,
  writeFields,
  xmlOrder,
  type Fields,
  type Reader,
  type Override,
} from "./fields"
import { buildNumberFormat, parseNumberFormat, normalizeNumberFormat } from "./numberFormat"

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

const tick = { ...choice("none", "in", "out", "cross"), trim: true }
const ticks = {
  majorTickMark: { ...tick, omit: "out" },
  minorTickMark: { ...tick, omit: "none" },
  tickLblPos: { ...choice("nextTo", "low", "high", "none"), trim: true, omit: "nextTo" },
} satisfies Fields<ChartAxisInfo>
const skip = nonDefault(integer(1, 32767, "round"), 1)
const dateAxis = {
  tickLblSkip: { ...skip, order: 3 },
  tickMarkSkip: { ...skip, order: 4 },
  lblOffset: { ...nonDefault(integer(0, 1000, "round"), 100), fallback: 100, order: 2 },
  lblAlgn: { ...nonDefault(choice("ctr", "l", "r"), "ctr"), trim: true, fallback: "ctr", order: 1 },
} satisfies Fields<ChartAxisInfo>
const trueOnly = nonDefault(flag, false)
const enabled = { ...trueOnly, trim: true, fallback: false }
const categoryAxis = {
  ...dateAxis,
  noMultiLvlLbl: { ...enabled, order: 5 },
  auto: { ...nonDefault(flag, true), trim: true, fallback: true },
}

const categoryOrder = xmlOrder(categoryAxis)
const visibility = { hidden: { ...enabled, tag: "delete" } }
const crossBetween = { ...choice("between", "midCat"), trim: true }
const crossing = {
  crosses: { ...choice("min", "max"), trim: true },
  crossesAt: { read: (raw: string) => finite(Number.parseFloat(raw)), normalize: finite },
}

const unit = choice(
  "hundreds",
  "thousands",
  "tenThousands",
  "hundredThousands",
  "millions",
  "tenMillions",
  "hundredMillions",
  "billions",
  "trillions",
)

export function parseAxisInfo(
  axis: XmlElement,
  familyDefaultCrossBetween: ChartAxisCrossBetween,
): ChartAxisInfo | undefined {
  const out: ChartAxisInfo = {}
  readTitle(axis, out, "axisTitle")
  setDefined(out, "gridlines", parseAxisGridlines(axis))
  setDefined(out, "scale", parseAxisScale(axis))
  setDefined(out, "numberFormat", parseAxisNumberFormat(axis))
  readFields(axis, ticks, out)
  const labels = findChild(axis, "txPr")
  if (labels) {
    setDefined(out, "labelRotation", parseRotation(labels))
    readRun(resolveParagraphDefRPr(labels), out, "label")
  }
  setDefined(out, "reverse", parseAxisReverse(axis))
  if (axis.local === "catAx") readFields(axis, categoryAxis, out)
  else if (axis.local === "dateAx") readFields(axis, dateAxis, out)
  readFields(axis, visibility, out)
  const crossesPair = parseAxisCrosses(axis)
  setDefined(out, "crosses", crossesPair.crosses)
  setDefined(out, "crossesAt", crossesPair.crossesAt)
  setDefined(out, "dispUnits", axis.local === "valAx" ? parseAxisDispUnits(axis) : undefined)
  const parsedCrossBetween = axis.local === "valAx" ? parseAxisCrossBetween(axis) : undefined
  setDefined(
    out,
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
  return readField(axis, localName, { ...tick, omit: defaultValue })
}

export const parseAxisTickLblPos: Reader<ChartAxisTickLabelPosition> = (el) =>
  readField(el, "tickLblPos", ticks.tickLblPos)
export function parseAxisReverse(axis: XmlElement): boolean | undefined {
  const scaling = findChild(axis, "scaling")
  return scaling && findChild(scaling, "orientation")?.attrs.val?.trim() === "maxMin"
    ? true
    : undefined
}

export function parseAxisSkip(
  axis: XmlElement,
  localName: "tickLblSkip" | "tickMarkSkip",
): number | undefined {
  return readField(axis, localName, skip)
}

export const parseAxisLblOffset: Reader<number> = (el) =>
  readField(el, "lblOffset", dateAxis.lblOffset)
export const parseAxisLblAlgn: Reader<ChartAxisLabelAlign> = (el) =>
  readField(el, "lblAlgn", dateAxis.lblAlgn)
export const parseAxisNoMultiLvlLbl: Reader<boolean> = (el) =>
  readField(el, "noMultiLvlLbl", categoryAxis.noMultiLvlLbl)
export const parseAxisAuto: Reader<boolean> = (el) => readField(el, "auto", categoryAxis.auto)
export const parseAxisHidden: Reader<boolean> = (el) => readField(el, "hidden", visibility.hidden)

export function parseAxisLabelRotation(axis: XmlElement): number | undefined {
  return parseRotation(findChild(axis, "txPr"))
}

export function parseAxisTitleOverlay(axis: XmlElement): boolean | undefined {
  const title = findChild(axis, "title")
  return title && parseOverlay(title)
}

export const parseAxisLabelFontSize: Reader<number> = (host) =>
  readRunField(host, "label", "fontSize")
export const parseAxisLabelBold: Reader<boolean> = (host) => readRunField(host, "label", "bold")
export const parseAxisLabelItalic: Reader<boolean> = (host) => readRunField(host, "label", "italic")
export const parseAxisLabelColor: Reader<ChartColor> = (host) =>
  readRunField(host, "label", "color")
export const parseAxisLabelStrike: Reader<boolean> = (host) =>
  readRunField(host, "label", "strikethrough")
export const parseAxisLabelUnderline: Reader<boolean> = (host) =>
  readRunField(host, "label", "underline")
export const parseAxisLabelFontFamily: Reader<string> = (host) =>
  readRunField(host, "label", "fontFamily")

type CrossesPair = Pick<ChartAxisInfo, "crosses" | "crossesAt">
export function parseAxisCrosses(axis: XmlElement): CrossesPair {
  const crossesAt = readField(axis, "crossesAt", crossing.crossesAt)
  if (crossesAt !== undefined) return { crossesAt }
  const crosses = readField(axis, "crosses", crossing.crosses)
  return crosses ? { crosses } : {}
}

export function parseAxisDispUnits(axis: XmlElement): ChartAxisDispUnits | undefined {
  const el = findChild(axis, "dispUnits")
  if (!el) return undefined
  const out: ChartAxisDispUnits = {}
  const n = Number.parseFloat(findChild(el, "custUnit")?.attrs.val ?? "")
  if (Number.isFinite(n) && n > 0) out.custUnit = n
  else {
    const name = unit.normalize(findChild(el, "builtInUnit")?.attrs.val?.trim())
    if (!name) return undefined
    out.unit = name
  }
  const label = findChild(el, "dispUnitsLbl")
  if (!label) return out
  out.showLabel = true
  const tx = findChild(label, "tx")
  const rich = tx && findChild(tx, "rich")
  if (!rich) return out
  const lines: string[] = []
  for (const p of childElements(rich)) {
    if (p.local !== "p") continue
    const parts: string[] = []
    for (const run of childElements(p)) {
      if (run.local !== "r") continue
      for (const t of childElements(run)) {
        if (t.local === "t") parts.push(t.children.filter((c) => typeof c === "string").join(""))
      }
    }
    if (parts.length) lines.push(parts.join(""))
  }
  const text = lines.join("\n").trim()
  if (text) out.customLabel = text
  return out
}

export const parseAxisCrossBetween: Reader<ChartAxisCrossBetween> = (el) =>
  readField(el, "crossBetween", crossBetween)
const decimal = {
  read: (raw: string) => (raw.trim() ? finite(Number(raw)) : undefined),
  normalize: finite,
}

const limits = { min: { ...decimal, order: 2 }, max: { ...decimal, order: 1 } }
const bounds = xmlOrder(limits)
const log = { logBase: decimal }
const scalingFields = { ...limits, ...log }
const positive = {
  read: (raw: string) => positiveNumber(Number(raw)),
  normalize: positiveNumber,
}

function positiveNumber(value: unknown) {
  const n = finite(value)
  return n !== undefined && n > 0 ? n : undefined
}

const units = { majorUnit: positive, minorUnit: positive }
const scaleFields = { ...limits, ...units, ...log }

export function parseAxisScale(axis: XmlElement): ChartAxisScale | undefined {
  const out: ChartAxisScale = {}
  const scaling = findChild(axis, "scaling")
  if (scaling) {
    readFields(scaling, scalingFields, out)
  }
  readFields(axis, units, out)
  return Object.keys(out).length ? out : undefined
}

export function parseAxisNumberFormat(axis: XmlElement): ChartAxisNumberFormat | undefined {
  return parseNumberFormat(axis, parseBoolAttr)
}

const gridlines = {
  major: { ...presence, tag: "majorGridlines" },
  minor: { ...presence, tag: "minorGridlines" },
}
export function parseAxisGridlines(axis: XmlElement): ChartAxisGridlines | undefined {
  const out: ChartAxisGridlines = {}
  readFields(axis, gridlines, out)
  return out.major || out.minor ? out : undefined
}

export const parseAutoTitleDeleted: Reader<boolean> = (el) =>
  readField(el, "autoTitleDeleted", trueOnly)

type WriteAxis = NonNullable<SheetChart["axes"]>["x"]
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

export function cloneScale(source: ChartAxisScale): ChartAxisScale | undefined {
  const out: ChartAxisScale = {}
  cloneFields(scaleFields, source, undefined, out)
  return Object.keys(out).length ? out : undefined
}

function writeScale(source: ChartAxisScale | undefined) {
  const scale = source && cloneScale(source)
  if (!scale) return undefined
  if (scale.min !== undefined && scale.max !== undefined && scale.min >= scale.max) delete scale.max
  if (scale.logBase !== undefined && (scale.logBase < 2 || scale.logBase > 1000))
    delete scale.logBase
  return scale
}
export { normalizeNumberFormat as normalizeAxisNumberFormat }
export const normalizeAxisSkip: (n: number | undefined) => number | undefined = skip.normalize

function buildAxisScaling(scale: ChartAxisScale | undefined, reverse: boolean): string {
  const children: string[] = []
  if (scale) writeFields(children, log, scale)
  children.push(chartValue("orientation", reverse ? "maxMin" : "minMax"))
  if (scale) writeFields(children, bounds, scale)
  return xmlElement("c:scaling", undefined, children)
}

function buildAxisCrosses(axis: WriteAxis): string {
  const n = finite(axis?.crossesAt)
  return n !== undefined
    ? chartValue("crossesAt", n)
    : chartValue("crosses", crossing.crosses.normalize(axis?.crosses) ?? "autoZero")
}

export function normalizeAxisDispUnits(
  value: ChartAxisDispUnits | ChartAxisDispUnit | undefined,
): ChartAxisDispUnits | undefined {
  if (value === undefined) return undefined
  if (typeof value === "string") return unit.normalize(value) ? { unit: value } : undefined
  if (typeof value !== "object" || !value) return undefined
  const out: ChartAxisDispUnits = {}
  setDefined(out, "unit", unit.normalize(value.unit))
  setDefined(out, "custUnit", positiveNumber(value.custUnit))
  if (out.unit === undefined && out.custUnit === undefined) return undefined
  if (value.showLabel === true) out.showLabel = true
  setDefined(out, "customLabel", normalizeAxisTitle(value.customLabel))
  return out
}

export function buildAxisDispUnits(dispUnits: ChartAxisDispUnits | undefined): string[] {
  if (!dispUnits) return []
  const children: string[] = []
  if (dispUnits.custUnit !== undefined) {
    children.push(chartValue("custUnit", dispUnits.custUnit))
  } else if (dispUnits.unit !== undefined) {
    children.push(chartValue("builtInUnit", dispUnits.unit))
  } else {
    return []
  }
  const label = normalizeAxisTitle(dispUnits.customLabel)
  if (label) {
    const text = escapeXmlText(label)
    children.push(
      `<c:dispUnitsLbl><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></c:rich></c:tx></c:dispUnitsLbl>`,
    )
  } else if (dispUnits.showLabel === true) children.push("<c:dispUnitsLbl/>")
  return [xmlElement("c:dispUnits", undefined, children)]
}

export function buildBarAxes(orientation: "bar" | "column", axes: SheetChart["axes"]): string[] {
  if (!axes) return (defaults[orientation] ??= buildBarAxes(orientation, {}))
  const column = orientation === "column"
  return [
    buildAxis(axes.x, AXIS_ID_CAT, AXIS_ID_VAL, column ? "b" : "l", "category"),
    buildAxis(axes.y, AXIS_ID_VAL, AXIS_ID_CAT, column ? "l" : "b", "between"),
  ]
}

export function buildScatterAxes(axes: SheetChart["axes"]): string[] {
  if (!axes) return (defaults.scatter ??= buildScatterAxes({}))
  return [
    buildAxis(axes.x, AXIS_ID_VAL_X, AXIS_ID_VAL_Y, "b", "midCat"),
    buildAxis(axes.y, AXIS_ID_VAL_Y, AXIS_ID_VAL_X, "l", "midCat"),
  ]
}

function buildAxis(
  axis: WriteAxis,
  id: number,
  crossId: number,
  position: "b" | "l",
  mode: "category" | ChartAxisCrossBetween,
): string {
  const scale = writeScale(axis?.scale)
  const children = [chartValue("axId", id), buildAxisScaling(scale, axis?.reverse === true)]
  writeFields(children, visibility, axis ?? {})
  children.push(chartValue("axPos", position))
  if (axis?.gridlines) writeFields(children, gridlines, axis.gridlines)
  const title = normalizeAxisTitle(axis?.title)
  if (axis && title) children.push(buildTitle(title, axis, "axisTitle"))
  if (axis) {
    buildNumberFormat(children, axis.numberFormat)
    writeFields(children, ticks, axis)
    const labels = buildTxPr(axis, "label", normalizeTitleRotation(axis.labelRotation))
    if (labels) children.push(labels)
  }
  children.push(chartValue("crossAx", crossId), buildAxisCrosses(axis))
  if (mode === "category") {
    writeFields(children, categoryOrder, axis ?? {})
    return xmlElement("c:catAx", undefined, children)
  }
  children.push(chartValue("crossBetween", crossBetween.normalize(axis?.crossBetween) ?? mode))
  if (scale) writeFields(children, units, scale)
  children.push(...buildAxisDispUnits(normalizeAxisDispUnits(axis?.dispUnits)))
  return xmlElement("c:valAx", undefined, children)
}

const defaults: Partial<Record<"bar" | "column" | "scatter", string[]>> = {}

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
  const out: ChartAxisInfo = {}
  const title = applyOverride(from.title, override?.title)
  if (title !== undefined) {
    out.title = title
    cloneTitleStyle(from, override, out, "axisTitle")
  }
  setDefined(out, "gridlines", applyGridlinesOverride(from.gridlines, override?.gridlines))
  setDefined(out, "scale", applyScaleOverride(from.scale, override?.scale))
  setDefined(
    out,
    "numberFormat",
    applyNumberFormatOverride(from.numberFormat, override?.numberFormat),
  )
  cloneFields(ticks, from, override, out)
  setDefined(
    out,
    "labelRotation",
    normalizeTitleRotation(applyOverride(from.labelRotation, override?.labelRotation)),
  )
  cloneRun(from, override, out, "label")
  const reverse = applyHiddenOverride(from.reverse, override?.reverse)
  if (side === "x") setDefined(out, "reverse", reverse)
  if (category) cloneFields(categoryAxis, from, override, out)
  cloneFields(visibility, from, override, out)
  if (side === "y") setDefined(out, "reverse", reverse)
  cloneFields<CrossesPair>(crossing, from, override, out)
  if (!category) {
    setDefined(out, "dispUnits", applyDispUnitsOverride(from.dispUnits, override?.dispUnits))
    setDefined(
      out,
      "crossBetween",
      applyCrossBetweenOverride(from.crossBetween, override?.crossBetween),
    )
  }
  return Object.keys(out).length ? out : undefined
}

export const applySkipOverride: Override<number> = resolver(skip.normalize)
export const applyLblOffsetOverride: Override<number> = resolver(dateAxis.lblOffset.normalize)
export const applyLblAlgnOverride: Override<ChartAxisLabelAlign> = resolver(
  dateAxis.lblAlgn.normalize,
)
export const applyHiddenOverride: Override<boolean> = resolver(enabled.normalize)
export { applyHiddenOverride as applyNoMultiLvlLblOverride }
export const applyAutoOverride: Override<boolean> = resolver(categoryAxis.auto.normalize)
export function applyGridlinesOverride(
  source: ChartAxisGridlines | undefined,
  override: ChartAxisGridlines | null | undefined,
): ChartAxisGridlines | undefined {
  const value = applyOverride(source, override)
  if (!value) return undefined
  const out: ChartAxisGridlines = {}
  if (override === undefined) {
    if (value.major) out.major = true
    if (value.minor) out.minor = true
  } else cloneFields(gridlines, value, undefined, out)
  return out.major || out.minor ? out : undefined
}

export function applyScaleOverride(
  source: ChartAxisScale | undefined,
  override: ChartAxisScale | null | undefined,
): ChartAxisScale | undefined {
  const value = applyOverride(source, override)
  return value ? cloneScale(value) : undefined
}

export const applyNumberFormatOverride: Override<ChartAxisNumberFormat> =
  resolver(normalizeNumberFormat)
export const applyTickMarkOverride: Override<ChartAxisTickMark> = resolver(tick.normalize)
export const applyTickLblPosOverride: Override<ChartAxisTickLabelPosition> = resolver(
  ticks.tickLblPos.normalize,
)
export const applyLabelFontSizeOverride: Override<number> = resolver(normalizeTitleFontSize)
export const applyLabelFontFamilyOverride: Override<string> = resolver(normalizeFontFamily)
const applyFlag: Override<boolean> = resolver(normalizeBoolFlag)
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

export function applyCrossesOverride(
  source: CrossesPair,
  override: { crosses?: ChartAxisCrosses | null; crossesAt?: number | null },
): CrossesPair {
  const out: CrossesPair = {}
  cloneFields<CrossesPair>(crossing, source, override, out)
  return out
}

export { normalizeAxisDispUnits as normalizeDispUnits }

export function applyDispUnitsOverride(
  source: ChartAxisDispUnits | undefined,
  override: ChartAxisDispUnits | ChartAxisDispUnit | null | undefined,
): ChartAxisDispUnits | undefined {
  return normalizeAxisDispUnits(applyOverride(source, override))
}

export const applyCrossBetweenOverride: Override<ChartAxisCrossBetween> = resolver(
  crossBetween.normalize,
)
