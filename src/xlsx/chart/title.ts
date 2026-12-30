import { property, cloneFormat } from "./format"
import { chartValue, type Reader } from "./fields"
import type {
  AxisFormatting,
  ChartFormatting,
  FormattingOverrides,
  DataFormatting,
  ChartColor,
  ChartLegendEntry,
  ChartManualLayout,
} from "./types"
import type { XmlElement } from "../../xml/parser"
import { xmlElement, xmlSelfClose, xmlEscape } from "../../xml/writer"
import {
  chartText,
  findChild,
  applyOverride,
  readBoolVal,
  parseBoolAttr,
  childElements,
  collectTextRuns,
  elementText,
} from "./util"
import { buildManualLayout, normalizeManualLayout, parseManualLayout } from "./layout"
import {
  parseSolidFill,
  buildSolidFill,
  buildShape,
  parseShape,
  cloneShape,
  normalizeChartColor,
  setDefined,
} from "./shape"
import {
  FONT_SZ_PER_POINT,
  normalizeTitleFontSize,
  TXPR_ROT_PER_DEGREE,
  ROTATION_MIN_DEG,
  ROTATION_MAX_DEG,
  normalizeBoolFlag,
  normalizeFontFamily,
  readUnderlineToken,
  parseFontSizeFromDefRPr,
  parseFontFamilyFromDefRPr,
  resolveTitleDefRPr,
  resolveParagraphDefRPr,
  resolveTxPrDefRPr,
} from "./text"

type TitleKind = "title" | "axisTitle"

function titleKeys(kind: TitleKind) {
  return {
    rotation: `${kind}Rotation`,
    layout: `${kind}Layout`,
    overlay: `${kind}Overlay`,
  } as const
}
const titles = { title: titleKeys("title"), axisTitle: titleKeys("axisTitle") }

type RunKind = TitleKind | "label" | "legend" | "entry" | "data"

type Run = Omit<ChartLegendEntry, "idx" | "delete">
type RunFields = ChartFormatting & AxisFormatting & DataFormatting & Run
type RunOverrides = FormattingOverrides<RunFields>

function runStyle(kind: RunKind | "table") {
  const title = kind === "title" || kind === "axisTitle"
  const prefix = kind === "entry" || kind === "data" || kind === "table" ? undefined : kind
  const compact = prefix === "legend" ? undefined : prefix
  const table = kind === "table"
  const fontSize = property(prefix ? `${prefix}FontSize` : "fontSize", normalizeTitleFontSize)
  const bold = property(prefix ? `${prefix}Bold` : "bold", normalizeBoolFlag)
  const italic = property(prefix ? `${prefix}Italic` : "italic", normalizeBoolFlag)
  const underline = property(prefix ? `${prefix}Underline` : "underline", normalizeBoolFlag)
  const strikethrough = property(
    compact ? `${compact}Strike` : kind === "legend" ? "legendStrikethrough" : "strikethrough",
    normalizeBoolFlag,
  )
  const color = property(
    compact
      ? `${compact}Color`
      : kind === "legend"
        ? "legendFontColor"
        : kind === "entry"
          ? "color"
          : "fontColor",
    normalizeChartColor,
  )
  const fontFamily = property(prefix ? `${prefix}FontFamily` : "fontFamily", normalizeFontFamily)

  // The models expose different key orders for the same run.
  const ordered: (keyof Run)[] = ["fontSize"]
  if (kind === "data" || table) ordered.push("color")
  ordered.push("bold", "italic")
  if (compact) ordered.push("color")
  if (title) ordered.push("strikethrough", "underline")
  else ordered.push("underline", "strikethrough")
  if (kind === "legend" || kind === "entry") ordered.push("color")
  ordered.push("fontFamily")
  const style = {
    fontSize,
    bold,
    italic,
    underline,
    strikethrough,
    color,
    fontFamily,
  }
  return { ...style, ordered: ordered.map((name) => ({ name, ...style[name] })) }
}

const runs = {
  title: runStyle("title"),
  axisTitle: runStyle("axisTitle"),
  label: runStyle("label"),
  legend: runStyle("legend"),
  entry: runStyle("entry"),
  data: runStyle("data"),
  table: runStyle("table"),
}

type ReadKind = RunKind | "table"

function readFlag(raw: string, kind: ReadKind) {
  if (kind === "table") return readBoolVal(raw)
  if (kind === "entry" || kind === "legend" || kind === "data") return readBoolVal(raw) || undefined
  return parseBoolAttr(raw) || undefined
}

const runReaders: { [K in keyof Run]-?: (el: XmlElement, kind: ReadKind) => Run[K] } = {
  fontSize: parseFontSizeFromDefRPr,
  bold: (el, kind) => readFlag(el.attrs.b, kind),
  italic: (el, kind) => readFlag(el.attrs.i, kind),
  underline: (el, kind) =>
    kind === "table" ? readUnderlineToken(el.attrs.u) : el.attrs.u === "sng" || undefined,
  strikethrough: (el) => el.attrs.strike === "sngStrike" || undefined,
  color: (el, kind) => parseSolidFill(el, kind === "entry" ? "series" : "chart"),
  fontFamily: parseFontFamilyFromDefRPr,
}

function runElement(host: XmlElement, kind: ReadKind) {
  return kind === "title" || kind === "axisTitle"
    ? resolveTitleDefRPr(host)
    : resolveTxPrDefRPr(host)
}

export function readRunField<K extends keyof Run>(
  host: XmlElement,
  kind: ReadKind,
  key: K,
): Run[K] {
  const parent = kind === "legend" ? findChild(host, "legend") : host
  const el = parent && runElement(parent, kind)
  return el && (runReaders[key](el, kind) as Run[K])
}

export function parseRun(host: XmlElement, out: RunFields, kind: ReadKind): void {
  readRun(runElement(host, kind), out, kind)
}

export function readRun(el: XmlElement | undefined, out: RunFields, kind: ReadKind): void {
  if (!el) return
  for (const { name, key } of runs[kind].ordered) setDefined(out, key, runReaders[name](el, kind))
}

export { normalizeTitleFontSize }
export function normalizeTitleRotation(value: number | undefined): number | undefined {
  if (typeof value !== "number" || !Number.isFinite(value)) return undefined
  let degrees = Math.round(value)
  if (degrees < ROTATION_MIN_DEG) degrees = ROTATION_MIN_DEG
  else if (degrees > ROTATION_MAX_DEG) degrees = ROTATION_MAX_DEG
  if (degrees === 0) return undefined
  return degrees
}

function normalizeRun(source: RunFields, kind: RunKind): Run {
  const fields = runs[kind]
  return {
    fontSize: fields.fontSize.get(source),
    bold: fields.bold.get(source),
    italic: fields.italic.get(source),
    strikethrough: fields.strikethrough.get(source),
    underline: fields.underline.get(source),
    color: fields.color.get(source),
    fontFamily: fields.fontFamily.get(source),
  }
}

export function cloneRun(
  source: RunFields,
  override: RunOverrides | undefined,
  out: RunFields,
  kind: RunKind,
): void {
  cloneFormat(runs[kind].ordered, source, override, out)
}

function buildRun(run: Run, kind: RunKind, withText?: string) {
  const title = kind === "title" || kind === "axisTitle"
  const size = run.fontSize ?? (kind === "title" ? 14 : kind === "axisTitle" ? 10 : undefined)
  const bold = run.bold ?? (title ? false : undefined)
  let attrs = size === undefined ? "" : ` sz="${size * FONT_SZ_PER_POINT}"`
  if (bold !== undefined) attrs += bold ? ' b="1"' : ' b="0"'
  if (run.italic === true) attrs += ' i="1"'
  else if (!title && run.italic === false) attrs += ' i="0"'
  if (run.underline === true) attrs += ' u="sng"'
  else if (!title && kind !== "label" && run.underline === false) attrs += ' u="none"'
  if (run.strikethrough === true) attrs += ' strike="sngStrike"'
  let children = run.color === undefined ? "" : buildSolidFill(run.color)
  if (run.fontFamily) children += xmlSelfClose("a:latin", { typeface: chartText(run.fontFamily) })
  const defaults = children ? `<a:defRPr${attrs}>${children}</a:defRPr>` : `<a:defRPr${attrs}/>`
  const paragraph = `<a:pPr>${defaults}</a:pPr>`
  if (withText === undefined) return paragraph + '<a:endParaRPr lang="en-US"/>'
  const runProps = children
    ? `<a:rPr lang="en-US"${attrs}>${children}</a:rPr>`
    : `<a:rPr lang="en-US"${attrs}/>`
  return (
    paragraph +
    "<a:r>" +
    runProps +
    xmlElement("a:t", undefined, xmlEscape(chartText(withText))) +
    "</a:r>"
  )
}

export function buildTxPr(
  source: RunFields,
  kind: "label" | "legend" | "entry" | "data",
  rotation?: number,
): string | undefined {
  const run = kind === "entry" ? source : normalizeRun(source, kind)
  if (
    rotation === undefined &&
    run.fontSize === undefined &&
    run.bold === undefined &&
    run.italic === undefined &&
    run.underline === undefined &&
    run.color === undefined &&
    run.fontFamily === undefined &&
    (run.strikethrough === undefined ||
      (run.strikethrough === false && (kind === "legend" || kind === "data")))
  )
    return undefined
  const body =
    rotation === undefined ? "<a:bodyPr/>" : `<a:bodyPr rot="${rotation * TXPR_ROT_PER_DEGREE}"/>`
  return `<c:txPr>${body}<a:lstStyle/><a:p>${buildRun(run, kind)}</a:p></c:txPr>`
}

export function parseRotation(body: XmlElement | undefined): number | undefined {
  const raw = body && findChild(body, "bodyPr")?.attrs.rot
  return raw === undefined
    ? undefined
    : normalizeTitleRotation(Number.parseInt(raw, 10) / TXPR_ROT_PER_DEGREE)
}

export function parseTitleRotation(host: XmlElement): number | undefined {
  const title = findChild(host, "title")
  const tx = title && findChild(title, "tx")
  return parseRotation(tx && findChild(tx, "rich"))
}

export function parseTitle(chartEl: XmlElement): string | undefined {
  const title = findChild(chartEl, "title")
  if (!title) return undefined
  const tx = findChild(title, "tx")
  return tx && titleText(tx, findChild(tx, "rich"))
}

function titleText(tx: XmlElement, rich: XmlElement | undefined) {
  if (rich) {
    const parts: string[] = []
    collectTextRuns(rich, parts)
    const joined = parts.join("").trim()
    return joined.length > 0 ? joined : undefined
  }
  const strRef = findChild(tx, "strRef")
  if (strRef) {
    const cache = findChild(strRef, "strCache")
    if (cache) {
      for (const pt of childElements(cache)) {
        if (pt.local !== "pt") continue
        const v = findChild(pt, "v")
        if (v) {
          const text = elementText(v).trim()
          if (text.length > 0) return text
        }
      }
    }
  }
  return undefined
}

type TitleFields = ChartFormatting & AxisFormatting
type TitleOverrides = FormattingOverrides<TitleFields>

export function parseOverlay(parent: XmlElement): true | undefined {
  return readBoolVal(findChild(parent, "overlay")?.attrs.val) || undefined
}

export function readTitle(
  host: XmlElement,
  out: TitleFields & { title?: string },
  kind: TitleKind,
): void {
  const title = findChild(host, "title")
  if (!title) return
  const tx = findChild(title, "tx")
  const rich = tx && findChild(tx, "rich")
  if (tx) setDefined(out, "title", titleText(tx, rich))
  const { rotation, layout, overlay } = titles[kind]
  if (kind === "title") setDefined(out, overlay, parseOverlay(title))
  setDefined(out, rotation, parseRotation(rich))
  if (rich) readRun(resolveParagraphDefRPr(rich), out, kind)
  if (kind === "axisTitle") setDefined(out, overlay, parseOverlay(title))
  setDefined(out, layout, parseManualLayout(title))
  parseShape(title, out, kind)
}

export function cloneLayout(
  source: ChartManualLayout | undefined,
  override: ChartManualLayout | null | undefined,
): ChartManualLayout | undefined {
  return normalizeManualLayout(applyOverride(source, override))
}

export function cloneTitleStyle(
  source: TitleFields,
  override: TitleOverrides | undefined,
  out: TitleFields,
  kind: TitleKind,
): void {
  if (kind === "title") {
    setDefined(out, "titleOverlay", applyOverride(source.titleOverlay, override?.titleOverlay))
  }
  const { rotation, layout } = titles[kind]
  setDefined(
    out,
    rotation,
    normalizeTitleRotation(applyOverride(source[rotation], override?.[rotation])),
  )
  cloneRun(source, override, out, kind)
  if (kind === "axisTitle") {
    setDefined(
      out,
      "axisTitleOverlay",
      normalizeBoolFlag(applyOverride(source.axisTitleOverlay, override?.axisTitleOverlay)),
    )
  }
  setDefined(out, layout, cloneLayout(source[layout], override?.[layout]))
  cloneShape(source, override, out, kind)
}

export function buildTitle(title: string, source: TitleFields, kind: TitleKind): string {
  const keys = titles[kind]
  const rot = (normalizeTitleRotation(source[keys.rotation]) ?? 0) * TXPR_ROT_PER_DEGREE
  const run = normalizeRun(source, kind)
  const layoutXml = buildManualLayout(normalizeManualLayout(source[keys.layout]))
  const overlay = source[keys.overlay] === true
  const body = `<a:bodyPr rot="${rot}" spcFirstLastPara="1" vertOverflow="ellipsis" wrap="square" anchor="ctr" anchorCtr="1"/>`
  const titleChildren = [
    `<c:tx><c:rich>${body}<a:lstStyle/><a:p>${buildRun(run, kind, title)}</a:p></c:rich></c:tx>`,
  ]
  if (layoutXml !== undefined) {
    titleChildren.push(layoutXml)
  }
  titleChildren.push(chartValue("overlay", overlay ? 1 : 0))

  const shape = buildShape(source, kind)
  if (shape) titleChildren.push(shape)
  return xmlElement("c:title", undefined, titleChildren)
}

export const parseTitleFontSize: Reader<number> = (host) => readRunField(host, "title", "fontSize")
export const parseTitleBold: Reader<boolean> = (host) => readRunField(host, "title", "bold")
export const parseTitleItalic: Reader<boolean> = (host) => readRunField(host, "title", "italic")
export const parseTitleColor: Reader<ChartColor> = (host) => readRunField(host, "title", "color")
export const parseTitleStrike: Reader<boolean> = (host) =>
  readRunField(host, "title", "strikethrough")
export const parseTitleUnderline: Reader<boolean> = (host) =>
  readRunField(host, "title", "underline")
export const parseTitleFontFamily: Reader<string> = (host) =>
  readRunField(host, "title", "fontFamily")
