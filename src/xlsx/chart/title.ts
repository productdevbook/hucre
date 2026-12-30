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
  findChild,
  applyOverride,
  readBoolVal,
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
  FONT_SIZE_MIN_PT,
  FONT_SIZE_MAX_PT,
  TXPR_ROT_PER_DEGREE,
  ROTATION_MIN_DEG,
  ROTATION_MAX_DEG,
  normalizeBoolFlag,
  normalizeFontFamily,
  parseSingleStrike,
  parseSingleUnderline,
  readUnderlineToken,
  parseFontSizeFromDefRPr,
  parseFontFamilyFromDefRPr,
  parseFontColorFromDefRPr,
  parseTextBold,
  parseTextItalic,
  parseStrictBold,
  parseStrictItalic,
  resolveTitleDefRPr,
  resolveTxPrDefRPr,
} from "./text"

type TitleKind = "title" | "axisTitle"

type RunKind = TitleKind | "label" | "legend" | "entry" | "data"

type RunPrefix = TitleKind | "label" | "legend"
interface RunKeys {
  size: "fontSize" | `${RunPrefix}FontSize`
  bold: "bold" | `${RunPrefix}Bold`
  italic: "italic" | `${RunPrefix}Italic`
  underline: "underline" | `${RunPrefix}Underline`
  strike: "strikethrough" | "legendStrikethrough" | `${TitleKind | "label"}Strike`
  color: "color" | "fontColor" | "legendFontColor" | `${TitleKind | "label"}Color`
  family: "fontFamily" | `${RunPrefix}FontFamily`
}

function runKeys(prefix: RunPrefix): RunKeys {
  return {
    size: `${prefix}FontSize`,
    bold: `${prefix}Bold`,
    italic: `${prefix}Italic`,
    underline: `${prefix}Underline`,
    family: `${prefix}FontFamily`,
    color: prefix === "legend" ? "legendFontColor" : `${prefix}Color`,
    strike: prefix === "legend" ? "legendStrikethrough" : `${prefix}Strike`,
  }
}

const dataKeys: RunKeys = {
  size: "fontSize",
  bold: "bold",
  italic: "italic",
  underline: "underline",
  strike: "strikethrough",
  color: "fontColor",
  family: "fontFamily",
}
const runs: Record<RunKind, RunKeys> = {
  title: runKeys("title"),
  axisTitle: runKeys("axisTitle"),
  label: runKeys("label"),
  legend: runKeys("legend"),
  entry: { ...dataKeys, color: "color" },
  data: dataKeys,
}

type RunFields = ChartFormatting & AxisFormatting & DataFormatting & Run
type RunOverrides = FormattingOverrides<RunFields>

type Run = Omit<ChartLegendEntry, "idx" | "delete">

// The public models expose different property orders for the same run.
function storeRun(out: RunFields, kind: RunKind, run: Run): void {
  const k = runs[kind]
  setDefined(out, k.size, run.fontSize)
  if (kind === "data") setDefined(out, k.color, run.color)
  setDefined(out, k.bold, run.bold)
  setDefined(out, k.italic, run.italic)

  const title = kind === "title" || kind === "axisTitle"
  if (title || kind === "label") setDefined(out, k.color, run.color)
  if (title) setDefined(out, k.strike, run.strikethrough)
  setDefined(out, k.underline, run.underline)
  if (!title) setDefined(out, k.strike, run.strikethrough)
  if (kind === "legend" || kind === "entry") setDefined(out, k.color, run.color)
  setDefined(out, k.family, run.fontFamily)
}

export function readRun(host: XmlElement, kind: RunKind | "table"): Run | undefined {
  const title = kind === "title" || kind === "axisTitle"
  const run = title ? resolveTitleDefRPr(host) : resolveTxPrDefRPr(host)
  if (!run) return undefined
  const lenient = title || kind === "label"
  const bold = lenient ? parseTextBold : parseStrictBold
  const italic = lenient ? parseTextItalic : parseStrictItalic
  return {
    fontSize: parseFontSizeFromDefRPr(run),
    bold: kind === "table" ? readBoolVal(run.attrs.b) : bold(run),
    italic: kind === "table" ? readBoolVal(run.attrs.i) : italic(run),
    underline: kind === "table" ? readUnderlineToken(run.attrs.u) : parseSingleUnderline(run),
    strikethrough: parseSingleStrike(run),
    color: kind === "entry" ? parseSolidFill(run, "entry") : parseFontColorFromDefRPr(run),
    fontFamily: parseFontFamilyFromDefRPr(run),
  }
}

export function parseRun(host: XmlElement, out: RunFields, kind: RunKind | "table"): void {
  const run = readRun(host, kind)
  if (run) storeRun(out, kind === "table" ? "data" : kind, run)
}

export function normalizeTitleFontSize(value: number | undefined): number | undefined {
  if (typeof value !== "number" || !Number.isFinite(value)) return undefined
  const points = Math.round(value * 2) / 2
  if (points < FONT_SIZE_MIN_PT || points > FONT_SIZE_MAX_PT) return undefined
  return points
}

export function normalizeTitleRotation(value: number | undefined): number | undefined {
  if (typeof value !== "number" || !Number.isFinite(value)) return undefined
  let degrees = Math.round(value)
  if (degrees < ROTATION_MIN_DEG) degrees = ROTATION_MIN_DEG
  else if (degrees > ROTATION_MAX_DEG) degrees = ROTATION_MAX_DEG
  if (degrees === 0) return undefined
  return degrees
}

function normalizeRun(source: RunFields, kind: RunKind, override?: RunOverrides): Run {
  const k = runs[kind]
  return {
    fontSize: normalizeTitleFontSize(applyOverride(source[k.size], override?.[k.size])),
    bold: normalizeBoolFlag(applyOverride(source[k.bold], override?.[k.bold])),
    italic: normalizeBoolFlag(applyOverride(source[k.italic], override?.[k.italic])),
    underline: normalizeBoolFlag(applyOverride(source[k.underline], override?.[k.underline])),
    strikethrough: normalizeBoolFlag(applyOverride(source[k.strike], override?.[k.strike])),
    color: normalizeChartColor(applyOverride(source[k.color], override?.[k.color])),
    fontFamily: normalizeFontFamily(applyOverride(source[k.family], override?.[k.family])),
  }
}

export function cloneRun(
  source: RunFields,
  override: RunOverrides | undefined,
  out: RunFields,
  kind: RunKind,
): void {
  storeRun(out, kind, normalizeRun(source, kind, override))
}

function buildRun(run: Run, kind: RunKind, tag: "a:defRPr" | "a:rPr"): string {
  const title = kind === "title" || kind === "axisTitle"
  const defaultSize = kind === "title" ? 14 : kind === "axisTitle" ? 10 : undefined
  const size = run.fontSize ?? defaultSize
  const bold = run.bold ?? (title ? false : undefined)
  const attrs = {
    lang: tag === "a:rPr" ? "en-US" : undefined,
    sz: size === undefined ? undefined : size * FONT_SZ_PER_POINT,
    b: bold === undefined ? undefined : Number(bold),
    i: run.italic === true ? 1 : !title && run.italic === false ? 0 : undefined,
    u:
      run.underline === true
        ? "sng"
        : !title && kind !== "label" && run.underline === false
          ? "none"
          : undefined,
    strike: run.strikethrough === true ? "sngStrike" : undefined,
  }
  if (run.color === undefined && !run.fontFamily) return xmlSelfClose(tag, attrs)
  const children: string[] = []
  if (run.color !== undefined) children.push(buildSolidFill(run.color))
  if (run.fontFamily) children.push(xmlSelfClose("a:latin", { typeface: run.fontFamily }))
  return xmlElement(tag, attrs, children)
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
  return xmlElement("c:txPr", undefined, [
    xmlSelfClose("a:bodyPr", {
      rot: rotation === undefined ? undefined : rotation * TXPR_ROT_PER_DEGREE,
    }),
    xmlSelfClose("a:lstStyle"),
    xmlElement("a:p", undefined, [
      xmlElement("a:pPr", undefined, [buildRun(run, kind, "a:defRPr")]),
      xmlSelfClose("a:endParaRPr", { lang: "en-US" }),
    ]),
  ])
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
  if (!tx) return undefined
  const rich = findChild(tx, "rich")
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

export function parseTitleStyle(host: XmlElement, out: TitleFields, kind: TitleKind): void {
  const title = findChild(host, "title")
  if (!title) return
  if (kind === "title") setDefined(out, "titleOverlay", parseOverlay(title))
  setDefined(out, `${kind}Rotation`, parseTitleRotation(host))
  parseRun(host, out, kind)
  if (kind === "axisTitle") setDefined(out, "axisTitleOverlay", parseOverlay(title))
  setDefined(out, `${kind}Layout`, parseManualLayout(title))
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
  const rotation = `${kind}Rotation` as const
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
  const layout = `${kind}Layout` as const
  setDefined(out, layout, cloneLayout(source[layout], override?.[layout]))
  cloneShape(source, override, out, kind)
}

export function buildTitle(title: string, source: TitleFields, kind: TitleKind): string {
  const rot = (normalizeTitleRotation(source[`${kind}Rotation`]) ?? 0) * TXPR_ROT_PER_DEGREE
  const run = normalizeRun(source, kind)
  const defRPr = buildRun(run, kind, "a:defRPr")
  const rPr = buildRun(run, kind, "a:rPr")
  const layout = normalizeManualLayout(source[`${kind}Layout`])
  const overlay = source[`${kind}Overlay`] === true
  const layoutXml = buildManualLayout(layout)
  const titleChildren: string[] = [
    xmlElement("c:tx", undefined, [
      xmlElement("c:rich", undefined, [
        xmlElement(
          "a:bodyPr",
          {
            rot,
            spcFirstLastPara: 1,
            vertOverflow: "ellipsis",
            wrap: "square",
            anchor: "ctr",
            anchorCtr: 1,
          },
          [],
        ),
        xmlSelfClose("a:lstStyle"),
        xmlElement("a:p", undefined, [
          xmlElement("a:pPr", undefined, [defRPr]),
          xmlElement("a:r", undefined, [rPr, xmlElement("a:t", undefined, xmlEscape(title))]),
        ]),
      ]),
    ]),
  ]
  if (layoutXml !== undefined) {
    titleChildren.push(layoutXml)
  }
  titleChildren.push(xmlSelfClose("c:overlay", { val: overlay ? 1 : 0 }))

  const shape = buildShape(source, kind)
  if (shape) titleChildren.push(shape)
  return xmlElement("c:title", undefined, titleChildren)
}

export function parseTitleFontSize(chartEl: XmlElement): number | undefined {
  return readRun(chartEl, "title")?.fontSize
}

export function parseTitleBold(chartEl: XmlElement): boolean | undefined {
  return readRun(chartEl, "title")?.bold
}

export function parseTitleItalic(chartEl: XmlElement): boolean | undefined {
  return readRun(chartEl, "title")?.italic
}

export function parseTitleColor(chartEl: XmlElement): ChartColor | undefined {
  return readRun(chartEl, "title")?.color
}

export function parseTitleStrike(chartEl: XmlElement): boolean | undefined {
  return readRun(chartEl, "title")?.strikethrough
}

export function parseTitleUnderline(chartEl: XmlElement): boolean | undefined {
  return readRun(chartEl, "title")?.underline
}

export function parseTitleFontFamily(chartEl: XmlElement): string | undefined {
  return readRun(chartEl, "title")?.fontFamily
}
