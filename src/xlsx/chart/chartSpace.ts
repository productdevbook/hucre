import { setDefined } from "./shape"
import type { Chart, ChartProtection, SheetChart } from "./types"
import type { CloneChartOptions } from "../chart-clone"
import type { XmlElement } from "../../xml/parser"
import { xmlElement } from "../../xml/writer"
import { choice, flag, integer, readFields, writeFields, xmlOrder, type Fields } from "./fields"
import { chartText, applyOverride, findChild } from "./util"

function language(value: unknown) {
  return typeof value === "string" && /^[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8})*$/.test(value)
    ? value
    : undefined
}

const visible = { ...flag, omit: true, fallback: true }
const blanks = {
  dispBlanksAs: { ...choice("gap", "zero", "span"), omit: "gap", fallback: "gap" },
} satisfies Fields<Chart>
const display = { plotVisOnly: { ...visible, order: -1 }, showDLblsOverMax: visible }
const space = {
  roundedCorners: { ...flag, omit: false, fallback: false, order: 3 },
  style: { ...integer(1, 48), order: 4 },
  lang: {
    read: language,
    normalize: (v: unknown) => (typeof v === "string" ? language(chartText(v)) : undefined),
    order: 2,
  },
  date1904: {
    ...flag,
    omit: false,
    normalize: (v: unknown) => (v === true ? true : undefined),
    order: 1,
  },
} satisfies Fields<Chart>
const settings = { ...blanks, ...display }
const chartOrder = xmlOrder(settings)
const spaceOrder = xmlOrder(space)
const locked = { ...flag, fallback: false }
const protection = {
  chartObject: locked,
  data: locked,
  formatting: locked,
  selection: locked,
  userInterface: locked,
} satisfies Fields<ChartProtection>

export function readChartSettings(chart: XmlElement, root: XmlElement, out: Chart): void {
  readFields(chart, settings, out)
  readFields(root, space, out)
  const el = findChild(root, "protection")
  if (el) {
    out.protection = {}
    readFields(el, protection, out.protection)
  }
}

export function writeChartSettings(chart: SheetChart, children: string[], root: string[]): void {
  writeFields(children, chartOrder, chart)
  writeFields(root, spaceOrder, chart)
  const raw = chart.protection
  if (raw !== undefined && raw !== false) {
    const flags: string[] = []
    writeFields(flags, protection, raw === true ? {} : raw)
    root.push(xmlElement("c:protection", undefined, flags))
  }
}

export function cloneChartSettings(
  source: Chart,
  options: CloneChartOptions,
  out: SheetChart,
): void {
  setDefined(out, "dispBlanksAs", applyOverride(source.dispBlanksAs, options.dispBlanksAs))
  setDefined(out, "varyColors", applyOverride(source.varyColors, options.varyColors))
  setDefined(out, "plotVisOnly", applyOverride(source.plotVisOnly, options.plotVisOnly))
  setDefined(
    out,
    "showDLblsOverMax",
    applyOverride(source.showDLblsOverMax, options.showDLblsOverMax),
  )
  setDefined(out, "roundedCorners", applyOverride(source.roundedCorners, options.roundedCorners))
  setDefined(out, "style", applyOverride(source.style, options.style))
  setDefined(out, "lang", applyOverride(source.lang, options.lang))
  if (applyOverride(source.date1904, options.date1904) === true) out.date1904 = true
}
