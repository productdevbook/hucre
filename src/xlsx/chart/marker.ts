import type { ChartMarker, ChartMarkerSymbol } from "../../_types"
import type { XmlElement } from "../../xml/parser"
import { xmlElement, xmlSelfClose } from "../../xml/writer"
import { normalizeRgbHex } from "./shape"
import { findChild } from "./util"

/** Recognized marker symbols — mirrors OOXML `ST_MarkerStyle`. */
const VALID_MARKER_SYMBOLS: ReadonlySet<ChartMarkerSymbol> = new Set([
  "none",
  "auto",
  "circle",
  "square",
  "diamond",
  "triangle",
  "x",
  "star",
  "dot",
  "dash",
  "plus",
])

const MARKER_SIZE_MIN = 2
const MARKER_SIZE_MAX = 72

/**
 * Pull `<c:marker>` from a series or data point. Returns `undefined`
 * when the marker block is absent or carries no meaningful settings —
 * an empty `<c:marker/>` element collapses identically to absence
 * through the writer's elision logic, so omitting it keeps the parsed
 * shape minimal.
 *
 * Field semantics mirror {@link ChartMarker}: an unknown `<c:symbol>`
 * value is dropped (rather than surfaced), `<c:size>` outside the
 * 2..72 band is clamped, and the fill / outline colors come from
 * `<c:spPr><a:solidFill>` and `<c:spPr><a:ln><a:solidFill>`
 * respectively.
 */
export function parseMarker(ser: XmlElement): ChartMarker | undefined {
  const el = findChild(ser, "marker")
  if (!el) return undefined

  const out: ChartMarker = {}

  const sym = findChild(el, "symbol")
  if (sym) {
    const v = sym.attrs.val
    if (typeof v === "string" && VALID_MARKER_SYMBOLS.has(v as ChartMarkerSymbol)) {
      out.symbol = v as ChartMarkerSymbol
    }
  }

  const sizeEl = findChild(el, "size")
  if (sizeEl) {
    const v = sizeEl.attrs.val
    if (typeof v === "string") {
      const n = Number.parseInt(v, 10)
      if (Number.isFinite(n)) {
        // OOXML ST_MarkerSize is `xsd:unsignedByte` constrained to
        // 2..72; clamp anything outside that band on the way in so a
        // template with an out-of-range value still round-trips.
        if (n < 2) out.size = 2
        else if (n > 72) out.size = 72
        else out.size = n
      }
    }
  }

  const spPr = findChild(el, "spPr")
  if (spPr) {
    const fill = findChild(spPr, "solidFill")
    if (fill) {
      const srgb = findChild(fill, "srgbClr")
      const v = srgb?.attrs.val
      if (typeof v === "string") {
        const hex = v.replace(/^#/, "").toUpperCase()
        if (/^[0-9A-F]{6}$/.test(hex)) out.fill = hex
      }
    }
    const ln = findChild(spPr, "ln")
    if (ln) {
      const lnFill = findChild(ln, "solidFill")
      if (lnFill) {
        const srgb = findChild(lnFill, "srgbClr")
        const v = srgb?.attrs.val
        if (typeof v === "string") {
          const hex = v.replace(/^#/, "").toUpperCase()
          if (/^[0-9A-F]{6}$/.test(hex)) out.line = hex
        }
      }
    }
  }

  if (
    out.symbol === undefined &&
    out.size === undefined &&
    out.fill === undefined &&
    out.line === undefined
  ) {
    return undefined
  }
  return out
}

/**
 * Normalize a marker size to the OOXML 2..72 band (`ST_MarkerSize`).
 * Excel's UI clamps anything outside this range; we mirror that on the
 * write side so an out-of-range hint never reaches the chart XML.
 *
 * Returns `undefined` for non-finite values so the writer can elide
 * `<c:size>` (Excel falls back to its series-rotation default).
 */
function clampMarkerSize(value: number | undefined): number | undefined {
  if (value === undefined || !Number.isFinite(value)) return undefined
  const rounded = Math.round(value)
  if (rounded < MARKER_SIZE_MIN) return MARKER_SIZE_MIN
  if (rounded > MARKER_SIZE_MAX) return MARKER_SIZE_MAX
  return rounded
}

/**
 * Validate a marker symbol against the OOXML `ST_MarkerStyle` enum.
 * Returns `undefined` for unrecognized values so the writer can elide
 * `<c:symbol>` rather than emit a token Excel will reject.
 */
function normalizeMarkerSymbol(
  value: ChartMarkerSymbol | undefined,
): ChartMarkerSymbol | undefined {
  if (value === undefined) return undefined
  return VALID_MARKER_SYMBOLS.has(value) ? value : undefined
}

/**
 * Build a `<c:marker>` element for a series. Returns `undefined` when
 * the marker block carries no meaningful settings — an empty marker
 * element collapses to the inherited series-rotation default Excel
 * picks anyway, so omitting it keeps untouched XML byte-clean.
 */
export function buildSeriesMarker(marker: ChartMarker | undefined): string | undefined {
  if (!marker) return undefined
  const symbol = normalizeMarkerSymbol(marker.symbol)
  const size = clampMarkerSize(marker.size)
  const fill = normalizeRgbHex(marker.fill)
  const line = normalizeRgbHex(marker.line)

  if (symbol === undefined && size === undefined && !fill && !line) return undefined

  const children: string[] = []
  if (symbol !== undefined) children.push(xmlSelfClose("c:symbol", { val: symbol }))
  if (size !== undefined) children.push(xmlSelfClose("c:size", { val: size }))

  if (fill || line) {
    const spPrChildren: string[] = []
    if (fill) {
      spPrChildren.push(
        xmlElement("a:solidFill", undefined, [xmlSelfClose("a:srgbClr", { val: fill })]),
      )
    }
    if (line) {
      spPrChildren.push(
        xmlElement("a:ln", undefined, [
          xmlElement("a:solidFill", undefined, [xmlSelfClose("a:srgbClr", { val: line })]),
        ]),
      )
    }
    children.push(xmlElement("c:spPr", undefined, spPrChildren))
  }

  return xmlElement("c:marker", undefined, children)
}

export function cloneMarker(source: ChartMarker): ChartMarker | undefined {
  const out: ChartMarker = {}
  if (source.symbol !== undefined) out.symbol = source.symbol
  if (typeof source.size === "number" && Number.isFinite(source.size)) out.size = source.size
  if (typeof source.fill === "string" && source.fill.length > 0) out.fill = source.fill
  if (typeof source.line === "string" && source.line.length > 0) out.line = source.line
  return Object.keys(out).length > 0 ? out : undefined
}
