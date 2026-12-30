import type { ChartMarker } from "../../_types"
import type { XmlElement } from "../../xml/parser"
import { xmlElement } from "../../xml/writer"
import {
  choice,
  cloneFields,
  finite,
  integer,
  readFields,
  writeFields,
  type Fields,
} from "./fields"
import { buildSpPr, normalizeRgbHex, parseSolidFill, setDefined } from "./shape"
import { findChild } from "./util"

const size = integer(2, 72, "clamp")
const markerFields = {
  symbol: {
    raw: true,
    ...choice(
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
    ),
  },
  size: {
    ...size,
    clone: finite,
    read: (raw: string) => size.normalize(Number.parseInt(raw, 10)),
  },
} satisfies Fields<ChartMarker>

export function parseMarker(ser: XmlElement): ChartMarker | undefined {
  const el = findChild(ser, "marker")
  if (!el) return undefined
  const out: ChartMarker = {}
  readFields(el, markerFields, out)
  const spPr = findChild(el, "spPr")
  if (spPr) {
    setDefined(out, "fill", parseSolidFill(spPr, "entry"))
    const line = findChild(spPr, "ln")
    if (line) setDefined(out, "line", parseSolidFill(line, "entry"))
  }
  return Object.keys(out).length ? out : undefined
}

export function buildSeriesMarker(marker: ChartMarker | undefined): string | undefined {
  if (!marker) return undefined
  const children: string[] = []
  writeFields(children, markerFields, marker)
  const shape = buildSpPr({
    fill: normalizeRgbHex(marker.fill),
    color: normalizeRgbHex(marker.line),
  })
  if (shape) children.push(shape)
  return children.length ? xmlElement("c:marker", undefined, children) : undefined
}

export function cloneMarker(source: ChartMarker): ChartMarker | undefined {
  const out: ChartMarker = {}
  cloneFields(markerFields, source, undefined, out)
  if (typeof source.fill === "string" && source.fill.length > 0) out.fill = source.fill
  if (typeof source.line === "string" && source.line.length > 0) out.line = source.line
  return Object.keys(out).length ? out : undefined
}
