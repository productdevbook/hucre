import type { XmlElement } from "../../xml/parser"
import { xmlSelfClose } from "../../xml/writer"
import type { ChartAxisNumberFormat } from "./types"
import { chartText, findChild } from "./util"

export function parseNumberFormat(
  el: XmlElement,
  readFlag: (raw: string) => boolean | undefined,
): ChartAxisNumberFormat | undefined {
  const attrs = findChild(el, "numFmt")?.attrs
  if (!attrs?.formatCode) return undefined
  return normalizeNumberFormat({
    formatCode: attrs.formatCode,
    sourceLinked: attrs.sourceLinked !== undefined && readFlag(attrs.sourceLinked),
  })
}

export function normalizeNumberFormat(
  value: ChartAxisNumberFormat | undefined,
): ChartAxisNumberFormat | undefined {
  const formatCode = value?.formatCode
  if (!formatCode || typeof formatCode !== "string") return undefined
  return value?.sourceLinked === true ? { formatCode, sourceLinked: true } : { formatCode }
}

export function buildNumberFormat(
  children: string[],
  value: ChartAxisNumberFormat | undefined,
): void {
  const fmt = normalizeNumberFormat(value)
  if (fmt)
    children.push(
      xmlSelfClose("c:numFmt", {
        formatCode: chartText(fmt.formatCode),
        sourceLinked: fmt.sourceLinked ? 1 : 0,
      }),
    )
}
