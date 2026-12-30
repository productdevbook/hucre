import type { XmlElement } from "../../xml/parser"
import type {
  ChartFormatting,
  AxisFormatting,
  DataFormatting,
  ChartLegendEntry,
  FormattingOverrides,
} from "./types"
import { applyOverride } from "./util"

type Model = ChartFormatting &
  AxisFormatting &
  DataFormatting &
  Omit<ChartLegendEntry, "idx" | "delete">
type Overrides = FormattingOverrides<Model>

export interface Property<T> {
  read(el: XmlElement): T
  get(source: Model): T
  parse(el: XmlElement, out: Model): void
  clone(source: Model, options: Overrides | undefined, out: Model): void
}

export function property<K extends keyof Model>(
  key: K,
  read: (el: XmlElement) => Model[K],
  normalize: (value: Model[K]) => Model[K],
): Property<Model[K]> {
  return {
    read,
    get: (source) => normalize(source[key]),
    parse(el, out) {
      const value = read(el)
      if (value !== undefined) out[key] = value
    },
    clone(source, options, out) {
      const raw = applyOverride<Model[K]>(source[key], options?.[key])
      if (raw === undefined) return
      const value = normalize(raw)
      if (value !== undefined) out[key] = value
    },
  }
}
