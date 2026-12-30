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

interface Property<K extends keyof Model> {
  key: K
  normalize(value: Model[K]): Model[K]
  get(source: Model): Model[K]
}

export function property<K extends keyof Model>(
  key: K,
  normalize: (value: Model[K]) => Model[K],
): Property<K> {
  return { key, normalize, get: (source) => normalize(source[key]) }
}

export function cloneFormat<K extends keyof Model>(
  fields: Property<K>[],
  source: Model,
  options: Overrides | undefined,
  out: Model,
): void {
  for (const { key, normalize } of fields) {
    const raw = applyOverride<Model[K]>(source[key], options?.[key])
    if (raw === undefined) continue
    const value = normalize(raw)
    if (value !== undefined) out[key] = value
  }
}
