import type { XmlElement } from "../../xml/parser"
import { xmlEscapeAttr } from "../../xml/writer"
import { chartText, applyOverride, findChild, readBoolVal } from "./util"

export interface Codec<T> {
  read(raw: string): T | undefined
  normalize(value: unknown): T | undefined
}

interface Field<T> extends Codec<T> {
  tag?: string
  order?: number
  trim?: boolean
  omit?: T
  fallback?: T
  raw?: boolean
  presence?: boolean
}

export type Fields<T> = { [K in keyof T]?: Field<T[K]> }

export const flag: Codec<boolean> = {
  read: readBoolVal,
  normalize: (value) => (typeof value === "boolean" ? value : undefined),
}

export const presence: Field<boolean> = {
  ...flag,
  presence: true,
  normalize: (value) => (value === true ? true : undefined),
}

export function choice<const T extends string>(...values: T[]): Codec<T> {
  return choices(new Set(values))
}

export function choices<T extends string>(values: ReadonlySet<T>): Codec<T> {
  const tokens: ReadonlySet<unknown> = values
  function valid(value: unknown): value is T {
    return typeof value === "string" && tokens.has(value)
  }
  function normalize(value: unknown) {
    return valid(value) ? value : undefined
  }
  return { read: normalize, normalize }
}

export function integer(
  min: number,
  max: number,
  mode: "strict" | "round" | "clamp" = "strict",
): Codec<number> {
  function range(n: number) {
    return n >= min && n <= max ? n : undefined
  }
  return {
    read(raw) {
      if (mode !== "strict") return range(Number.parseInt(raw, 10))
      return /^-?\d+$/.test(raw) ? range(Number(raw)) : undefined
    },
    normalize(value) {
      if (typeof value !== "number" || !Number.isFinite(value)) return undefined
      if (mode === "strict") return Number.isInteger(value) ? range(value) : undefined
      const rounded = Math.round(value)
      return mode === "clamp" ? Math.max(min, Math.min(max, rounded)) : range(rounded)
    },
  }
}

export function readField<T>(
  parent: XmlElement,
  tag: string,
  field: Omit<Field<T>, "fallback">,
): T | undefined {
  return decode(findChild(parent, field.tag ?? tag), field)
}

export function decode<T>(child: XmlElement | undefined, field: Field<T>): T | undefined {
  if (!child) return undefined
  const raw = field.presence ? "1" : child.attrs.val
  if (raw === undefined) return undefined
  const value = field.read(field.trim ? raw.trim() : raw)
  return value === field.omit ? undefined : value
}

interface Entry<T> extends Field<T[keyof T]> {
  key: keyof T
  tag: string
}

const lists = new WeakMap<object, unknown>()

function entries<T>(fields: Fields<T>): Entry<T>[] {
  let list = lists.get(fields) as Entry<T>[] | undefined
  if (list) return list
  list = []
  for (const key in fields) {
    const field = fields[key]!
    list.push({
      key,
      tag: field.tag ?? key,
      read: field.read,
      normalize: field.normalize,
      raw: field.raw,
      presence: field.presence,
      trim: field.trim,
      omit: field.omit,
    })
  }
  lists.set(fields, list)
  return list
}

export function readFields<T>(
  parent: XmlElement,
  fields: Fields<T>,
  out: T,
  firstOnly = false,
): void {
  for (const field of entries(fields)) {
    if (firstOnly && out[field.key] !== undefined) continue
    const value = decode(findChild(parent, field.tag), field)
    if (value !== undefined) out[field.key] = value
  }
}

export function writeFields<T>(
  children: string[],
  fields: Fields<T>,
  model: Partial<NoInfer<T>>,
): void {
  for (const key in fields) {
    const field = fields[key]!
    const val = field.normalize(model[key]) ?? field.fallback
    if (field.presence) {
      if (val) children.push(`<c:${field.tag ?? key}/>`)
    } else if (typeof val === "boolean" || typeof val === "number" || typeof val === "string")
      children.push(chartValue(field.tag ?? key, typeof val === "boolean" ? Number(val) : val))
  }
}

export function chartValue(tag: string, val: string | number): string {
  return `<c:${tag} val="${typeof val === "number" ? val : xmlEscapeAttr(chartText(String(val)))}"/>`
}

export function replaceFields<T>(
  fields: Fields<T>,
  source: Partial<NoInfer<T>>,
  options: Partial<NoInfer<T>>,
  out: Partial<NoInfer<T>>,
): void {
  for (const key in fields) {
    const value = options[key] === undefined ? source[key] : options[key]
    if (value !== undefined) out[key] = value
  }
}

export function cloneFields<T>(
  fields: Fields<T>,
  source: Partial<NoInfer<T>>,
  overrides: { [K in keyof T]?: NoInfer<T[K]> | null } | undefined,
  out: Partial<NoInfer<T>>,
): void {
  for (const { key, raw: copy, normalize } of entries(fields)) {
    const raw = applyOverride<T[typeof key]>(source[key], overrides?.[key])
    if (raw === undefined) continue
    const value = copy ? raw : normalize(raw)
    if (value !== undefined) out[key] = value
  }
}

// Read and clone retain public model key order even where the XML sequence differs.
export function xmlOrder<T>(fields: Fields<T>): Fields<T> {
  const keys: Extract<keyof T, string>[] = []
  for (const key in fields) keys.push(key)
  keys.sort((a, b) => (fields[a]!.order ?? 0) - (fields[b]!.order ?? 0))
  const ordered: Fields<T> = {}
  for (const key of keys) ordered[key] = fields[key]
  return ordered
}

export type Reader<T> = (parent: XmlElement) => T | undefined
export type Override<T> = (source: T | undefined, override: T | null | undefined) => T | undefined

export function resolver<T>(normalize: (value: T | undefined) => T | undefined): Override<T> {
  return (source, override) => {
    const value = applyOverride(source, override)
    return value === undefined ? undefined : normalize(value)
  }
}

export function nonDefault<T>(codec: Codec<T>, omit: T): Codec<T> {
  function normalize(value: unknown) {
    const normalized = codec.normalize(value)
    return normalized === omit ? undefined : normalized
  }
  return { read: (raw) => normalize(codec.read(raw)), normalize }
}

export function finite(value: unknown): number | undefined {
  return typeof value === "number" && Number.isFinite(value) ? value : undefined
}
