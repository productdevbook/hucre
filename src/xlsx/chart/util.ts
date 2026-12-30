import { dropIllegalXmlChars } from "../../xml/writer"
import type { XmlElement } from "../../xml/parser"
import { findChild } from "../../xml/tree"

export { childElements, findChild, findDescendant } from "../../xml/tree"

export function collectTextRuns(el: XmlElement, out: string[]): void {
  for (const child of el.children) {
    if (typeof child === "string") continue
    if (child.local === "t") {
      out.push(elementText(child))
    } else {
      collectTextRuns(child, out)
    }
  }
}

export function elementText(el: XmlElement): string {
  let buf = ""
  for (const child of el.children) {
    if (typeof child === "string") buf += child
    else buf += elementText(child)
  }
  return buf
}

export function parseBoolAttr(value: unknown): boolean | undefined {
  if (typeof value !== "string") return undefined
  const v = value.trim().toLowerCase()
  if (v === "1" || v === "true") return true
  if (v === "0" || v === "false") return false
  return undefined
}

export function readBoolAttr(el: XmlElement): boolean | undefined {
  const v = el.attrs.val
  if (typeof v !== "string") return undefined
  return v === "1" || v.toLowerCase() === "true"
}

export function readBoolVal(raw: string | undefined): boolean | undefined {
  if (raw === undefined) return undefined
  if (raw === "1" || raw === "true") return true
  if (raw === "0" || raw === "false") return false
  return undefined
}

export function formulaText(wrapper: XmlElement | undefined): string | undefined {
  if (!wrapper) return undefined
  const numRef = findChild(wrapper, "numRef") ?? findChild(wrapper, "strRef")
  if (numRef) {
    const f = findChild(numRef, "f")
    if (f) {
      const text = elementText(f).trim()
      if (text.length > 0) return text
    }
  }
  const direct = findChild(wrapper, "f")
  if (direct) {
    const text = elementText(direct).trim()
    if (text.length > 0) return text
  }
  return undefined
}

export function parseNumericChildVal(parent: XmlElement, localName: string): number | undefined {
  const child = findChild(parent, localName)
  if (!child) return undefined
  const raw = child.attrs.val
  if (typeof raw !== "string") return undefined
  const trimmed = raw.trim()
  if (trimmed.length === 0) return undefined
  const value = Number(trimmed)
  return Number.isFinite(value) ? value : undefined
}

export function applyOverride<T>(
  sourceValue: T | undefined,
  override: T | null | undefined,
): T | undefined {
  if (override === undefined) return sourceValue
  if (override === null) return undefined
  return override
}

export function chartText(text: string): string {
  // Untyped callers pass numbers, which need no cleaning.
  if (typeof text !== "string") return text
  return dropIllegalXmlChars(text.isWellFormed() ? text : text.replace(/[\uD800-\uDFFF]/gu, ""))
}

export function escapeXmlText(s: string): string {
  return chartText(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
}
