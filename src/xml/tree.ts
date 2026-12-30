// ── XML Tree Accessors ───────────────────────────────────────────────
// Reading a parsed `XmlElement`: find a child by local name, list the
// element children, search a subtree, pull an element's direct text.
//
// `parseXml` returns the tree and nothing else, so every part reader
// wrote its own copy of these four — nine copies of `findChild` alone,
// identical to the character. They are here so there is one, and so a
// fix to one is a fix to all.
//
// `src/ods/reader.ts` keeps its own pair: they fall back to `tag` when
// `local` is empty, and that difference has not been shown to be
// unnecessary.

import type { XmlElement, XmlNode } from "./parser"

/** First element child with this local name, or `undefined`. */
export function findChild(el: XmlElement, localName: string): XmlElement | undefined {
  for (const c of el.children) {
    if (typeof c !== "string" && c.local === localName) return c
  }
  return undefined
}

/** Every element child, with text nodes dropped. */
export function childElements(el: XmlElement): XmlElement[] {
  const out: XmlElement[] = []
  for (const c of el.children) {
    if (typeof c !== "string") out.push(c)
  }
  return out
}

/**
 * First element at or below `el` with this local name — `el` itself
 * counts, so a hit on the root is returned rather than skipped.
 */
export function findDescendant(el: XmlElement, localName: string): XmlElement | undefined {
  const pending = [el]
  for (let next; (next = pending.pop());) {
    if (next.local === localName) return next
    pushElements(pending, next)
  }
  return undefined
}

/**
 * Direct text of the named child, or `""` when it is absent. Text inside
 * nested elements is not collected — the callers use this on leaf
 * elements whose content is a single run.
 */
export function readChildText(el: XmlElement, localName: string): string {
  const child = findChild(el, localName)
  if (!child) return ""
  let text = ""
  for (const c of child.children as XmlNode[]) {
    if (typeof c === "string") text += c
  }
  return text
}

/** Integer from an attribute value, falling back when absent or not a number. */
export function parseIntSafe(s: string | undefined, fallback: number): number {
  if (s === undefined) return fallback
  const n = parseInt(s, 10)
  return Number.isNaN(n) ? fallback : n
}

/** Both true values of an XML Schema boolean attribute. */
export function isOn(value: string | undefined): boolean {
  return value === "1" || value === "true"
}

export function isRelationshipsNamespace(uri: string | undefined): boolean {
  return /\/officeDocument\/(?:2006\/)?relationships$/.test(uri ?? "")
}

/** Any element tree. The walks below use a stack of their own: a file sets the depth. */
export interface Branch<T> {
  tag: string
  attrs: Record<string, string>
  children: (T | string)[]
}

/** Stack the element children so that they come off in document order. */
function pushElements<T extends Branch<T>>(pending: unknown[], el: T): void {
  for (let i = el.children.length - 1; i >= 0; i--) {
    const child = el.children[i]
    if (typeof child !== "string") pending.push(child)
  }
}

/** The element and everything under it, in document order. */
export function allElements<T extends Branch<T>>(root: T): T[] {
  const found: T[] = []
  const pending = [root]
  for (let el; (el = pending.pop());) {
    found.push(el)
    pushElements(pending, el)
  }
  return found
}

export function cloneXml<T extends Branch<T>>(root: T): T {
  const copy = (el: T): T => ({ ...el, attrs: { ...el.attrs }, children: el.children.slice() })
  const out = copy(root)
  const pending = [out]
  for (let el; (el = pending.pop());)
    for (let i = 0; i < el.children.length; i++) {
      const child = el.children[i]
      if (typeof child === "string") continue
      const next = copy(child)
      el.children[i] = next
      pending.push(next)
    }
  return out
}

/** Visit in document order; `bound` resolves an `xmlns` attribute name in scope. */
export function walkScoped<T extends Branch<T>>(
  root: T,
  visit: (el: T, bound: (declaration: string) => string | undefined) => void,
): void {
  const scopes = new Map<string, string[]>()
  const bound = (name: string) => scopes.get(name)?.at(-1)
  // A list of names marks the end of the element that declared them.
  const pending: (T | string[])[] = [root]
  for (let el; (el = pending.pop());) {
    if (Array.isArray(el)) {
      for (const name of el) scopes.get(name)!.pop()
      continue
    }
    const declared: string[] = []
    for (const name in el.attrs) {
      if (name !== "xmlns" && !name.startsWith("xmlns:")) continue
      const stack = scopes.get(name)
      if (stack) stack.push(el.attrs[name])
      else scopes.set(name, [el.attrs[name]])
      declared.push(name)
    }
    if (declared.length) pending.push(declared)
    visit(el, bound)
    pushElements(pending, el)
  }
}

/** Rename relationship attributes to the `r` prefix, whichever prefix the producer chose. */
export function useRelationshipsPrefix(root: XmlElement): void {
  walkScoped(root, (el, bound) => {
    for (const name in el.attrs) {
      const colon = name.indexOf(":")
      if (colon < 0 || name.startsWith("r:") || name.startsWith("xmlns:")) continue
      const uri = bound("xmlns:" + name.slice(0, colon))
      if (!isRelationshipsNamespace(uri)) continue
      el.attrs["r" + name.slice(colon)] = el.attrs[name]
      el.attrs["xmlns:r"] = uri!
      delete el.attrs[name]
    }
  })
}
