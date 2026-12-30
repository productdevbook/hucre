// Worksheet XML that hucre does not model, held for saveXlsx. readXlsx never loads this module.
import type { Chart } from "../_types"
import type { SaxHandlers } from "../xml/parser"
import { xmlEscape, xmlEscapeAttr } from "../xml/writer"
import { isRelationshipsNamespace } from "../xml/tree"

export interface OpenedSheet {
  fragments: { name: string; node: Node; ignorable: [string, string][] }[]
  charts: { chart: Chart; path: string; snapshot: string }[]
  tables: Map<string, string>
  /** Conditional rules as read, keyed by priority and range. */
  rules: [string, string][]
  /** Rules with an x14 half; `nth` tells apart rules that share a key. */
  pairs: { key: string; nth: number; id: string }[]
  modeledDrawing?: boolean
  worksheet: (handlers: SaxHandlers) => SaxHandlers
}

export interface Node {
  tag: string
  attrs: Record<string, string>
  children: (Node | string)[]
}

type Scopes = Record<string, string>[]

// customSheetViews and smartTags need workbook-level lists that are not carried.
const wanted = new Set([
  "sheetCalcPr",
  "protectedRanges",
  "scenarios",
  "sortState",
  "dataConsolidate",
  "phoneticPr",
  "conditionalFormatting",
  "cellWatches",
  "ignoredErrors",
  "customProperties",
  "legacyDrawing",
  "legacyDrawingHF",
  "drawingHF",
  "oleObjects",
  "controls",
  "webPublishItems",
  "extLst",
  "AlternateContent",
])
const main = /\/spreadsheetml\/(?:2006\/)?main$/

function localName(tag: string): string {
  return tag.slice(tag.indexOf(":") + 1)
}

export function writeXml(node: Node): string {
  let attrs = ""
  for (const name in node.attrs) attrs += ` ${name}="${xmlEscapeAttr(node.attrs[name])}"`
  let body = ""
  for (const child of node.children)
    body += typeof child === "string" ? xmlEscape(child, "charRef") : writeXml(child)
  return body ? `<${node.tag}${attrs}>${body}</${node.tag}>` : `<${node.tag}${attrs}/>`
}

/** The element as it can stand in the written worksheet, with the prefixes it needs declared. */
function detach(node: Node, root: Record<string, string>) {
  const needed = new Map<string, string>()
  const ignorable = new Map<string, string>()
  const ignored = new Set<string>()
  for (const key in root)
    if (localName(key) === "Ignorable")
      for (const prefix of root[key].split(/\s+/)) ignored.add(prefix)

  function copy(node: Node, scopes: Scopes): Node {
    const inner = [...scopes, node.attrs]
    function lookup(prefix: string) {
      const key = prefix ? "xmlns:" + prefix : "xmlns"
      const scope = inner.findLast((attrs) => Object.hasOwn(attrs, key))
      return scope?.[key] ?? root[key]
    }
    function need(prefix: string) {
      const key = "xmlns:" + prefix
      if (prefix === "xml" || inner.some((attrs) => Object.hasOwn(attrs, key))) return
      const uri = root[key]
      if (uri === undefined) return
      needed.set(prefix, uri)
      if (ignored.has(prefix)) ignorable.set(prefix, uri)
    }
    const colon = node.tag.indexOf(":")
    const prefix = colon < 0 ? "" : node.tag.slice(0, colon)
    const stripped = colon >= 0 && main.test(lookup(prefix) ?? "")
    if (colon >= 0 && !stripped) need(prefix)
    const attrs: Record<string, string> = {}
    for (let [name, value] of Object.entries(node.attrs)) {
      const at = name.indexOf(":")
      if (at >= 0 && !name.startsWith("xmlns:")) {
        const owner = name.slice(0, at)
        if (isRelationshipsNamespace(lookup(owner))) name = "r:" + name.slice(at + 1)
        else need(owner)
      }
      if (name === "Requires" || localName(name) === "Ignorable")
        for (const token of value.split(/\s+/)) need(token)
      attrs[name] = value
    }
    return {
      tag: stripped ? node.tag.slice(colon + 1) : node.tag,
      attrs,
      children: node.children.map((c) => (typeof c === "string" ? c : copy(c, inner))),
    }
  }

  const copied = copy(node, [])
  for (const [prefix, uri] of needed) if (prefix !== "r") copied.attrs["xmlns:" + prefix] ??= uri
  return { node: copied, ignorable: [...ignorable] }
}

function carried(node: Node): string | undefined {
  const name = localName(node.tag)
  if (name === "oleObjects" || name === "controls" || name === "webPublishItems") return name
  for (const child of node.children) {
    const found = typeof child !== "string" && carried(child)
    if (found) return found
  }
}

function elements(node: Node): Node[] {
  return node.children.filter((child) => typeof child !== "string")
}

function x14Id(node: Node): string | undefined {
  for (const child of elements(node)) {
    if (localName(child.tag) === "id") return child.children.join("")
    const found = x14Id(child)
    if (found) return found
  }
}

/** Style indices are renumbered by the rebuild; false when the element cannot survive that. */
function restyle(name: string, node: Node): boolean {
  if (name === "sortState") return elements(node).every((c) => c.attrs.dxfId === undefined)
  if (name === "phoneticPr") node.attrs.fontId = "0"
  if (name === "scenarios")
    for (const scenario of elements(node))
      for (const cell of elements(scenario))
        if (Number(cell.attrs.numFmtId) >= 164) delete cell.attrs.numFmtId
  return true
}

export function openedSheet(): OpenedSheet {
  const opened: OpenedSheet = {
    fragments: [],
    charts: [],
    tables: new Map(),
    rules: [],
    pairs: [],
    worksheet,
  }
  const seen = new Map<string, number>()

  function worksheet(handlers: SaxHandlers): SaxHandlers {
    let depth = 0
    let root: Record<string, string> = {}
    const open: Node[] = []
    return {
      onOpenTag(tag, attrs) {
        depth++
        if (depth === 1) root = attrs
        else if (open.length || (depth === 2 && wanted.has(localName(tag)))) {
          const node: Node = { tag, attrs, children: [] }
          open.at(-1)?.children.push(node)
          open.push(node)
        }
        handlers.onOpenTag?.(tag, attrs)
      },
      onText(text) {
        if (open.length) open.at(-1)!.children.push(text)
        handlers.onText?.(text)
      },
      onCloseTag(tag) {
        depth--
        if (open.length) {
          const node = open.pop()!
          if (!open.length && localName(node.tag) === "conditionalFormatting") {
            for (const rule of elements(node)) {
              if (localName(rule.tag) !== "cfRule") continue
              const key = `${rule.attrs.priority} ${node.attrs.sqref}`
              const nth = seen.get(key) ?? 0
              seen.set(key, nth + 1)
              const id = x14Id(rule)
              if (id) opened.pairs.push({ key, nth, id })
            }
          } else if (!open.length) {
            const detached = detach(node, root)
            let name: string | undefined = localName(node.tag)
            if (name === "AlternateContent") name = carried(detached.node)
            if (name && restyle(name, detached.node)) opened.fragments.push({ name, ...detached })
          }
        }
        handlers.onCloseTag?.(tag)
      },
    }
  }

  return opened
}
