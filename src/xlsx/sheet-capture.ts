// Worksheet XML that hucre does not model, held for saveXlsx. readXlsx never loads this module.
import type { Chart } from "../_types"
import type { SaxHandlers } from "../xml/parser"
import { xmlEscape, xmlEscapeAttr } from "../xml/writer"

export interface OpenedSheet {
  fragments: { name: string; xml: string; ignorable: [string, string][] }[]
  charts: { chart: Chart; path: string; snapshot: string }[]
  tables: Map<string, string>
  modeledDrawing?: boolean
  worksheet: (handlers: SaxHandlers) => SaxHandlers
}

interface Node {
  tag: string
  attrs: Record<string, string>
  children: (Node | string)[]
}

type Scopes = Record<string, string>[]

const wanted = new Set([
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
const relationships = /\/officeDocument\/(?:2006\/)?relationships$/

function localName(tag: string): string {
  return tag.slice(tag.indexOf(":") + 1)
}

function serialize(node: Node, root: Record<string, string>) {
  const needed = new Map<string, string>()
  const ignorable = new Map<string, string>()
  const ignored = new Set<string>()
  for (const key in root)
    if (localName(key) === "Ignorable")
      for (const prefix of root[key].split(/\s+/)) ignored.add(prefix)

  function write(node: Node, scopes: Scopes): string {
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
    const tag = stripped ? node.tag.slice(colon + 1) : node.tag
    if (colon >= 0 && !stripped) need(prefix)
    let attrs = ""
    for (let [name, value] of Object.entries(node.attrs)) {
      const at = name.indexOf(":")
      if (at >= 0 && !name.startsWith("xmlns:")) {
        const owner = name.slice(0, at)
        if (relationships.test(lookup(owner) ?? "")) name = "r:" + name.slice(at + 1)
        else need(owner)
      }
      if (name === "Requires" || localName(name) === "Ignorable")
        for (const token of value.split(/\s+/)) need(token)
      attrs += ` ${name}="${xmlEscapeAttr(value)}"`
    }
    let body = ""
    for (const child of node.children)
      body += typeof child === "string" ? xmlEscape(child) : write(child, inner)
    return body ? `<${tag}${attrs}>${body}</${tag}>` : `<${tag}${attrs}/>`
  }

  const xml = write(node, [])
  let declarations = ""
  for (const [prefix, uri] of needed)
    if (prefix !== "r" && !Object.hasOwn(node.attrs, "xmlns:" + prefix))
      declarations += ` xmlns:${prefix}="${xmlEscapeAttr(uri)}"`
  const end = xml.search(/[\s/>]/)
  return { xml: xml.slice(0, end) + declarations + xml.slice(end), ignorable: [...ignorable] }
}

export function openedSheet(): OpenedSheet {
  const opened: OpenedSheet = { fragments: [], charts: [], tables: new Map(), worksheet }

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
          if (!open.length) {
            const { xml, ignorable } = serialize(node, root)
            let name = localName(node.tag)
            if (name === "AlternateContent")
              name = /<(?:[\w-]+:)?(oleObjects|controls|webPublishItems)\b/.exec(xml)?.[1] ?? ""
            if (name) opened.fragments.push({ name, xml, ignorable })
          }
        }
        handlers.onCloseTag?.(tag)
      },
    }
  }

  return opened
}
