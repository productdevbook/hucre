// Worksheet XML that hucre does not model, held for saveXlsx. readXlsx never loads this module.
import type { Chart } from "../_types"
import { parseXml, type SaxHandlers } from "../xml/parser"
import { otherFormulas } from "./preserved-chart"
import { xmlEscape, xmlEscapeAttr } from "../xml/writer"
import { allElements, cloneXml, isRelationshipsNamespace, walkScoped } from "../xml/tree"

export interface OpenedSheet {
  fragments: { name: string; node: Node; ignorable: [string, string][] }[]
  charts: {
    chart: Chart
    path: string
    snapshot: string
    cells?: Map<string, string | undefined>
  }[]
  chart: (chart: Chart, path: string, xml: string) => void
  tables: Map<string, string>
  /** Conditional rules as read, keyed by priority and range. */
  rules: [string, string][]
  /** Rules with an x14 half; `nth` tells apart rules that share a key. */
  pairs: { key: string; nth: number; id: string }[]
  modeledDrawing?: boolean
  /** `<sheetPr>` settings the model has no field for. */
  sheetPr?: { attrs: Record<string, string>; autoPageBreaks?: string }
  worksheet: (handlers: SaxHandlers) => SaxHandlers
}

export interface Node {
  tag: string
  attrs: Record<string, string>
  children: (Node | string)[]
}

// smartTags need a workbook-level list that is not carried.
const wanted = new Set([
  "sheetCalcPr",
  "protectedRanges",
  "scenarios",
  "sortState",
  "dataConsolidate",
  "customSheetViews",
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
// filterMode is left out: it has to agree with the rows the save writes.
const sheetSettings = [
  "codeName",
  "enableFormatConditionsCalculation",
  "published",
  "syncHorizontal",
  "syncVertical",
  "syncRef",
  "transitionEvaluation",
  "transitionEntry",
]
const main = /\/spreadsheetml\/(?:2006\/)?main$/

function localName(tag: string): string {
  return tag.slice(tag.indexOf(":") + 1)
}

export function writeXml(root: Node): string {
  let out = ""
  const pending: (Node | string | { close: string })[] = [root]
  for (let item; (item = pending.pop()) !== undefined;) {
    if (typeof item === "string") out += xmlEscape(item, "charRef")
    else if ("close" in item) out += item.close
    else {
      out += "<" + item.tag
      for (const name in item.attrs) out += ` ${name}="${xmlEscapeAttr(item.attrs[name])}"`
      if (item.children.every((child) => child === "")) out += "/>"
      else {
        out += ">"
        pending.push({ close: `</${item.tag}>` })
        for (let i = item.children.length - 1; i >= 0; i--) pending.push(item.children[i])
      }
    }
  }
  return out
}

/** The element as it can stand in the written worksheet, with the prefixes it needs declared. */
function detach(node: Node, root: Record<string, string>) {
  const needed = new Map<string, string>()
  const ignorable = new Map<string, string>()
  const ignored = new Set<string>()
  for (const key in root)
    if (localName(key) === "Ignorable")
      for (const prefix of root[key].split(/\s+/)) ignored.add(prefix)

  const copied = cloneXml(node)
  walkScoped(copied, (el, bound) => {
    function lookup(prefix: string) {
      const key = prefix ? "xmlns:" + prefix : "xmlns"
      return bound(key) ?? root[key]
    }
    function need(prefix: string) {
      const key = "xmlns:" + prefix
      if (prefix === "xml" || bound(key) !== undefined) return
      const uri = root[key]
      if (uri === undefined) return
      needed.set(prefix, uri)
      if (ignored.has(prefix)) ignorable.set(prefix, uri)
    }
    const colon = el.tag.indexOf(":")
    const prefix = colon < 0 ? "" : el.tag.slice(0, colon)
    const stripped = colon >= 0 && main.test(lookup(prefix) ?? "")
    if (colon >= 0 && !stripped) need(prefix)
    const attrs: Record<string, string> = {}
    for (let [name, value] of Object.entries(el.attrs)) {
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
    if (stripped) el.tag = el.tag.slice(colon + 1)
    el.attrs = attrs
  })

  for (const [prefix, uri] of needed) if (prefix !== "r") copied.attrs["xmlns:" + prefix] ??= uri
  return { node: copied, ignorable: [...ignorable] }
}

function carried(node: Node): string | undefined {
  return allElements(node)
    .map((el) => localName(el.tag))
    .find((name) => name === "oleObjects" || name === "controls" || name === "webPublishItems")
}

function elements(node: Node): Node[] {
  return node.children.filter((child) => typeof child !== "string")
}

function x14Id(rule: Node): string | undefined {
  return allElements(rule)
    .find((el) => el !== rule && localName(el.tag) === "id")
    ?.children.join("")
}

/** Style indices are renumbered by the rebuild; false when the element cannot survive that. */
function restyle(name: string, node: Node): boolean {
  if (name === "sortState") return elements(node).every((c) => c.attrs.dxfId === undefined)
  if (name === "customSheetViews")
    return allElements(node).every((el) => el.attrs.dxfId === undefined)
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
    chart(chart, path, xml) {
      const formulas = otherFormulas(parseXml(xml), chart)
      if (formulas.length) chart.formulas = formulas
      opened.charts.push({ chart, path, snapshot: JSON.stringify(chart) })
    },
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
    let inSheetPr = false
    return {
      onOpenTag(tag, attrs) {
        depth++
        if (depth === 2) inSheetPr = localName(tag) === "sheetPr"
        if (inSheetPr && depth === 2) {
          const kept = sheetSettings.flatMap((name) =>
            attrs[name] === undefined ? [] : [[name, attrs[name]]],
          )
          opened.sheetPr = { attrs: Object.fromEntries(kept) }
        } else if (inSheetPr && localName(tag) === "pageSetUpPr")
          opened.sheetPr!.autoPageBreaks = attrs.autoPageBreaks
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
