// Carries what an opened worksheet links to, and hucre does not model, into the saved package.
import type { Chart, Sheet, SheetChart } from "../_types"
import { xmlEscapeAttr } from "../xml/writer"
import { parseSax, parseXml, type XmlElement } from "../xml/parser"
import { allElements as all, childElements, cloneXml, useRelationshipsPrefix } from "../xml/tree"
import { cloneChart } from "./chart-clone"
import {
  dirname,
  parseRelationships,
  relsPathFor,
  resolvePath,
  type Relationship,
} from "./relationships"
import type { XlsxPackage } from "./package-writer"
import type { SheetParts } from "./sheet-parts"
import { writeXml, type Node, type OpenedSheet } from "./sheet-capture"
import * as part from "./package-parts"
import { cellsAt, chartFormulas, patchable, patchFrame, patchReferences } from "./preserved-chart"
import { addXml, OFFICE_RELS, relationship, relationshipsXml } from "./package-parts"

type Entries = ReadonlyMap<string, Uint8Array>

export interface SheetPlan {
  entries: Entries
  keep: Set<string>
  drop: Set<string>
  later: ((pkg: XlsxPackage) => void)[]
  blocks: Set<number>
  merged: Set<SheetParts>
  replaced: Map<string, Uint8Array>
}

export function finishSheets(plan: SheetPlan, pkg: XlsxPackage): void {
  for (const step of plan.later) step(pkg)
  if (!plan.blocks.size) return
  for (const entry of pkg.sheets)
    if (entry.comments && !plan.merged.has(entry))
      entry.comments = {
        ...entry.comments,
        vmlXml: writeXml(moveComments(plan, entry.comments.vmlXml, [])),
      }
}

const decoder = /* @__PURE__ */ new TextDecoder()
const encoder = /* @__PURE__ */ new TextEncoder()
const declaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'

const worksheetOrder = [
  "sheetCalcPr",
  "sheetProtection",
  "protectedRanges",
  "scenarios",
  "autoFilter",
  "sortState",
  "dataConsolidate",
  "customSheetViews",
  "mergeCells",
  "phoneticPr",
  "conditionalFormatting",
  "dataValidations",
  "hyperlinks",
  "printOptions",
  "pageMargins",
  "pageSetup",
  "headerFooter",
  "rowBreaks",
  "colBreaks",
  "customProperties",
  "cellWatches",
  "ignoredErrors",
  "smartTags",
  "drawing",
  "legacyDrawing",
  "legacyDrawingHF",
  "drawingHF",
  "picture",
  "oleObjects",
  "controls",
  "webPublishItems",
  "tableParts",
  "extLst",
]

// Sparklines are modeled.
const sparklines = "{05C60535-1F16-4FD2-B633-F4F36F0B64E0}"
const ruleLink = "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"
const x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"

const localName = (el: Node) => el.tag.slice(el.tag.indexOf(":") + 1)

/** Replace every relationship id under the element, in place. */
function relink(node: Node, id: (old: string) => string): void {
  for (const el of all(node))
    for (const name in el.attrs) if (name.startsWith("r:")) el.attrs[name] = id(el.attrs[name])
}

function targetOf(dir: string, rel: Relationship): string {
  if (rel.targetMode === "External") return rel.target
  return dir === "xl/worksheets" ? rel.target : "/" + resolvePath(dir, rel.target)
}

function relationshipsOf(entries: Entries, path: string): Relationship[] {
  const bytes = entries.get(relsPathFor(path))
  return bytes ? parseRelationships(decoder.decode(bytes)) : []
}

// The package is written Transitional, so a Strict source cannot keep its relationship types.
function transitional(type: string): string {
  return type.replace("http://purl.oclc.org/ooxml/officeDocument/relationships", OFFICE_RELS)
}

function relationshipFor(rel: Relationship, id: string, base: string): string {
  const external = rel.targetMode === "External"
  const target = external ? rel.target : "/" + resolvePath(base, rel.target)
  return relationship(id, transitional(rel.type), target, external)
}

function internalTargets(entries: Entries, path: string): string[] {
  return relationshipsOf(entries, path)
    .filter((rel) => rel.targetMode !== "External")
    .map((rel) => resolvePath(dirname(path), rel.target))
}

export function toWriteCharts(charts: Array<Chart | SheetChart>): SheetChart[] {
  const out: SheetChart[] = []
  for (const c of charts) {
    if (!c || typeof c !== "object") continue
    if ("type" in c && c.type) {
      out.push(c.anchor ? c : { ...c, anchor: { from: { row: 0, col: 0 } } })
      continue
    }
    try {
      out.push(
        cloneChart(c as Chart, { anchor: (c as Chart).anchor ?? { from: { row: 0, col: 0 } } }),
      )
    } catch {
      // Some parsed chart kinds and literal series have no authoring representation.
      continue
    }
  }
  return out
}

/** Decide what becomes of the original drawing when charts, pictures or shapes need a rebuild. */
export function planDrawing(
  plan: SheetPlan,
  entry: SheetParts,
  opened: OpenedSheet,
  path: string,
  source: Sheet,
  sheets: Sheet[],
): boolean {
  const current = source.charts ?? []
  const snapshots = current.map((chart) => JSON.stringify(chart))
  const modeled = !!entry.result.drawingRId
  const unchanged =
    current.length === opened.charts.length &&
    snapshots.every((snapshot, i) => snapshot === opened.charts[i].snapshot)
  if (unchanged && !modeled && !opened.modeledDrawing) {
    entry.saved!.preserveDrawing = true
    return false
  }
  entry.saved!.planned = true

  const equal = new Map<string, number[]>()
  snapshots.forEach((snapshot, i) => {
    const same = equal.get(snapshot)
    if (same) same.push(i)
    else equal.set(snapshot, [i])
  })
  const used = new Set<number>()
  const kept = new Map<string, ((anchor: XmlElement) => void) | undefined>()
  const shapes = current.map((chart) => patchable(chart as Chart))
  // Sheet operations replace the chart objects, so fall back on what they leave alone.
  const matches = opened.charts.map((original, i) => {
    const at = current.indexOf(original.chart)
    if (at >= 0) return at
    return shapes[i] === patchable(JSON.parse(original.snapshot)) ? i : -1
  })
  for (const [index, original] of opened.charts.entries()) {
    let same = equal.get(original.snapshot)?.find((i) => !used.has(i))
    let frame: ((anchor: XmlElement) => void) | undefined
    if (same === undefined) {
      const before: Chart = JSON.parse(original.snapshot)
      let i = matches[index]
      if (i < 0) {
        const shape = patchable(before)
        i = shapes.findIndex((other, j) => other === shape && !used.has(j) && !matches.includes(j))
      }
      if (i < 0 || used.has(i)) continue
      const edited = current[i] as Chart
      let patched = shapes[i] === patchable(before)
      if (patched && String(chartFormulas(edited)) !== String(chartFormulas(before))) {
        const xml = parseXml(decoder.decode(plan.entries.get(original.path)))
        patched = patchReferences(xml, before, edited, (old, next) => {
          const cells = original.cells?.get(old)
          return cells !== undefined && cells === cellsAt(sheets, next)
        })
        if (patched) plan.replaced.set(original.path, encoder.encode(declaration + writeXml(xml)))
      }
      // A kind the writer cannot express keeps its original whatever else changed.
      if (!patched && toWriteCharts([edited]).length) continue
      frame = (anchor) => patchFrame(anchor, before, edited)
      same = i
    }
    used.add(same)
    kept.set(original.path, frame)
  }
  entry.charts = toWriteCharts(current.filter((_, i) => !used.has(i)))

  const drawing = parseXml(decoder.decode(plan.entries.get(path)))
  useRelationshipsPrefix(drawing)
  const rels = new Map(relationshipsOf(plan.entries, path).map((rel) => [rel.id, rel]))
  const charts = new Set(opened.charts.map((c) => c.path))
  const anchors: Node[] = []
  const links: string[] = []
  const ids = new Map<string, string>()
  let lastId = 0
  for (const anchor of childElements(drawing)) {
    // The pictures and text boxes the reader models are written from the sheet.
    const rewritten = childElements(anchor).some((child) => {
      if (child.local === "pic") return all(child).some((el) => "r:embed" in el.attrs)
      return child.local === "sp" && all(child).some((el) => /^(?:1|true)$/.test(el.attrs.txBox))
    })
    if (rewritten && anchor.local !== "absoluteAnchor") continue
    const elements = all(anchor)
    const chart = elements.find((el) => localName(el) === "chart" && el.attrs["r:id"])
    const rel = chart && rels.get(chart.attrs["r:id"])
    if (rel) {
      const target = resolvePath(dirname(path), rel.target)
      if (charts.has(target)) {
        if (!kept.has(target)) continue
        kept.get(target)?.(anchor)
      }
    }
    for (const el of elements)
      if (localName(el) === "cNvPr") lastId = Math.max(lastId, Number(el.attrs.id) || 0)
    relink(anchor, (id) => {
      const found = rels.get(id)
      if (!found) return id
      let next = ids.get(id)
      if (!next) {
        ids.set(id, (next = `rIdKept${ids.size + 1}`))
        links.push(relationshipFor(found, next, dirname(path)))
        if (found.targetMode !== "External") plan.keep.add(resolvePath(dirname(path), found.target))
      }
      return next
    })
    anchors.push(anchor)
  }
  if (!anchors.length) return true

  plan.later.push(({ types }) => {
    const generated = entry.drawing
    let added: XmlElement[] = []
    let generatedLinks: string[] = []
    if (generated) {
      const body = parseXml(generated.body.drawingXml)
      const namespaces = Object.entries(body.attrs).filter(([name]) => name.startsWith("xmlns:"))
      added = childElements(body)
      for (const anchor of added) {
        Object.assign(anchor.attrs, Object.fromEntries(namespaces))
        for (const el of all(anchor))
          if (localName(el) === "cNvPr") el.attrs.id = String(lastId + Number(el.attrs.id))
      }
      generatedLinks = parseRelationships(generated.body.drawingRels).map((rel) =>
        relationship(rel.id, rel.type, rel.target, rel.targetMode === "External"),
      )
    }
    const n = entry.drawingNumber!
    if (!generated) types.drawingIndices!.push(n)
    entry.drawing = {
      path: part.drawingPath(n),
      body: {
        ...(generated?.body ?? { images: [], charts: [] }),
        drawingXml: declaration + writeXml({ ...drawing, children: [...anchors, ...added] }),
        drawingRels: relationshipsXml([...links, ...generatedLinks]),
      },
      charts: generated?.charts ?? [],
    }
  })
  entry.saved!.composed = true
  return true
}

/** Query tables hang off a table part, so an unchanged table keeps its original XML. */
function planTables(
  plan: SheetPlan,
  entry: SheetParts,
  opened: OpenedSheet,
  rels: Relationship[],
  dir: string,
): void {
  for (const rel of rels) {
    if (!rel.type.endsWith("/table")) continue
    const path = resolvePath(dir, rel.target)
    const links = relationshipsOf(plan.entries, path)
    if (!links.some((link) => link.type.endsWith("/queryTable"))) continue
    const table = parseXml(decoder.decode(plan.entries.get(path)))
    const name = table.attrs.name
    const i =
      entry.sheet.tables?.findIndex(
        (t) => t.name === name && JSON.stringify(t) === opened.tables.get(name),
      ) ?? -1
    if (i < 0) {
      for (const target of internalTargets(plan.entries, path)) plan.drop.add(target)
      continue
    }
    const n = entry.result.tables[i].globalTableIndex
    table.attrs.id = String(n)
    // Differential styles are renumbered by the rebuild.
    for (const el of all(table))
      for (const key in el.attrs)
        if (key === "dxfId" || /(?:DxfId|CellStyle)$/.test(key)) delete el.attrs[key]
    ;(entry.saved!.tableXml ??= [])[i] = declaration + writeXml(table)
    const base = dirname(path)
    const relations = links.map((link) => relationshipFor(link, link.id, base))
    for (const target of internalTargets(plan.entries, path)) plan.keep.add(target)
    plan.later.push(({ zip }) =>
      addXml(zip, relsPathFor(part.tablePath(n)), relationshipsXml(relations)),
    )
  }
}

const shapeId = "_x0000_s"

function isNote(shape: Node): boolean {
  return all(shape).some((el) => localName(el) === "ClientData" && el.attrs.ObjectType === "Note")
}

/** Also reads VML that is not well-formed enough to edit. */
function reserveBlocks(plan: SheetPlan, xml: string): number[] {
  let data: number[] = []
  try {
    parseSax(xml, {
      onOpenTag(tag, attrs) {
        if (tag.endsWith(":idmap") && attrs.data) data = attrs.data.split(",").map(Number)
        for (const value of Object.values(attrs))
          if (value.startsWith(shapeId))
            plan.blocks.add(Math.floor(Number(value.slice(shapeId.length)) / 1024))
      },
    })
  } catch {
    // An unterminated construct ends the scan; the ids before it are reserved.
  }
  for (const block of data) plan.blocks.add(block)
  return data
}

/** Excel writes HTML into VML, unclosed `<br>` included. */
function parseVml(xml: string): Node | undefined {
  const top: Node = { tag: "", attrs: {}, children: [] }
  const open = [top]
  const counts = new Map<string, number>()
  try {
    parseSax(xml, {
      onOpenTag(tag, attrs) {
        const node: Node = { tag, attrs, children: [] }
        open.at(-1)!.children.push(node)
        if (/^(?:br|hr|img)$/i.test(tag)) return
        open.push(node)
        counts.set(tag, (counts.get(tag) ?? 0) + 1)
      },
      onText(text) {
        open.at(-1)!.children.push(text)
      },
      onCloseTag(tag) {
        // A closing tag nothing opened is ignored; one further out closes what is inside it.
        if (!counts.get(tag)) return
        for (let node; (node = open.pop());) {
          counts.set(node.tag, counts.get(node.tag)! - 1)
          if (node.tag === tag) break
        }
      },
    })
  } catch {
    // An unterminated construct: the part can only be kept as text.
    return undefined
  }
  return top.children.find((child) => typeof child !== "string")
}

/** A preserved VML drawing and the media it shows, under a name no comment drawing uses. */
function planVml(plan: SheetPlan, path: string) {
  const base = dirname(path)
  const links = relationshipsOf(plan.entries, path).map((rel) => relationshipFor(rel, rel.id, base))
  const bytes = plan.entries.get(path)!
  const xml = decoder.decode(bytes)
  return {
    bytes,
    xml,
    root: parseVml(xml),
    keep() {
      for (const target of internalTargets(plan.entries, path)) plan.keep.add(target)
    },
    link({ zip, types }: XlsxPackage, to: string) {
      ;(types.extraDefaults ??= []).push([
        "vml",
        "application/vnd.openxmlformats-officedocument.vmlDrawing",
      ])
      if (links.length) addXml(zip, relsPathFor(to), relationshipsXml(links))
    },
  }
}

/** Renumber comment shapes away from the id blocks that preserved drawings own. */
function moveComments(plan: SheetPlan, xml: string, own: number[]): XmlElement {
  let block = 1
  while (plan.blocks.has(block)) block++
  plan.blocks.add(block)
  let next = block * 1024 + 1
  const root = parseXml(xml)
  for (const el of all(root)) {
    if (localName(el) === "idmap") el.attrs.data = [...own, block].join(",")
    if (localName(el) === "shape" && el.attrs.id?.startsWith(shapeId))
      el.attrs.id = shapeId + next++
  }
  return root
}

export function planSheet(
  plan: SheetPlan,
  entry: SheetParts,
  opened: OpenedSheet,
  path: string,
  source: Sheet,
): void {
  const dir = dirname(path)
  const rels = relationshipsOf(plan.entries, path)
  const byId = new Map(rels.map((rel) => [rel.id, rel]))
  const exists = (rel: Relationship) =>
    rel.targetMode === "External" || plan.entries.has(resolvePath(dir, rel.target))
  planTables(plan, entry, opened, rels, dir)

  const fragments: OpenedSheet["fragments"] = []
  const headers: { rel: Relationship; to: string }[] = []
  let controls: ReturnType<typeof planVml> | undefined
  const resolved = opened.fragments.flatMap((fragment) => {
    const refs = all(fragment.node).flatMap((el) =>
      Object.keys(el.attrs)
        .filter((name) => name.startsWith("r:"))
        .map((name) => byId.get(el.attrs[name])),
    )
    return refs.every((rel) => rel && exists(rel))
      ? [{ fragment, refs: refs as Relationship[] }]
      : []
  })
  for (const { fragment, refs } of resolved) {
    if (fragment.name !== "legacyDrawing") continue
    const vml = planVml(plan, resolvePath(dir, refs[0].target))
    const wanted = vml.root
      ? all(vml.root).some((el) => localName(el) === "shape" && !isNote(el))
      : opened.fragments.some((f) => f.name === "controls" || f.name === "oleObjects")
    if (wanted) {
      controls = vml
      vml.keep()
    }
  }
  for (const { fragment, refs } of resolved) {
    if (fragment.name === "legacyDrawing") continue
    if (fragment.name === "legacyDrawingHF") {
      const vml = planVml(plan, resolvePath(dir, refs[0].target))
      const to = `xl/drawings/vmlDrawingHF${entry.number}.vml`
      vml.keep()
      reserveBlocks(plan, vml.xml)
      headers.push({ rel: refs[0], to })
      plan.later.push((pkg) => {
        pkg.zip.add(to, vml.bytes)
        vml.link(pkg, to)
      })
    } else
      for (const rel of refs)
        if (rel.targetMode !== "External") plan.keep.add(resolvePath(dir, rel.target))
    fragments.push(fragment)
  }

  const queries = rels.filter((rel) => rel.type.endsWith("/queryTable") && exists(rel))
  for (const rel of queries) plan.keep.add(resolvePath(dir, rel.target))

  let legacy: string | undefined
  if (controls) {
    const vml = controls
    const own = reserveBlocks(plan, vml.xml)
    const to = part.vmlPath(entry.number)
    if (!entry.result.hasComments) legacy = "../" + to.slice(3)
    plan.later.push((pkg) => {
      vml.link(pkg, to)
      const { root } = vml
      const comments = entry.comments
      const shapes = root ? all(root).filter((el) => localName(el) === "shape") : []
      // Nothing to add or remove: the original bytes stand.
      if (!comments && !shapes.some(isNote)) {
        pkg.zip.add(to, vml.bytes)
        return
      }
      if (root)
        for (const el of all(root))
          el.children = el.children.filter(
            (c) => typeof c === "string" || localName(c) !== "shape" || !isNote(c),
          )
      if (!comments) {
        addXml(pkg.zip, to, writeXml(root!))
        return
      }
      const generated = moveComments(plan, comments.vmlXml, own)
      const namespaces = Object.entries(generated.attrs)
      const present = root ? all(root) : []
      const data = all(generated).find((el) => localName(el) === "idmap")!.attrs.data
      for (const el of present) if (localName(el) === "idmap") el.attrs.data = data
      const added = childElements(generated).filter((el) =>
        localName(el) === "shapetype"
          ? !present.some((p) => p.attrs.id === el.attrs.id)
          : localName(el) === "shape",
      )
      for (const el of added) Object.assign(el.attrs, Object.fromEntries(namespaces))
      let vmlXml: string
      if (root) {
        root.children = root.children.concat(added)
        vmlXml = writeXml(root)
      } else {
        const at = vml.xml.lastIndexOf("</xml>")
        const end = at < 0 ? vml.xml.length : at
        vmlXml = vml.xml.slice(0, end) + added.map(writeXml).join("") + vml.xml.slice(end)
      }
      entry.comments = { ...comments, vmlXml }
      plan.merged.add(entry)
    })
  }

  if (!fragments.length && !queries.length && !legacy && !opened.pairs.length) return
  entry.saved!.splice = (xml, links) => {
    function link(rel: { type: string; targetMode?: string }, target: string): string {
      const type = transitional(rel.type)
      const key = `Type="${xmlEscapeAttr(type)}" Target="${xmlEscapeAttr(target)}"`
      const found = links.find((l) => l.includes(key))
      if (found) return /Id="([^"]*)"/.exec(found)![1]
      const id = `rIdKept${links.length + 1}`
      links.push(relationship(id, type, target, rel.targetMode === "External"))
      return id
    }
    for (const rel of queries) link(rel, targetOf(dir, rel))
    const inserts = fragments.map(({ name, node }) => {
      const copy = cloneXml(node)
      relink(copy, (id) => {
        const rel = byId.get(id)!
        const header = headers.find((h) => h.rel === rel)
        return link(rel, header ? "../" + header.to.slice(3) : targetOf(dir, rel))
      })
      return { name, node: copy }
    })
    if (legacy) {
      const id = link({ type: OFFICE_RELS + "/vmlDrawing" }, legacy)
      inserts.push({
        name: "legacyDrawing",
        node: { tag: "legacyDrawing", attrs: { "r:id": id }, children: [] },
      })
    }
    return splice(
      xml,
      inserts,
      fragments.flatMap((f) => f.ignorable),
      pairRules(source, opened),
    )
  }
}

/** Unchanged rules are tied to their x14 halves again; the halves of the rest are stale. */
function pairRules(source: Sheet, opened: OpenedSheet) {
  const before = grouped(opened.rules)
  const after = grouped(
    (source.conditionalRules ?? []).map((r) => [`${r.priority} ${r.range}`, JSON.stringify(r)]),
  )
  const linked = new Map<string, string>()
  const stale = new Set<string>()
  for (const { key, nth, id } of opened.pairs) {
    const rule = after.get(key)?.[nth]
    if (rule !== undefined && rule === before.get(key)?.[nth]) linked.set(`${key} ${nth}`, id)
    else stale.add(id)
  }
  return { linked, stale }
}

function grouped(rules: [string, string][]): Map<string, string[]> {
  const groups = new Map<string, string[]>()
  for (const [key, rule] of rules) {
    const group = groups.get(key)
    if (group) group.push(rule)
    else groups.set(key, [rule])
  }
  return groups
}

function elements(node: Node): Node[] {
  return node.children.filter((child) => typeof child !== "string")
}

/** The extension without stale x14 rules, or nothing when that empties its list. */
function pruned(ext: Node, stale: Set<string>): Node | undefined {
  const list = elements(ext).find((el) => localName(el) === "conditionalFormattings")
  if (!list) return ext
  const formats = elements(list).flatMap((format) => {
    const children = format.children.filter((c) => typeof c === "string" || !stale.has(c.attrs.id))
    return children.some((c) => typeof c !== "string" && localName(c) === "cfRule")
      ? [{ ...format, children }]
      : []
  })
  if (formats.length) return { ...ext, children: [{ ...list, children: formats }] }
}

/** `xml` is the worksheet from the end of its rows. */
function splice(
  xml: string,
  inserts: { name: string; node: Node }[],
  ignorable: [string, string][],
  rules: ReturnType<typeof pairRules>,
): { tail: string; declarations: string } {
  const from = xml.startsWith("</sheetData>") ? "</sheetData>".length : 0
  const items: { name: string; node: Node }[] = childElements(
    parseXml("<worksheet>" + xml.slice(from)),
  ).map((node) => ({ name: node.local, node }))
  const seen = new Map<string, number>()
  for (const item of items) {
    if (item.name !== "conditionalFormatting") continue
    for (const rule of elements(item.node)) {
      const key = `${rule.attrs.priority} ${item.node.attrs.sqref}`
      const nth = seen.get(key) ?? 0
      seen.set(key, nth + 1)
      const id = rules.linked.get(`${key} ${nth}`)
      if (id === undefined) continue
      const value = { tag: "x14:id", attrs: {}, children: [id] }
      const ext = { tag: "ext", attrs: { uri: ruleLink, "xmlns:x14": x14 }, children: [value] }
      rule.children.push({ tag: "extLst", attrs: {}, children: [ext] })
    }
  }
  for (const insert of inserts) {
    if (insert.name === "extLst") {
      // Prefixes declared on the original list have to stay in scope.
      const declared = Object.entries(insert.node.attrs).filter(([n]) => n.startsWith("xmlns:"))
      const extensions = elements(insert.node).flatMap((ext) => {
        const kept = ext.attrs.uri?.toUpperCase() !== sparklines && pruned(ext, rules.stale)
        if (!kept) return []
        return [{ ...kept, attrs: { ...Object.fromEntries(declared), ...kept.attrs } }]
      })
      if (!extensions.length) continue
      let list = items.find((item) => item.name === "extLst")
      if (!list) {
        list = { name: "extLst", node: { tag: "extLst", attrs: {}, children: [] } }
        items.push(list)
      }
      list.node.children = list.node.children.concat(extensions)
      continue
    }
    const order = worksheetOrder.indexOf(insert.name)
    const at = items.findIndex((item) => worksheetOrder.indexOf(item.name) > order)
    items.splice(at < 0 ? items.length : at, 0, insert)
  }
  const tail =
    xml.slice(0, from) + items.map((item) => writeXml(item.node)).join("") + "</worksheet>"
  let declarations = ""
  if (ignorable.length) {
    const map = new Map(ignorable)
    declarations = ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
    for (const [prefix, uri] of map) declarations += ` xmlns:${prefix}="${xmlEscapeAttr(uri)}"`
    declarations += ` mc:Ignorable="${[...map.keys()].join(" ")}"`
  }
  return { tail, declarations }
}
