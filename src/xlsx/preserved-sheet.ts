// Carries what an opened worksheet links to, and hucre does not model, into the saved package.
import type { Chart, Sheet, SheetChart } from "../_types"
import { xmlEscapeAttr, xmlSelfClose } from "../xml/writer"
import { parseXml } from "../xml/parser"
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
import type { OpenedSheet } from "./sheet-capture"
import * as part from "./package-parts"
import { addXml, OFFICE_RELS, relationship, relationshipsXml } from "./package-parts"

type Entries = ReadonlyMap<string, Uint8Array>

export interface SheetPlan {
  entries: Entries
  keep: Set<string>
  drop: Set<string>
  later: ((pkg: XlsxPackage) => void)[]
  blocks: Set<number>
  merged: Set<SheetParts>
}

export function finishSheets(plan: SheetPlan, pkg: XlsxPackage): void {
  for (const step of plan.later) step(pkg)
  if (!plan.blocks.size) return
  for (const entry of pkg.sheets)
    if (entry.comments && !plan.merged.has(entry))
      entry.comments = {
        ...entry.comments,
        vmlXml: moveComments(plan, entry.comments.vmlXml, []),
      }
}

interface Element {
  name: string
  start: number
  end: number
}

const decoder = /* @__PURE__ */ new TextDecoder()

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

// Sparklines are modeled; x14 conditional formats pair with rule ids that are not kept.
const rebuiltExtensions =
  /\buri="\{(?:05C60535-1F16-4FD2-B633-F4F36F0B64E0|78C0D931-6437-407D-A8EE-F0AAD7539E65)\}"/i

/** Direct children of the element that is open at `depth` zero. */
function children(xml: string, from = 0, depth = 0): Element[] {
  const tags =
    /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<(\/?)([^\s/>!?]+)(?:[^>"']|"[^"]*"|'[^']*')*?(\/?)>/g
  tags.lastIndex = from
  const found: Element[] = []
  let start = 0
  for (let match; (match = tags.exec(xml));) {
    const [, closing, tag, empty] = match
    if (!tag) continue
    if (closing) depth--
    else if (depth === 1) start = match.index
    if (depth === 1 && (closing || empty))
      found.push({ name: tag.slice(tag.indexOf(":") + 1), start, end: tags.lastIndex })
    if (!closing && !empty) depth++
  }
  return found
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
): boolean {
  const current = source.charts ?? []
  const modeled = !!entry.result.drawingRId
  const unchanged =
    current.length === opened.charts.length &&
    current.every((chart, i) => JSON.stringify(chart) === opened.charts[i].snapshot)
  if (unchanged && !modeled && !opened.modeledDrawing) {
    entry.saved!.preserveDrawing = true
    return false
  }
  entry.saved!.planned = true

  const unused = new Set<object>(current)
  const kept = new Set<string>()
  for (const original of opened.charts) {
    const same =
      current.find((c) => unused.has(c) && JSON.stringify(c) === original.snapshot) ??
      current.find(
        (c) => (c as object) === original.chart && unused.has(c) && !toWriteCharts([c]).length,
      )
    if (!same) continue
    unused.delete(same)
    kept.add(original.path)
  }
  entry.charts = toWriteCharts(current.filter((c) => unused.has(c)))

  const xml = decoder.decode(plan.entries.get(path))
  const rels = new Map(relationshipsOf(plan.entries, path).map((rel) => [rel.id, rel]))
  const charts = new Set(opened.charts.map((c) => c.path))
  const elements = children(xml)
  const anchors: string[] = []
  const links: string[] = []
  const ids = new Map<string, string>()
  let lastId = 0
  for (const element of elements) {
    const anchor = xml.slice(element.start, element.end)
    const inner = children(anchor)
    // The pictures and text boxes the reader models are written from the sheet.
    const rewritten = inner.some((child) => {
      const body = anchor.slice(child.start, child.end)
      if (child.name === "pic") return /\br:embed=/.test(body)
      return child.name === "sp" && /\btxBox="(?:1|true)"/.test(body)
    })
    if (rewritten && element.name !== "absoluteAnchor") continue
    const chart = /<(?:[\w-]+:)?chart\b[^>]*?\s[\w-]+:id="([^"]*)"/.exec(anchor)
    const rel = chart && rels.get(chart[1])
    if (rel) {
      const target = resolvePath(dirname(path), rel.target)
      if (charts.has(target) && !kept.has(target)) continue
    }
    for (const [, id] of anchor.matchAll(/\bcNvPr\s+id="(\d+)"/g))
      lastId = Math.max(lastId, Number(id))
    anchors.push(
      anchor.replace(/\b(r:(?:id|embed|link|pict|dm|lo|qs|cs))="([^"]*)"/g, (all, name, id) => {
        const found = rels.get(id)
        if (!found) return all
        let next = ids.get(id)
        if (!next) {
          ids.set(id, (next = `rIdKept${ids.size + 1}`))
          links.push(relationshipFor(found, next, dirname(path)))
          if (found.targetMode !== "External")
            plan.keep.add(resolvePath(dirname(path), found.target))
        }
        return `${name}="${next}"`
      }),
    )
  }
  if (!anchors.length) return true

  const root = xml.slice(0, elements[0].start)
  const close = xml.slice(elements.at(-1)!.end)
  plan.later.push(({ types }) => {
    const generated = entry.drawing
    let added: string[] = []
    let generatedLinks: string[] = []
    if (generated) {
      const body = generated.body.drawingXml
      const namespaces = [...body.slice(0, 1000).matchAll(/\sxmlns:(\w+)="[^"]*"/g)]
      added = children(body).map((element) => {
        const anchor = body
          .slice(element.start, element.end)
          .replace(/(\bcNvPr id=")(\d+)"/g, (_, head, id) => `${head}${lastId + Number(id)}"`)
        const declarations = namespaces
          .filter(([, prefix]) => !anchor.includes(`xmlns:${prefix}=`))
          .map(([declaration]) => declaration)
          .join("")
        const end = anchor.search(/[\s/>]/)
        return anchor.slice(0, end) + declarations + anchor.slice(end)
      })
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
        drawingXml: root + anchors.join("") + added.join("") + close,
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
    const xml = decoder.decode(plan.entries.get(path))
    const name = parseXml(xml).attrs.name
    const i =
      entry.sheet.tables?.findIndex(
        (table) => table.name === name && JSON.stringify(table) === opened.tables.get(name),
      ) ?? -1
    if (i < 0) {
      for (const target of internalTargets(plan.entries, path)) plan.drop.add(target)
      continue
    }
    const n = entry.result.tables[i].globalTableIndex
    // Differential styles are renumbered by the rebuild.
    ;(entry.saved!.tableXml ??= [])[i] = xml
      .replace(/(<(?:[\w-]+:)?table\b[^>]*?\sid=")\d+"/, `$1${n}"`)
      .replace(/\s(?:\w*DxfId|dxfId|\w*CellStyle)="[^"]*"/g, "")
    const base = dirname(path)
    const relations = links.map((link) => relationshipFor(link, link.id, base))
    for (const target of internalTargets(plan.entries, path)) plan.keep.add(target)
    plan.later.push(({ zip }) =>
      addXml(zip, relsPathFor(part.tablePath(n)), relationshipsXml(relations)),
    )
  }
}

const note = /ObjectType="Note"/
const shapes = /<v:shape\b[\s\S]*?<\/v:shape>/g
const idmap = /(<o:idmap\b[^>]*?\bdata=")([^"]*)"/

function reserveBlocks(plan: SheetPlan, xml: string): number[] {
  const data = idmap.exec(xml)?.[2].split(",").map(Number) ?? []
  for (const block of data) plan.blocks.add(block)
  for (const [, id] of xml.matchAll(/_x0000_s(\d+)/g))
    plan.blocks.add(Math.floor(Number(id) / 1024))
  return data
}

/** A preserved VML drawing and the media it shows, under a name no comment drawing uses. */
function planVml(plan: SheetPlan, path: string) {
  const base = dirname(path)
  const links = relationshipsOf(plan.entries, path).map((rel) => relationshipFor(rel, rel.id, base))
  return {
    xml: decoder.decode(plan.entries.get(path)),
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
function moveComments(plan: SheetPlan, xml: string, own: number[]): string {
  let block = 1
  while (plan.blocks.has(block)) block++
  plan.blocks.add(block)
  let next = block * 1024 + 1
  return xml
    .replace(idmap, `$1${[...own, block].join(",")}"`)
    .replace(/(<v:shape id="_x0000_s)\d+"/g, (_, head) => `${head}${next++}"`)
}

export function planSheet(
  plan: SheetPlan,
  entry: SheetParts,
  opened: OpenedSheet,
  path: string,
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
  for (const fragment of opened.fragments) {
    const refs = [...fragment.xml.matchAll(/\br:\w+="([^"]*)"/g)].map((m) => byId.get(m[1]))
    if (!refs.every((rel) => rel && exists(rel))) continue
    if (fragment.name === "legacyDrawing") {
      const vml = planVml(plan, resolvePath(dir, refs[0]!.target))
      if ((vml.xml.match(shapes) ?? []).some((shape) => !note.test(shape))) {
        controls = vml
        vml.keep()
      }
      continue
    }
    if (fragment.name === "legacyDrawingHF") {
      const vml = planVml(plan, resolvePath(dir, refs[0]!.target))
      const to = `xl/drawings/vmlDrawingHF${entry.number}.vml`
      vml.keep()
      reserveBlocks(plan, vml.xml)
      headers.push({ rel: refs[0]!, to })
      plan.later.push((pkg) => {
        addXml(pkg.zip, to, vml.xml)
        vml.link(pkg, to)
      })
    } else
      for (const rel of refs)
        if (rel!.targetMode !== "External") plan.keep.add(resolvePath(dir, rel!.target))
    fragments.push(fragment)
  }

  const queries = rels.filter((rel) => rel.type.endsWith("/queryTable") && exists(rel))
  for (const rel of queries) plan.keep.add(resolvePath(dir, rel.target))

  let legacy: string | undefined
  if (controls) {
    const vml = controls
    const own = reserveBlocks(plan, vml.xml)
    const original = vml.xml.replace(shapes, (shape) => (note.test(shape) ? "" : shape))
    const to = part.vmlPath(entry.number)
    if (!entry.result.hasComments) legacy = "../" + to.slice(3)
    plan.later.push((pkg) => {
      vml.link(pkg, to)
      const comments = entry.comments
      if (!comments) {
        addXml(pkg.zip, to, original)
        return
      }
      const generated = moveComments(plan, comments.vmlXml, own)
      const type = /<v:shapetype\b[\s\S]*?<\/v:shapetype>/.exec(generated)![0]
      const added =
        (original.includes('id="_x0000_t202"') ? "" : type) + generated.match(shapes)!.join("")
      const merged = original
        .replace(idmap, () => idmap.exec(generated)![0])
        .replace(/<\/xml>\s*$/, () => added + "</xml>")
      entry.comments = { ...comments, vmlXml: merged }
      plan.merged.add(entry)
    })
  }

  if (!fragments.length && !queries.length && !legacy) return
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
    const inserts = fragments.map((fragment) => ({
      name: fragment.name,
      xml: fragment.xml.replace(/\b(r:\w+)="([^"]*)"/g, (_, name, id) => {
        const rel = byId.get(id)!
        const header = headers.find((h) => h.rel === rel)
        return `${name}="${link(rel, header ? "../" + header.to.slice(3) : targetOf(dir, rel))}"`
      }),
    }))
    if (legacy) {
      const rel = { type: OFFICE_RELS + "/vmlDrawing" }
      inserts.push({
        name: "legacyDrawing",
        xml: xmlSelfClose("legacyDrawing", { "r:id": link(rel, legacy) }),
      })
    }
    return splice(
      xml,
      inserts,
      fragments.flatMap((f) => f.ignorable),
    )
  }
}

/** `xml` is the worksheet from the end of its rows. */
function splice(
  xml: string,
  inserts: { name: string; xml: string }[],
  ignorable: [string, string][],
): { tail: string; declarations: string } {
  const from = xml.startsWith("</sheetData>") ? "</sheetData>".length : 0
  for (const insert of inserts) {
    const present = children(xml, from, 1)
    if (insert.name === "extLst") {
      const extensions = children(insert.xml)
        .map((e) => insert.xml.slice(e.start, e.end))
        .filter((ext) => !rebuiltExtensions.test(ext.slice(0, ext.indexOf(">"))))
      if (!extensions.length) continue
      // Prefixes declared on the original list have to stay in scope.
      const open = insert.xml.slice(0, insert.xml.indexOf(">"))
      const declarations = open.match(/\sxmlns:\w+="[^"]*"/g) ?? []
      const body = extensions
        .map((ext) => {
          const end = ext.search(/[\s/>]/)
          const missing = declarations.filter((d) => !ext.slice(0, ext.indexOf(">")).includes(d))
          return ext.slice(0, end) + missing.join("") + ext.slice(end)
        })
        .join("")
      const list = present.find((e) => e.name === "extLst")
      if (list) {
        const at = list.end - "</extLst>".length
        xml = xml.slice(0, at) + body + xml.slice(at)
      } else {
        const at = xml.lastIndexOf("</worksheet>")
        xml = xml.slice(0, at) + `<extLst>${body}</extLst>` + xml.slice(at)
      }
      continue
    }
    const order = worksheetOrder.indexOf(insert.name)
    const at =
      present.find((e) => worksheetOrder.indexOf(e.name) > order)?.start ??
      xml.lastIndexOf("</worksheet>")
    xml = xml.slice(0, at) + insert.xml + xml.slice(at)
  }
  let declarations = ""
  if (ignorable.length) {
    const map = new Map(ignorable)
    declarations = ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
    for (const [prefix, uri] of map) declarations += ` xmlns:${prefix}="${xmlEscapeAttr(uri)}"`
    declarations += ` mc:Ignorable="${[...map.keys()].join(" ")}"`
  }
  return { tail: xml, declarations }
}
