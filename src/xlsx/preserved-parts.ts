import type { Chart, Sheet, SheetChart } from "../_types"
import { parseSax } from "../xml/parser"
import { cloneChart } from "./chart-clone"
import { FEATURE_PROPERTY_BAG_PART_PATH } from "./feature-property-bag"
import { METADATA_PART_PATH } from "./metadata"
import {
  dirname,
  findRIdAttr,
  parseRelationships,
  relsPathFor,
  resolvePath,
  type Relationship,
} from "./relationships"
import type { XlsxPackage } from "./package-writer"
import type { ContentTypesOptions } from "./content-types-writer"
import type { SheetParts, SavedSheetLinks } from "./sheet-parts"
import * as part from "./package-parts"

type Entries = ReadonlyMap<string, Uint8Array>

const regenerated = [
  part.WORKBOOK,
  "xl/worksheets/",
  part.STRINGS.toLowerCase(),
  part.STYLES,
  "[content_types].xml",
  "_rels/.rels",
  relsPathFor(part.WORKBOOK),
  part.CORE.toLowerCase(),
  part.APP.toLowerCase(),
  "xl/drawings/drawing",
  "xl/drawings/_rels/drawing",
  "xl/drawings/vmldrawing",
  "xl/comments",
  "xl/tables/table",
  "xl/media/image",
]

function numberedParts(entries: Entries, types: ContentTypesOptions): void {
  const groups = new Map<string, number[]>()
  for (const path of entries.keys()) {
    const m = /^xl\/([a-z/]+)(\d+)\.xml$/i.exec(path)
    if (!m) continue
    const stem = m[1].toLowerCase()
    const numbers = groups.get(stem)
    if (numbers) numbers.push(Number(m[2]))
    else groups.set(stem, [Number(m[2])])
  }
  function indices(stem: string) {
    return groups.get(stem.toLowerCase())?.sort((a, b) => a - b)
  }
  types.externalLinkIndices = indices("externalLinks/externalLink")
  types.pivotCacheDefinitionIndices = indices("pivotCache/pivotCacheDefinition")
  types.pivotCacheRecordIndices = indices("pivotCache/pivotCacheRecords")
  types.pivotTableIndices = indices("pivotTables/pivotTable")
  types.slicerCacheIndices = indices("slicerCaches/slicerCache")
  types.timelineCacheIndices = indices("timelineCaches/timelineCache")
  types.slicerIndices = indices("slicers/slicer")
  types.timelineIndices = indices("timelines/timeline")
  types.chartIndices = indices("charts/chart")
  types.chartStyleIndices = indices("charts/style")
  types.chartColorsIndices = indices("charts/colors")
  types.hasPersons = entries.has(part.PERSONS)
  types.hasCellImages = entries.has(part.CELL_IMAGES)
}

function originalDrawings(
  entries: Entries,
  sheets: SheetParts[],
  types: ContentTypesOptions,
  keep: Set<string>,
) {
  const generated = new Set<number>()
  let last = 0
  for (const { number, result } of sheets) {
    if (result.drawingRId) {
      generated.add(number)
      last = number
    }
  }
  const preserved = new Set<number>()
  for (const [path, data] of entries) {
    const m = /^xl\/drawings\/drawing(\d+)\.xml$/i.exec(path)
    if (!m) continue
    const n = Number(m[1])
    last = Math.max(last, n)
    if (!types.chartIndices?.length || generated.has(n) || !hasChartReference(data)) continue
    preserved.add(n)
    keep.add(path.toLowerCase())
    const rels = relsPathFor(part.drawingPath(n))
    if (entries.has(rels)) keep.add(rels)
  }
  types.drawingIndices = [...preserved]
  return { preserved, last }
}

function originalSheetLinks(
  rels: Relationship[],
  pivots: Relationship[],
  threaded: boolean,
  drawings: Set<number>,
): SavedSheetLinks {
  const saved: SavedSheetLinks = { slicers: [], timelines: [], pivots: [], threaded }
  let foundDrawing = false
  for (const rel of rels) {
    if (rel.type.endsWith("/relationships/slicer")) saved.slicers.push(rel.target)
    if (rel.type.endsWith("/relationships/timeline")) saved.timelines.push(rel.target)
    if (!foundDrawing && rel.type.endsWith("/relationships/drawing")) {
      const match = /drawing(\d+)\.xml$/i.exec(rel.target)
      if (!match) continue
      foundDrawing = true
      if (drawings.has(Number(match[1]))) saved.drawingTarget = rel.target
    }
  }
  for (const rel of pivots) if (rel.type.endsWith("/pivotTable")) saved.pivots.push(rel.target)
  return saved
}

function restoreSheetParts(
  { sheets, types }: XlsxPackage,
  source: Sheet[],
  entries: Entries,
  keep: Set<string>,
) {
  const drawings = originalDrawings(entries, sheets, types, keep)
  const paths = new Map<string, Uint8Array>()
  for (const [path, data] of entries) {
    if (!/^xl\/worksheets\/_rels\/sheet\d+\.xml\.rels$/i.test(path)) continue
    const key = path.toLowerCase()
    if (!paths.has(key)) paths.set(key, data)
  }
  const decoder = new TextDecoder()
  const threaded: number[] = []
  for (const entry of sheets) {
    const n = entry.number
    const path = relsPathFor(part.worksheetPath(n))
    const bytes = paths.get(path)
    const rels = bytes ? parseRelationships(decoder.decode(bytes)) : []
    // Pivot discovery historically requires exact spelling, unlike drawing and slicer discovery.
    const exact = entries.get(path)
    let pivots: Relationship[] = []
    if (exact && exact === bytes) pivots = rels
    else if (exact) {
      try {
        pivots = parseRelationships(decoder.decode(exact))
      } catch {
        pivots = []
      }
    }
    const hasThread = entries.has(part.threadedPath(n))
    if (hasThread) threaded.push(n)
    entry.saved = originalSheetLinks(rels, pivots, hasThread, drawings.preserved)
    const charts = source[n - 1].charts
    if (!charts?.length) continue
    if (!entry.result.drawingRId && rels.some((r) => r.type.endsWith("/relationships/drawing")))
      continue
    entry.charts = toWriteCharts(charts)
    if (!entry.result.drawingRId && entry.charts.length) entry.drawingNumber = ++drawings.last
  }
  types.threadedCommentSheetIndices = threaded
}

export function restoreParts(pkg: XlsxPackage, source: Sheet[], entries: Entries): Set<string> {
  const { types } = pkg
  numberedParts(entries, types)
  const caches = collectWorkbookPivotCaches(entries)
  pkg.caches = caches
  types.pivotCacheDefinitionPaths = caches
    .filter((c) => !STANDARD_PIVOT_CACHE_DEFINITION.test(c.path))
    .map((c) => c.path)
  types.pivotCacheRecordPaths = caches
    .flatMap((c) => c.recordsPaths)
    .filter((p) => !STANDARD_PIVOT_CACHE_RECORDS.test(p))
  const keep = collectCellImageMediaPaths(entries)
  restoreSheetParts(pkg, source, entries, keep)
  return keep
}

export function copyPreserved(
  { zip, types, sheets }: XlsxPackage,
  entries: Entries,
  keep: Set<string>,
): void {
  const replaced = new Set<string>()
  // A cell-image target can also be an exact path owned by the regenerated package.
  if (keep.size) {
    replaced.add("[Content_Types].xml")
    replaced.add("_rels/.rels")
    replaced.add(part.WORKBOOK)
    replaced.add(relsPathFor(part.WORKBOOK))
    replaced.add(part.STYLES)
    replaced.add(part.CORE)
    replaced.add(part.APP)
    if (types.hasSharedStrings) replaced.add(part.STRINGS)
  }
  for (const { number, result, comments, drawing } of sheets) {
    if (keep.size) {
      replaced.add(part.worksheetPath(number))
      replaced.add(relsPathFor(part.worksheetPath(number)))
      if (comments) {
        replaced.add(part.commentsPath(number))
        replaced.add(part.vmlPath(number))
      }
      for (const table of result.tables) replaced.add(part.tablePath(table.globalTableIndex))
    }
    if (!drawing) continue
    if (keep.size) {
      replaced.add(drawing.path)
      replaced.add(relsPathFor(drawing.path))
      for (const image of drawing.body.images) replaced.add(image.path)
    }
    for (const chart of drawing.body.charts) {
      const path = part.chartPath(chart.globalChartIndex)
      replaced.add(path)
      replaced.add(relsPathFor(path))
    }
  }
  for (const [path, data] of entries) {
    const lower = path.toLowerCase()
    if (lower === "xl/calcchain.xml" || replaced.has(path)) continue
    if (types.hasMetadata && lower === METADATA_PART_PATH) continue
    if (types.hasFeaturePropertyBag && lower === FEATURE_PROPERTY_BAG_PART_PATH) continue
    if (!keep.has(lower) && regenerated.some((prefix) => lower.startsWith(prefix))) continue
    zip.add(path, data, { compress: false })
  }
}

function collectCellImageMediaPaths(entries: Entries): Set<string> {
  const paths = new Set<string>()
  const data = entries.get(relsPathFor(part.CELL_IMAGES))
  if (data) {
    const xml = new TextDecoder().decode(data)
    for (const m of xml.matchAll(/Target\s*=\s*"([^"]+)"/g))
      paths.add(resolvePath("xl", m[1]).toLowerCase())
  }
  return paths
}

function hasChartReference(data: Uint8Array): boolean {
  return /:chart[ \t\n\r>/]/.test(new TextDecoder().decode(data))
}

const STANDARD_PIVOT_CACHE_DEFINITION = /^xl\/pivotCache\/pivotCacheDefinition\d+\.xml$/i
const STANDARD_PIVOT_CACHE_RECORDS = /^xl\/pivotCache\/pivotCacheRecords\d+\.xml$/i

interface PivotCachePart {
  cacheId: number
  target: string
  path: string
  recordsPaths: string[]
}

function collectWorkbookPivotCaches(rawEntries: ReadonlyMap<string, Uint8Array>): PivotCachePart[] {
  const decoder = new TextDecoder("utf-8")
  const rootRels = parseRelationships(decoder.decode(rawEntries.get("_rels/.rels")))
  const workbookRel = rootRels.find((r) => r.type.endsWith("/officeDocument"))
  if (!workbookRel) return []
  const workbookPath = resolvePath("", workbookRel.target)
  const workbookDir = dirname(workbookPath)
  const workbookBytes = rawEntries.get(workbookPath)
  const relsBytes = rawEntries.get(relsPathFor(workbookPath))
  if (!workbookBytes || !relsBytes) return []
  const rels = parseRelationships(decoder.decode(relsBytes))
  const caches: PivotCachePart[] = []
  const scopes: Record<string, string>[] = []
  let inPivotCaches = false
  parseSax(decoder.decode(workbookBytes), {
    onOpenTag(tag, attrs) {
      scopes.push(attrs)
      const local = tag.slice(tag.indexOf(":") + 1)
      if (local === "pivotCaches") inPivotCaches = true
      if (!inPivotCaches || local !== "pivotCache") return
      const cacheId = attrs.cacheId === undefined ? NaN : Number(attrs.cacheId)
      const rId = findRIdAttr(attrs, scopes)
      const rel = rels.find((r) => r.id === rId)
      if (Number.isNaN(cacheId) || !rel) return
      const cachePath = resolvePath(workbookDir, rel.target)
      if (!rawEntries.has(cachePath)) return
      const target = cachePath.startsWith("xl/") ? cachePath.slice(3) : `/${cachePath}`
      const cacheRelsBytes = rawEntries.get(relsPathFor(cachePath))
      const recordsPaths = cacheRelsBytes
        ? parseRelationships(decoder.decode(cacheRelsBytes))
            .filter((r) => r.type.endsWith("/pivotCacheRecords"))
            .map((r) => resolvePath(dirname(cachePath), r.target))
            .filter((p) => rawEntries.has(p))
        : []
      caches.push({ cacheId, target, path: cachePath, recordsPaths })
    },
    onCloseTag(tag) {
      scopes.pop()
      if (tag.slice(tag.indexOf(":") + 1) === "pivotCaches") inPivotCaches = false
    },
  })
  return caches
}

function toWriteCharts(charts: Array<Chart | SheetChart>): SheetChart[] {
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
