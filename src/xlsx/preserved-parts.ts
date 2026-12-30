import type { Sheet, Workbook } from "../_types"
import { parseSax } from "../xml/parser"
import { FEATURE_PROPERTY_BAG_PART_PATH } from "./feature-property-bag"
import { METADATA_PART_PATH } from "./metadata"
import { dirname, findRIdAttr, parseRelationships, relsPathFor, resolvePath } from "./relationships"
import type { XlsxPackage } from "./package-writer"
import type { ContentTypesOptions } from "./content-types-writer"
import { sameValue } from "../_opened-values"
import { parseCustomProperties } from "./doc-props-reader"
import type { RoundtripState } from "./roundtrip"
import type { SheetParts } from "./sheet-parts"
import {
  finishSheets,
  planDrawing,
  planSheet,
  toWriteCharts,
  type SheetPlan,
} from "./preserved-sheet"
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
  "xl/tables/table",
  "xl/tables/_rels/",
]

function numberedParts(entries: Entries, types: ContentTypesOptions, drop: Set<string>): void {
  const groups = new Map<string, number[]>()
  for (const path of entries.keys()) {
    if (drop.has(path)) continue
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
  types.threadedCommentSheetIndices = indices("threadedComments/threadedComment")
  types.hasPersons = entries.has(part.PERSONS)
  types.hasCellImages = entries.has(part.CELL_IMAGES)
}

function includeDependencies(entries: Entries, paths: Set<string>): void {
  const decoder = new TextDecoder()
  for (const path of paths) {
    if (path.endsWith(".rels")) continue
    const rels = relsPathFor(path)
    const bytes = entries.get(rels)
    if (!bytes) continue
    paths.add(rels)
    for (const rel of parseRelationships(decoder.decode(bytes))) {
      if (rel.targetMode !== "External") paths.add(resolvePath(dirname(path), rel.target))
    }
  }
}

const drawingNumberOf = (path: string) =>
  Number(/^xl\/drawings\/drawing(\d+)\.xml$/i.exec(path)?.[1] ?? 0)

/** A chart sheet nothing was added to; anything added makes it an ordinary worksheet. */
function isUntouchedChartsheet({ sheet }: SheetParts, source: Sheet, path: string): boolean {
  return (
    source.kind === "chartsheet" &&
    path.startsWith("xl/chartsheets/") &&
    !sheet.cells?.size &&
    !sheet.rows?.length &&
    !sheet.images?.length &&
    !sheet.textBoxes?.length &&
    !source.charts?.length
  )
}

function restoreSheetParts(
  { sheets, types }: XlsxPackage,
  workbook: Workbook,
  { rawEntries: entries, originalSheetIndexes, originalSheetPaths }: RoundtripState,
  sheetViews: RoundtripState["sheetViews"],
): SheetPlan {
  const source = workbook.sheets
  const keep = new Set<string>()
  const drop = new Set<string>()
  const plan: SheetPlan = {
    entries,
    keep,
    drop,
    later: [],
    blocks: new Set(),
    merged: new Set(),
    replaced: new Map(),
  }
  const owners = new Map<number, SheetParts>()
  const drawings = new Set<number>()
  let last = 0
  const foreign = new Set<string>()
  for (const entry of sheets) {
    const index = originalSheetIndexes.get(source[entry.number - 1])
    if (index !== undefined) owners.set(index, entry)
    const path = index === undefined ? undefined : originalSheetPaths[index]
    if (path && isUntouchedChartsheet(entry, source[entry.number - 1], path)) {
      entry.foreign = true
      foreign.add(path)
      ;(types.foreignSheets ??= new Map()).set(entry.number, { kind: "chartsheet", path })
      continue
    }
    entry.saved = { slicers: [], timelines: [], pivots: [] }
    if (entry.result.drawingRId) last = entry.number
  }
  if (foreign.size) {
    includeDependencies(entries, foreign)
    const legacy = new Set<number>()
    for (const path of foreign) {
      const match = /^xl\/(?:comments|drawings\/vmlDrawing(?:HF)?)(\d+)\.(?:xml|vml)$/i.exec(path)
      if (match) legacy.add(Number(match[1]))
    }
    let next = sheets.length
    for (const entry of sheets) {
      if (entry.foreign || !legacy.has(entry.number)) continue
      do next++
      while (legacy.has(next))
      entry.legacyNumber = next
    }
  }
  if (entries.has(part.CELL_IMAGES)) keep.add(part.CELL_IMAGES)
  if (entries.has(part.THEME)) keep.add(part.THEME)
  const decoder = new TextDecoder()
  for (const [index, path] of originalSheetPaths.entries()) {
    if (!path) continue
    const entry = owners.get(index)
    if (entry?.foreign) continue
    const links = entry?.saved
    const opened = entry && sheetViews.get(source[entry.number - 1])?.opened
    if (opened) planSheet(plan, entry, opened, path, source[entry.number - 1])
    const bytes = entries.get(relsPathFor(path))
    if (!bytes) continue
    const dir = dirname(path)
    for (const rel of parseRelationships(decoder.decode(bytes))) {
      if (rel.targetMode === "External") continue
      const resolved = resolvePath(dir, rel.target)
      if (!entries.has(resolved)) continue
      const target = dir === "xl/worksheets" ? rel.target : "/" + resolved
      const kind = rel.type.slice(rel.type.lastIndexOf("/") + 1)
      if (kind === "drawing") {
        const n = drawingNumberOf(resolved)
        if (n) last = Math.max(last, n)
        if (links) links.hadDrawing = true
        if (opened && planDrawing(plan, entry, opened, resolved, workbook)) {
          drop.add(resolved)
          continue
        }
        if (
          !n ||
          !links ||
          entry?.result.drawingRId ||
          links.drawingTarget ||
          (!links.preserveDrawing && !hasChartReference(entries.get(resolved)!))
        ) {
          drop.add(resolved)
          continue
        }
        drawings.add(n)
        links.drawingTarget = target
      } else if (!links) {
        drop.add(resolved)
        continue
      } else if (kind === "slicer") links.slicers.push(target)
      else if (kind === "timeline") links.timelines.push(target)
      else if (kind === "pivotTable") links.pivots.push(target)
      else if (kind === "threadedComment") links.threaded = target
      else if (kind === "printerSettings") {
        links.printer = target
        types.printerSettings ??= new Set()
        types.printerSettings.add(resolved)
      } else continue
      keep.add(resolved)
    }
  }

  includeDependencies(entries, keep)
  for (const path of foreign) keep.add(path)
  // Also the drawings only a chart refers to, whose type is not that of a sheet drawing.
  const reserved = new Set([...keep].map(drawingNumberOf))
  for (const n of reserved) last = Math.max(last, n)
  includeDependencies(entries, drop)

  // An explicit thread target takes precedence over the sheet-number fallback.
  for (const [index, original] of originalSheetPaths.entries()) {
    if (!original || keep.has(original)) continue
    drop.add(original)
    drop.add(relsPathFor(original))
    const path = part.threadedPath(index + 1)
    if (!entries.has(path) || keep.has(path) || drop.has(path)) continue
    const links = owners.get(index)?.saved
    if (links && !links.threaded) {
      links.threaded = "../" + path.slice(3)
      keep.add(path)
    } else drop.add(path)
  }
  for (const entry of sheets) {
    if (entry.result.drawingRId && !entry.saved?.composed && reserved.has(entry.number))
      entry.drawingNumber = ++last
    if (entry.saved?.planned) {
      if (entry.saved.composed || (!entry.result.drawingRId && entry.charts?.length))
        entry.drawingNumber = ++last
      continue
    }
    const charts = source[entry.number - 1].charts
    if (!charts?.length || (!entry.result.drawingRId && entry.saved?.hadDrawing)) continue
    entry.charts = toWriteCharts(charts)
    if (!entry.result.drawingRId && entry.charts.length) entry.drawingNumber = ++last
  }
  types.drawingIndices = [...drawings]
  for (const path of keep) drop.delete(path)
  return plan
}

function reserveMedia({ sheets, types, saved }: XlsxPackage, keep: Set<string>): void {
  let firstMedia = Infinity
  let lastMedia = 0
  for (const path of keep) {
    if (!path.includes("media/")) continue
    types.imageExtensions ??= new Set()
    types.imageExtensions.add(path.slice(path.lastIndexOf(".") + 1).toLowerCase())
    const n = Number(/^xl\/media\/image(\d+)\./i.exec(path)?.[1])
    if (n) {
      firstMedia = Math.min(firstMedia, n)
      lastMedia = Math.max(lastMedia, n)
    }
  }
  if (lastMedia && saved) {
    let count = 0
    for (const { sheet } of sheets)
      count += (sheet.images?.length ?? 0) + Number(!!sheet.backgroundImage)
    if (count >= firstMedia) saved.firstImage = lastMedia + 1
  }
}

export function restoreParts(
  pkg: XlsxPackage,
  workbook: Workbook,
  state: RoundtripState,
): SheetPlan {
  const { types } = pkg
  const entries = state.rawEntries
  const preserved = restoreSheetParts(pkg, workbook, state, state.sheetViews)
  numberedParts(entries, types, preserved.drop)
  reserveMedia(pkg, preserved.keep)
  types.hasTheme = entries.has(part.THEME)
  const custom = entries.get(part.CUSTOM)
  if (custom && pkg.saved) {
    const original = parseCustomProperties(new TextDecoder().decode(custom))
    const edited = pkg.options.properties?.custom ?? {}
    pkg.saved.keepCustom =
      Object.keys(edited).length === Object.keys(original).length &&
      Object.entries(original).every(([key, value]) => sameValue(value, edited[key]))
  }
  const caches = collectWorkbookPivotCaches(entries).filter((c) => !preserved.drop.has(c.path))
  pkg.caches = caches
  types.pivotCacheDefinitionPaths = caches
    .filter((c) => !STANDARD_PIVOT_CACHE_DEFINITION.test(c.path))
    .map((c) => c.path)
  types.pivotCacheRecordPaths = caches
    .flatMap((c) => c.recordsPaths)
    .filter((p) => !STANDARD_PIVOT_CACHE_RECORDS.test(p))
  return preserved
}

// Rebuilt, or invalid once the package changes; everything else copied keeps its link.
const unlinked =
  /\/(?:officeDocument|worksheet|chartsheet|dialogsheet|styles|sharedStrings|theme|calcChain|sheetMetadata|vbaProject|core-properties|extended-properties|custom-properties)$|\/digital-signature\//

function originalLinks(entries: Entries, source: string, copied: Set<string>) {
  const bytes = entries.get(relsPathFor(source))
  if (!bytes) return []
  return parseRelationships(new TextDecoder().decode(bytes)).flatMap(({ type, target }) => {
    const path = resolvePath(dirname(source), target)
    return copied.has(path) && !unlinked.test(type) ? [{ type, path }] : []
  })
}

function keepDeclarations(types: ContentTypesOptions, xml: string, copied: Set<string>): void {
  const extensions = new Set([...copied].map((path) => path.slice(path.lastIndexOf(".") + 1)))
  const defaults: [string, string][] = (types.extraDefaults = [])
  const overrides: [string, string][] = (types.extraOverrides = [])
  parseSax(xml, {
    onOpenTag(tag, { Extension, PartName, ContentType }) {
      const local = tag.slice(tag.indexOf(":") + 1)
      if (local === "Default" && extensions.has(Extension)) defaults.push([Extension, ContentType])
      if (local === "Override" && copied.has(PartName.slice(1)))
        overrides.push([PartName.slice(1), ContentType])
    },
  })
}

export function copyPreserved(
  pkg: XlsxPackage,
  { rawEntries: entries, contentTypes }: RoundtripState,
  plan: SheetPlan,
): void {
  const { zip, saved, types } = pkg
  const { keep, drop } = plan
  const copied = new Set<string>()
  for (const [path, data] of entries) {
    if (drop.has(path)) continue
    const lower = path.toLowerCase()
    if (
      lower === "xl/calcchain.xml" ||
      lower === METADATA_PART_PATH ||
      lower === FEATURE_PROPERTY_BAG_PART_PATH
    )
      continue
    if (path === part.CUSTOM && !saved?.keepCustom) continue
    if (regenerated.some((prefix) => lower.startsWith(prefix))) continue
    if (
      !keep.has(path) &&
      /^xl\/(?:comments|drawings\/(?:_rels\/)?(?:vml)?drawing|media\/image)/.test(lower)
    )
      continue
    zip.add(path, plan.replaced.get(path) ?? data, { compress: false })
    copied.add(path)
  }
  keepDeclarations(types, contentTypes, copied)
  types.rootLinks = originalLinks(entries, "", copied)
  types.workbookLinks = originalLinks(entries, part.WORKBOOK, copied)
  finishSheets(plan, pkg)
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
