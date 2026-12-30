import type { WriteSheet, NamedRange, WriteOptions } from "../_types"
import { xmlDocument, xmlElement, xmlSelfClose, xmlEscape } from "../xml/writer"
import type { WorkbookPreferences } from "./workbook-reader"
import { writePasswordDigest } from "./password"
import { METADATA_REL_TYPE, METADATA_PART_PATH } from "./metadata"
import { addFuturePrefixes } from "./formula-prefix"
import { FPB_REL_TYPE, FPB_PART_PATH } from "./feature-property-bag"
import * as part from "./package-parts"
import type { ContentTypesOptions } from "./content-types-writer"
import { relationship, relationshipsXml, OFFICE_RELS, PACKAGE_RELS } from "./package-parts"

const NS_SPREADSHEET = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

export interface PivotCacheRef {
  cacheId: number
  rId: string
}

export function writeWorkbookXml(
  sheets: WriteSheet[],
  namedRanges?: NamedRange[],
  dateSystem?: "1900" | "1904",
  activeSheet?: number,
  workbookProtection?: WriteOptions["workbookProtection"],
  externalLinkRels?: ReadonlyArray<{ rId: string }>,
  pivotCacheRefs?: ReadonlyArray<PivotCacheRef>,
  slicerCacheRels?: ReadonlyArray<{ rId: string }>,
  timelineCacheRels?: ReadonlyArray<{ rId: string }>,
  saved?: {
    views: Record<string, string>[]
    properties?: WorkbookPreferences
  },
): string {
  const parts: string[] = []

  const date1904 = dateSystem === "1904" ? 1 : undefined
  if (date1904 || saved?.properties) {
    parts.push(xmlSelfClose("workbookPr", { ...saved?.properties, date1904 }))
  }

  // CT_Workbook requires protection before views and external references before names.
  if (workbookProtection) {
    const protAttrs: Record<string, string | number> = {}
    if (workbookProtection.lockStructure) protAttrs["lockStructure"] = 1
    if (workbookProtection.lockWindows) protAttrs["lockWindows"] = 1
    if (workbookProtection.lockRevision) protAttrs["lockRevision"] = 1
    writePasswordDigest(
      protAttrs,
      "workbook",
      workbookProtection.password,
      workbookProtection.digest,
    )
    writePasswordDigest(protAttrs, "revisions", undefined, workbookProtection.revisionsDigest)
    parts.push(xmlSelfClose("workbookProtection", protAttrs))
  }

  const views = saved?.views.length
    ? saved.views
    : [{ xWindow: 0, yWindow: 0, windowWidth: 16384, windowHeight: 8192 }]
  parts.push(
    xmlElement(
      "bookViews",
      undefined,
      views.map((view, i) =>
        xmlSelfClose("workbookView", i ? view : { ...view, activeTab: activeSheet ?? 0 }),
      ),
    ),
  )

  parts.push(sheetList(sheets))

  if (externalLinkRels && externalLinkRels.length > 0) {
    const refChildren = externalLinkRels.map((r) =>
      xmlSelfClose("externalReference", { "r:id": r.rId }),
    )
    parts.push(xmlElement("externalReferences", undefined, refChildren))
  }

  if (namedRanges && namedRanges.length > 0) {
    parts.push(definedNames(sheets, namedRanges))
  }

  // Excel for the web ignores fullCalcOnLoad when calcId is zero.
  parts.push(xmlSelfClose("calcPr", { calcId: 191029, fullCalcOnLoad: 1 }))

  if (pivotCacheRefs && pivotCacheRefs.length > 0) {
    const cacheChildren = pivotCacheRefs.map((c) =>
      xmlSelfClose("pivotCache", { cacheId: c.cacheId, "r:id": c.rId }),
    )
    parts.push(xmlElement("pivotCaches", undefined, cacheChildren))
  }

  const extElements = cacheExtensions(slicerCacheRels, timelineCacheRels)
  if (extElements.length > 0) {
    parts.push(xmlElement("extLst", undefined, extElements))
  }

  return xmlDocument("workbook", { xmlns: NS_SPREADSHEET, "xmlns:r": OFFICE_RELS }, parts)
}

function sheetList(sheets: WriteSheet[]): string {
  const sheetElements: string[] = []

  for (let i = 0; i < sheets.length; i++) {
    const sheet = sheets[i]
    const attrs: Record<string, string | number> = {
      name: sheet.name,
      sheetId: i + 1,
      "r:id": `rId${i + 1}`,
    }
    if (sheet.hidden) {
      attrs["state"] = "hidden"
    } else if (sheet.veryHidden) {
      attrs["state"] = "veryHidden"
    }
    sheetElements.push(xmlSelfClose("sheet", attrs))
  }

  return xmlElement("sheets", undefined, sheetElements)
}

function definedNames(sheets: WriteSheet[], namedRanges: NamedRange[]): string {
  const sheetIndexMap = new Map<string, number>()
  for (let i = 0; i < sheets.length; i++) {
    sheetIndexMap.set(sheets[i].name, i)
  }

  const dnElements: string[] = []

  for (const nr of namedRanges) {
    const attrs: Record<string, string | number> = {
      name: nr.name,
    }

    if (nr.scope !== undefined) {
      const idx = sheetIndexMap.get(nr.scope)
      if (idx !== undefined) {
        attrs["localSheetId"] = idx
      }
    }

    if (nr.comment) {
      attrs["comment"] = nr.comment
    }

    if (nr.hidden) {
      attrs["hidden"] = 1
    }

    dnElements.push(xmlElement("definedName", attrs, xmlEscape(addFuturePrefixes(nr.range))))
  }

  return xmlElement("definedNames", undefined, dnElements)
}

function cacheExtensions(
  slicerCacheRels?: ReadonlyArray<{ rId: string }>,
  timelineCacheRels?: ReadonlyArray<{ rId: string }>,
): string[] {
  const extElements: string[] = []

  if (slicerCacheRels && slicerCacheRels.length > 0) {
    const slicerRefs = slicerCacheRels.map((r) =>
      xmlSelfClose("x14:slicerCache", { "r:id": r.rId }),
    )
    const slicerCachesEl = xmlElement("x14:slicerCaches", undefined, slicerRefs)
    extElements.push(
      xmlElement(
        "ext",
        {
          uri: "{BBE1A952-AA13-448E-AADC-164F8A28A991}",
          "xmlns:x14": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
        },
        [slicerCachesEl],
      ),
    )
  }

  if (timelineCacheRels && timelineCacheRels.length > 0) {
    const timelineRefs = timelineCacheRels.map((r) =>
      xmlSelfClose("x15:timelineCachePivotCache", { "r:id": r.rId }),
    )
    const timelineCachesEl = xmlElement("x15:timelineCachePivotCaches", undefined, timelineRefs)
    extElements.push(
      xmlElement(
        "ext",
        {
          uri: "{7E03D99C-DC04-49D9-9315-930204A7B6E9}",
          "xmlns:x15": "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main",
        },
        [timelineCachesEl],
      ),
    )
  }

  return extElements
}

interface Link {
  rId: string
  target: string
}

export interface PivotCacheTarget {
  cacheId: number
  target: string
  rId?: string
}

interface WorkbookLinks {
  xml: string
  external: readonly Link[]
  pivots: PivotCacheRef[]
  slicers: readonly Link[]
  timelines: readonly Link[]
}

function baseRelationships(types: ContentTypesOptions): string[] {
  const children: string[] = []
  function add(type: string, path: string) {
    children.push(relationship(`rId${children.length + 1}`, type, path.slice(3)))
  }
  for (let i = 1; i <= types.sheetCount; i++) add(OFFICE_RELS + "/worksheet", part.worksheetPath(i))
  add(OFFICE_RELS + "/styles", part.STYLES)
  if (types.hasSharedStrings) add(OFFICE_RELS + "/sharedStrings", part.STRINGS)
  add(OFFICE_RELS + "/theme", part.THEME)
  if (types.hasMetadata) add(METADATA_REL_TYPE, METADATA_PART_PATH)
  if (types.hasMacros)
    add("http://schemas.microsoft.com/office/2006/relationships/vbaProject", part.MACROS)
  if (types.hasFeaturePropertyBag) add(FPB_REL_TYPE, FPB_PART_PATH)
  if (types.hasPersons)
    add("http://schemas.microsoft.com/office/2017/10/relationships/person", part.PERSONS)
  return children
}

function finishRelationships(
  children: string[],
  hasCellImages: boolean | undefined,
  external: readonly Link[],
  pivots: readonly Link[],
  slicers: readonly Link[],
  timelines: readonly Link[],
): string {
  function append(type: string, links: readonly Link[]) {
    for (const link of links) children.push(relationship(link.rId, type, link.target))
  }
  append(OFFICE_RELS + "/externalLink", external)
  if (hasCellImages)
    children.push(
      relationship(
        `rId${children.length + 1}`,
        "http://www.wps.cn/officeDocument/2017/relationships/cellimage",
        part.CELL_IMAGES.slice(3),
      ),
    )
  append(OFFICE_RELS + "/pivotCacheDefinition", pivots)
  append("http://schemas.microsoft.com/office/2007/relationships/slicerCache", slicers)
  append("http://schemas.microsoft.com/office/2011/relationships/timelineCache", timelines)
  return relationshipsXml(children)
}

export function workbookLinks(
  types: ContentTypesOptions,
  caches: PivotCacheTarget[],
): WorkbookLinks {
  const children = baseRelationships(types)
  // Saved references historically exclude the property bag from their numbering.
  let next = children.length + 1 - (types.hasFeaturePropertyBag ? 1 : 0)
  function links(indices: number[] | undefined, path: (n: number) => string) {
    return (indices ?? []).map((n) => ({ rId: `rId${next++}`, target: path(n).slice(3) }))
  }
  const external = links(types.externalLinkIndices, part.externalPath)
  if (types.hasCellImages) next++
  const pivots = caches.map(({ cacheId, target, rId }) => ({
    cacheId,
    target,
    rId: rId ?? `rId${next++}`,
  }))
  const slicers = links(types.slicerCacheIndices, part.slicerCachePath)
  const timelines = links(types.timelineCacheIndices, part.timelineCachePath)
  return {
    xml: finishRelationships(children, types.hasCellImages, external, pivots, slicers, timelines),
    external,
    pivots,
    slicers,
    timelines,
  }
}

export function writeWorkbookRels(
  sheetCount: number,
  hasSharedStrings: boolean,
  hasMacros?: boolean,
  hasFeaturePropertyBag?: boolean,
  hasPersons?: boolean,
  externalLinkRels: readonly Link[] = [],
  pivotCacheRels: readonly Link[] = [],
  slicerCacheRels: readonly Link[] = [],
  timelineCacheRels: readonly Link[] = [],
  hasCellImages?: boolean,
  hasMetadata?: boolean,
): string {
  const children = baseRelationships({
    sheetCount,
    hasSharedStrings,
    hasMacros,
    hasFeaturePropertyBag,
    hasPersons,
    hasMetadata,
  })
  return finishRelationships(
    children,
    hasCellImages,
    externalLinkRels,
    pivotCacheRels,
    slicerCacheRels,
    timelineCacheRels,
  )
}

export function writeRootRels(options?: {
  hasCoreProps?: boolean
  hasAppProps?: boolean
  hasCustomProps?: boolean
}): string {
  const children = [relationship("rId1", OFFICE_RELS + "/officeDocument", part.WORKBOOK)]
  function add(type: string, target: string) {
    children.push(relationship(`rId${children.length + 1}`, type, target))
  }
  if (options?.hasCoreProps) add(PACKAGE_RELS + "/metadata/core-properties", part.CORE)
  if (options?.hasAppProps) add(OFFICE_RELS + "/extended-properties", part.APP)
  if (options?.hasCustomProps) add(OFFICE_RELS + "/custom-properties", part.CUSTOM)
  return relationshipsXml(children)
}
