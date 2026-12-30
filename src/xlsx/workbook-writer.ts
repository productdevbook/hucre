import type { WriteSheet, NamedRange, WriteOptions } from "../_types"
import { xmlDocument, xmlElement, xmlSelfClose, xmlEscape, xmlEscapeAttr } from "../xml/writer"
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
    calc?: WorkbookPreferences
    customViews?: WorkbookPreferences[]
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
  parts.push(xmlSelfClose("calcPr", { ...saved?.calc, calcId: 191029, fullCalcOnLoad: 1 }))

  if (saved?.customViews?.length) {
    const views = saved.customViews.map((view) => xmlSelfClose("customWorkbookView", view))
    parts.push(xmlElement("customWorkbookViews", undefined, views))
  }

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
}

interface WorkbookLinks {
  xml: string
  external: readonly Link[]
  pivots: PivotCacheRef[]
  slicers: readonly Link[]
  timelines: readonly Link[]
}

export function workbookLinks(
  types: ContentTypesOptions,
  caches: PivotCacheTarget[],
  fresh = false,
): WorkbookLinks {
  function targets(indices: number[] | undefined, path: (n: number) => string) {
    return (indices ?? []).map((n) => ({ target: path(n).slice(3) }))
  }
  return allocateLinks(
    types,
    targets(types.externalLinkIndices, part.externalPath),
    caches,
    targets(types.slicerCacheIndices, part.slicerCachePath),
    targets(types.timelineCacheIndices, part.timelineCachePath),
    fresh,
  )
}

function allocateLinks(
  types: ContentTypesOptions,
  externalTargets: readonly { target: string }[],
  caches: readonly PivotCacheTarget[],
  slicerTargets: readonly { target: string }[],
  timelineTargets: readonly { target: string }[],
  fresh = false,
): WorkbookLinks {
  const children: string[] = []
  function add(type: string, target: string, pivot?: number) {
    const rId = pivot ? `rIdPivot${pivot}` : `rId${children.length + 1}`
    children.push(relationship(rId, type, target))
    return { rId, target }
  }
  for (let i = 1; i <= types.sheetCount; i++) {
    const foreign = types.foreignSheets?.get(i)
    if (foreign) add(OFFICE_RELS + "/" + foreign.kind, "/" + foreign.path)
    else add(OFFICE_RELS + "/worksheet", part.worksheetPath(i).slice(3))
  }
  add(OFFICE_RELS + "/styles", part.STYLES.slice(3))
  if (types.hasSharedStrings) add(OFFICE_RELS + "/sharedStrings", part.STRINGS.slice(3))
  if (types.hasTheme !== false) add(OFFICE_RELS + "/theme", part.THEME.slice(3))
  if (types.hasMetadata) add(METADATA_REL_TYPE, METADATA_PART_PATH.slice(3))
  if (types.hasMacros)
    add("http://schemas.microsoft.com/office/2006/relationships/vbaProject", part.MACROS.slice(3))
  if (types.hasFeaturePropertyBag) add(FPB_REL_TYPE, FPB_PART_PATH.slice(3))
  if (types.hasPersons)
    add("http://schemas.microsoft.com/office/2017/10/relationships/person", part.PERSONS.slice(3))
  const external = externalTargets.map(({ target }) => add(OFFICE_RELS + "/externalLink", target))
  if (types.hasCellImages)
    add("http://www.wps.cn/officeDocument/2017/relationships/cellimage", part.CELL_IMAGES.slice(3))
  const pivots = caches.map(({ cacheId, target }, i) => ({
    cacheId,
    ...add(OFFICE_RELS + "/pivotCacheDefinition", target, fresh ? i + 1 : undefined),
  }))
  const slicers = slicerTargets.map(({ target }) =>
    add("http://schemas.microsoft.com/office/2007/relationships/slicerCache", target),
  )
  const timelines = timelineTargets.map(({ target }) =>
    add("http://schemas.microsoft.com/office/2011/relationships/timelineCache", target),
  )
  addExtraLinks(children, types.workbookLinks, "xl/")
  return { xml: relationshipsXml(children), external, pivots, slicers, timelines }
}

function addExtraLinks(
  children: string[],
  links: ContentTypesOptions["rootLinks"],
  base = "",
): void {
  const linked = children.join("")
  for (const [i, { type, path }] of (links ?? []).entries()) {
    const target = path.startsWith(base) ? path.slice(base.length) : "/" + path
    if (!linked.includes(`Target="${xmlEscapeAttr(target)}"`))
      children.push(relationship(`rIdKept${i + 1}`, type, target))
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
  return allocateLinks(
    {
      sheetCount,
      hasSharedStrings,
      hasMacros,
      hasFeaturePropertyBag,
      hasPersons,
      hasMetadata,
      hasCellImages,
    },
    externalLinkRels,
    pivotCacheRels.map(({ target }, cacheId) => ({ cacheId, target })),
    slicerCacheRels,
    timelineCacheRels,
  ).xml
}

export function writeRootRels(options?: {
  rootLinks?: ContentTypesOptions["rootLinks"]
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
  addExtraLinks(children, options?.rootLinks)
  return relationshipsXml(children)
}
