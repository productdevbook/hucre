import type { ReadOptions, SheetKind, NamedRange, Workbook } from "../_types"
import { decodePart } from "../_decode"
import { ParseError, ZipError } from "../errors"
import { ZipReader } from "../zip/reader"
import { parseXml } from "../xml/parser"
import { parseContentTypes } from "./content-types"
import { readPasswordDigest } from "./password"
import {
  matchesRelType,
  dirname,
  findRIdAttr,
  parseRelationships,
  resolvePath,
  type Relationship,
} from "./relationships"
import { parseSharedStrings, type SharedString } from "./shared-strings"
import { parseStyles, type ParsedStyles } from "./styles"

export function workbookPaths(
  rootRelsXml: string,
): { workbookPath: string; workbookDir: string; workbookRelsPath: string } | null {
  const rootRels = parseRelationships(rootRelsXml)
  const workbookRel = rootRels.find((r) => matchesRelType(r.type, "officeDocument"))
  if (!workbookRel) {
    return null
  }

  const workbookPath = workbookRel.target.startsWith("/")
    ? workbookRel.target.slice(1)
    : workbookRel.target

  // 4. Parse workbook relationships (xl/_rels/workbook.xml.rels)
  const workbookDir = dirname(workbookPath)
  const workbookRelsPath = workbookDir
    ? `${workbookDir}/_rels/${workbookPath.slice(workbookDir.length + 1)}.rels`
    : `_rels/${workbookPath}.rels`

  return { workbookPath, workbookDir, workbookRelsPath }
}

export function sheetPaths(
  workbookDir: string,
  workbookRels: Relationship[],
): { sheetRelMap: Map<string, string>; nonWorksheetKinds: Map<string, SheetKind> } {
  // 8. Build a map of rId → sheet relationship for worksheet paths
  const sheetRelMap = new Map<string, string>()
  // …and one for the tabs that are not worksheets. `<sheets>` lists
  // every tab whatever its kind and the relationship type is what tells
  // them apart, so a chart sheet's rId simply never entered the map
  // above — and the lookup below threw, taking every ordinary worksheet
  // in the book down with it. See #499.
  const nonWorksheetKinds = new Map<string, SheetKind>()
  for (const rel of workbookRels) {
    if (matchesRelType(rel.type, "worksheet")) {
      sheetRelMap.set(rel.id, resolvePath(workbookDir, rel.target))
    } else if (matchesRelType(rel.type, "chartsheet")) {
      nonWorksheetKinds.set(rel.id, "chartsheet")
    } else if (matchesRelType(rel.type, "dialogsheet")) {
      nonWorksheetKinds.set(rel.id, "dialogsheet")
    }
  }

  return { sheetRelMap, nonWorksheetKinds }
}

/** Seekable adapter. Sequential input can use the same path and metadata
 * parsers before the ZIP central directory is available. */
export async function openWorkbook(
  data: Uint8Array,
  options?: ReadOptions,
): Promise<
  ReturnType<typeof parseWorkbookXml> &
    ReturnType<typeof sheetPaths> & {
      zip: ZipReader
      workbookDir: string
      workbookRels: Relationship[]
      sharedStrings: SharedString[]
      parsedStyles: ParsedStyles | null
    }
> {
  // 1. Open ZIP archive
  let zip: ZipReader
  try {
    zip = new ZipReader(data, options?.maxDecompressedBytes)
  } catch (err) {
    if (err instanceof ZipError) throw err
    throw new ParseError("Failed to open XLSX file: not a valid ZIP archive", undefined, {
      cause: err,
    })
  }

  // 2. Parse [Content_Types].xml (validate it exists)
  if (!zip.has("[Content_Types].xml")) {
    throw new ParseError("Invalid XLSX: missing [Content_Types].xml")
  }
  const contentTypesXml = decodePart(
    await zip.extract("[Content_Types].xml"),
    "[Content_Types].xml",
  )
  parseContentTypes(contentTypesXml) // Validate, not strictly needed for reading

  // 3. Parse _rels/.rels to find the workbook path
  if (!zip.has("_rels/.rels")) {
    throw new ParseError("Invalid XLSX: missing _rels/.rels")
  }
  const rootRelsXml = decodePart(await zip.extract("_rels/.rels"), "_rels/.rels")
  const paths = workbookPaths(rootRelsXml)
  if (!paths) throw new ParseError("Invalid XLSX: cannot find workbook relationship in _rels/.rels")
  const { workbookPath, workbookDir, workbookRelsPath } = paths
  let workbookRels: Relationship[] = []
  if (zip.has(workbookRelsPath)) {
    const wbRelsXml = decodePart(await zip.extract(workbookRelsPath), workbookRelsPath)
    workbookRels = parseRelationships(wbRelsXml)
  }

  // 5. Parse xl/workbook.xml for sheet names, order, and date system
  if (!zip.has(workbookPath)) {
    throw new ParseError(`Invalid XLSX: missing workbook at ${workbookPath}`)
  }
  const workbookXml = decodePart(await zip.extract(workbookPath), workbookPath)
  const metadata = parseWorkbookXml(workbookXml, options)

  // 6. Parse shared strings if present
  let sharedStrings: SharedString[] = []
  const ssRel = workbookRels.find((r) => matchesRelType(r.type, "sharedStrings"))
  if (ssRel) {
    const ssPath = resolvePath(workbookDir, ssRel.target)
    if (zip.has(ssPath)) {
      const ssXml = decodePart(await zip.extract(ssPath), ssPath)
      sharedStrings = parseSharedStrings(ssXml)
    }
  }

  // 7. Parse styles if needed (for date detection or if readStyles is true)
  let parsedStyles: ParsedStyles | null = null
  const stylesRel = workbookRels.find((r) => matchesRelType(r.type, "styles"))
  if (stylesRel) {
    const stylesPath = resolvePath(workbookDir, stylesRel.target)
    if (zip.has(stylesPath)) {
      const stylesXml = decodePart(await zip.extract(stylesPath), stylesPath)
      parsedStyles = parseStyles(stylesXml)
    }
  }

  return {
    zip,
    workbookDir,
    workbookRels,
    ...metadata,
    sharedStrings,
    parsedStyles,
    ...sheetPaths(workbookDir, workbookRels),
  }
}

// ── Workbook XML Parsing ─────────────────────────────────────────────

export interface SheetInfo {
  name: string
  sheetId: number
  rId: string
  state?: "visible" | "hidden" | "veryHidden"
}

/**
 * Read workbook settings and the references used to load sheets and pivot caches.
 * Preserve sheet order so localSheetId continues to identify the correct sheet.
 */
export function parseWorkbookXml(
  xml: string,
  options?: ReadOptions,
): {
  sheets: SheetInfo[]
  dateSystem: "1900" | "1904"
  namedRanges: NamedRange[]
  workbookProtection?: Workbook["workbookProtection"]
  /**
   * `<bookViews><workbookView activeTab>` — the tab Excel opens on.
   * Omitted when the file declares tab 0, which is the OOXML default and
   * therefore indistinguishable from "the file said nothing"; the same
   * collapse the chart reader applies to `<c:overlay val="0"/>`.
   */
  activeSheet?: number
  /**
   * Pivot cache wiring read off the workbook's `<pivotCaches>` block.
   * Each entry maps a cacheId (Excel's stable handle) to an rId in
   * `xl/_rels/workbook.xml.rels`.
   */
  pivotCacheRefs: Array<{ cacheId: number; rId: string }>
} {
  const doc = parseXml(xml)

  const sheets: SheetInfo[] = []
  const namedRanges: NamedRange[] = []
  const pivotCacheRefs: Array<{ cacheId: number; rId: string }> = []
  let dateSystem: "1900" | "1904" = "1900"

  // Check date system override from options
  if (options?.dateSystem === "1904") {
    dateSystem = "1904"
  } else if (options?.dateSystem === "1900") {
    dateSystem = "1900"
  }

  let wbProtection: Workbook["workbookProtection"]
  let activeSheet: number | undefined

  // First pass: collect sheets (needed for resolving localSheetId)
  for (const child of doc.children) {
    if (typeof child === "string") continue
    const local = child.local || child.tag

    if (local === "workbookPr") {
      // Check for 1904 date system
      if (child.attrs["date1904"] === "1" || child.attrs["date1904"] === "true") {
        // Only override if auto or not set
        if (!options?.dateSystem || options.dateSystem === "auto") {
          dateSystem = "1904"
        }
      }
    }

    if (local === "workbookProtection") {
      const lockStructure =
        child.attrs["lockStructure"] === "1" || child.attrs["lockStructure"] === "true"
      const lockWindows =
        child.attrs["lockWindows"] === "1" || child.attrs["lockWindows"] === "true"
      // The digests are read too: dropping them unlocked the structure of a
      // password-protected template on open -> save (#622).
      const digest = readPasswordDigest(child.attrs, "workbook")
      const revisionsDigest = readPasswordDigest(child.attrs, "revisions")
      // lockRevision pairs with revisionsPassword: carrying the password
      // without it leaves the digest guarding nothing (#622).
      const lockRevision =
        child.attrs["lockRevision"] === "1" || child.attrs["lockRevision"] === "true"
      if (lockStructure || lockWindows || lockRevision || digest || revisionsDigest) {
        wbProtection = {}
        if (lockStructure) wbProtection.lockStructure = true
        if (lockWindows) wbProtection.lockWindows = true
        if (lockRevision) wbProtection.lockRevision = true
        if (digest) wbProtection.digest = digest
        if (revisionsDigest) wbProtection.revisionsDigest = revisionsDigest
      }
    }

    if (local === "bookViews") {
      for (const viewChild of child.children) {
        if (typeof viewChild === "string") continue
        const viewLocal = viewChild.local || viewChild.tag
        if (viewLocal !== "workbookView") continue
        const tab = Number(viewChild.attrs["activeTab"])
        // Excel writes one workbookView per window; the first is the one
        // that decides the opening tab.
        if (Number.isInteger(tab) && tab > 0 && activeSheet === undefined) activeSheet = tab
      }
    }

    if (local === "sheets") {
      for (const sheetChild of child.children) {
        if (typeof sheetChild === "string") continue
        const sheetLocal = sheetChild.local || sheetChild.tag
        if (sheetLocal === "sheet") {
          const name = sheetChild.attrs["name"] ?? ""
          const sheetId = Number(sheetChild.attrs["sheetId"] ?? "0")
          const rId =
            findRIdAttr(sheetChild.attrs, [doc.attrs, child.attrs, sheetChild.attrs]) ?? ""
          const stateRaw = sheetChild.attrs["state"]
          let state: SheetInfo["state"] = "visible"
          if (stateRaw === "hidden") state = "hidden"
          else if (stateRaw === "veryHidden") state = "veryHidden"

          if (name && rId) {
            sheets.push({ name, sheetId, rId, state })
          }
        }
      }
    }

    if (local === "pivotCaches") {
      for (const pcChild of child.children) {
        if (typeof pcChild === "string") continue
        const pcLocal = pcChild.local || pcChild.tag
        if (pcLocal === "pivotCache") {
          const cacheIdRaw = pcChild.attrs["cacheId"]
          const cacheId = cacheIdRaw === undefined ? NaN : Number(cacheIdRaw)
          const rId = findRIdAttr(pcChild.attrs, [doc.attrs, child.attrs, pcChild.attrs]) ?? ""
          if (rId && !Number.isNaN(cacheId)) {
            pivotCacheRefs.push({ cacheId, rId })
          }
        }
      }
    }
  }

  // Second pass: collect defined names (named ranges)
  for (const child of doc.children) {
    if (typeof child === "string") continue
    const local = child.local || child.tag

    if (local === "definedNames") {
      for (const dnChild of child.children) {
        if (typeof dnChild === "string") continue
        const dnLocal = dnChild.local || dnChild.tag
        if (dnLocal === "definedName") {
          const name = dnChild.attrs["name"] ?? ""
          const rangeText = dnChild.children.filter((c: unknown) => typeof c === "string").join("")

          if (name && rangeText) {
            const nr: NamedRange = { name, range: rangeText }

            // Resolve localSheetId to sheet name
            const localSheetId = dnChild.attrs["localSheetId"]
            if (localSheetId !== undefined) {
              const idx = Number(localSheetId)
              if (idx >= 0 && idx < sheets.length) {
                nr.scope = sheets[idx].name
              }
            }

            // Comment attribute
            if (dnChild.attrs["comment"]) {
              nr.comment = dnChild.attrs["comment"]
            }

            const hidden = dnChild.attrs["hidden"]
            if (hidden === "1" || hidden === "true") {
              nr.hidden = true
            }

            namedRanges.push(nr)
          }
        }
      }
    }
  }

  return {
    sheets,
    dateSystem,
    namedRanges,
    workbookProtection: wbProtection,
    activeSheet,
    pivotCacheRefs,
  }
}
