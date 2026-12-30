import type { WriteOptions } from "../_types"
import { ZipWriter } from "../zip/writer"
import type { StylesCollector } from "./styles-writer"
import type { ReconcileCell } from "./row-resolution"
import type { WorkbookPreferences } from "./workbook-reader"
import type { PivotWriteResult } from "./pivot-writer"
import { writeContentTypes, type ContentTypesOptions } from "./content-types-writer"
import {
  writeRootRels,
  writeWorkbookXml,
  workbookLinks,
  type PivotCacheTarget,
} from "./workbook-writer"
import {
  createSharedStrings,
  encodeSharedStrings,
  writeWorksheetXml,
  type SharedStringsCollector,
} from "./worksheet-writer"
import { writeCoreProperties, writeAppProperties, writeCustomProperties } from "./doc-props-writer"
import { writeThemeXml } from "./theme-writer"
import { FPB_PART_PATH, writeFeaturePropertyBagXml } from "./feature-property-bag"
import { METADATA_PART_PATH, writeMetadataXml } from "./metadata"
import { buildNamedRanges } from "./derived-ranges"
import { encryptAgile } from "./crypto/agile"
import { addSheetParts, type SheetParts } from "./sheet-parts"
import { relsPathFor } from "./relationships"
import * as part from "./package-parts"
import { addXml } from "./package-parts"

export interface SavedWorkbook {
  views: Record<string, string>[]
  properties?: WorkbookPreferences
  hasMacros?: boolean
  keepCustom?: boolean
  firstImage?: number
  reconcile: ReconcileCell
  sheetView: (index: number) => Parameters<typeof writeWorksheetXml>[8]
}

export interface XlsxPackage {
  options: WriteOptions
  saved?: SavedWorkbook
  styles: StylesCollector
  strings: SharedStringsCollector
  sheets: SheetParts[]
  types: ContentTypesOptions
  caches: PivotCacheTarget[]
  pivots: PivotWriteResult[]
  zip: ZipWriter
}

export function preparePackage(
  options: WriteOptions,
  styles: StylesCollector,
  saved?: SavedWorkbook,
): XlsxPackage {
  const strings = createSharedStrings()
  let nextTable = 1
  let nextPivot = 1
  const sheets: SheetParts[] = options.sheets.map((sheet, i) => {
    const result = writeWorksheetXml(
      sheet,
      styles,
      strings,
      options.dateSystem,
      nextTable,
      options.stringMode === "inline",
      nextPivot,
      saved?.reconcile,
      saved?.sheetView(i),
      !saved,
    )
    nextTable += result.tables.length
    nextPivot += result.pivotTables.length
    return { sheet, number: i + 1, result, charts: sheet.charts }
  })
  const types: ContentTypesOptions = {
    sheetCount: sheets.length,
    hasSharedStrings: strings.count() > 0,
    hasCoreProps: true,
    hasAppProps: true,
    hasMacros: saved ? saved.hasMacros : !!options.vbaProject?.length,
    hasFeaturePropertyBag: styles.hasCheckboxFeature(),
    hasMetadata: sheets.some((s) => s.result.hasDynamicArray),
  }
  return {
    options,
    saved,
    styles,
    strings,
    sheets,
    types,
    caches: [],
    pivots: [],
    zip: new ZipWriter(),
  }
}

function addWorkbookParts({
  options,
  saved,
  types,
  caches,
  styles,
  strings,
  zip,
}: XlsxPackage): void {
  const { sheets, properties, dateSystem, activeSheet, workbookProtection, vbaProject } = options
  const custom = saved?.keepCustom ? null : writeCustomProperties(properties)
  types.hasCustomProps = !!saved?.keepCustom || custom !== null
  addXml(zip, "[Content_Types].xml", writeContentTypes(types))
  addXml(zip, "_rels/.rels", writeRootRels(types))
  addXml(zip, part.CORE, writeCoreProperties(properties))
  addXml(zip, part.APP, writeAppProperties(properties))
  if (custom) addXml(zip, part.CUSTOM, custom)

  const links = workbookLinks(types, caches, !saved)
  const names = buildNamedRanges(sheets, options.namedRanges)
  addXml(
    zip,
    part.WORKBOOK,
    writeWorkbookXml(
      sheets,
      names,
      dateSystem,
      activeSheet,
      workbookProtection,
      links.external,
      links.pivots,
      links.slicers,
      links.timelines,
      saved,
    ),
  )
  addXml(zip, relsPathFor(part.WORKBOOK), links.xml)
  addXml(zip, part.STYLES, styles.toXml())

  if (!saved) addXml(zip, part.THEME, writeThemeXml())
  if (!saved && types.hasSharedStrings) zip.add(part.STRINGS, encodeSharedStrings(strings))
  if (types.hasMetadata) addXml(zip, METADATA_PART_PATH, writeMetadataXml())
  if (types.hasFeaturePropertyBag) addXml(zip, FPB_PART_PATH, writeFeaturePropertyBagXml())
  if (saved && types.hasSharedStrings) zip.add(part.STRINGS, encodeSharedStrings(strings))
  if (vbaProject?.length) zip.add(part.MACROS, vbaProject)
}

function addPivot(zip: ZipWriter, pivot: PivotWriteResult, n: number): void {
  const definition = part.definitionPath(n)
  const table = part.pivotPath(n)
  addXml(zip, definition, pivot.cacheDefinitionXml)
  addXml(zip, relsPathFor(definition), pivot.cacheDefinitionRels)
  addXml(zip, part.recordsPath(n), pivot.cacheRecordsXml)
  addXml(zip, table, pivot.pivotTableXml)
  addXml(zip, relsPathFor(table), pivot.pivotTableRels)
}

export function writePackage(pkg: XlsxPackage): Promise<Uint8Array> {
  addWorkbookParts(pkg)
  for (const sheet of pkg.sheets) addSheetParts(pkg.zip, sheet)
  pkg.pivots.forEach((pivot, i) => addPivot(pkg.zip, pivot, i + 1))
  const enc = pkg.options.encryption
  const output = pkg.zip.build()
  return enc?.password
    ? output.then((bytes) => encryptAgile(bytes, enc.password, { spinCount: enc.spinCount }))
    : output
}
