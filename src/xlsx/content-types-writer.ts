import { IMAGE_MIME } from "../_media"
import { xmlDocument, xmlSelfClose } from "../xml/writer"
import { METADATA_CONTENT_TYPE, METADATA_PART_PATH } from "./metadata"
import { FPB_CONTENT_TYPE, FPB_PART_PATH } from "./feature-property-bag"
import * as part from "./package-parts"

const NS_CONTENT_TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
const CT_RELS = "application/vnd.openxmlformats-package.relationships+xml"
const CT_XML = "application/xml"
const CT_WORKBOOK = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
const CT_WORKBOOK_MACRO = "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
const CT_VBA_PROJECT = "application/vnd.ms-office.vbaProject"
const CT_WORKSHEET = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
const CT_STYLES = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"
const CT_SHARED_STRINGS =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"
const CT_DRAWING = "application/vnd.openxmlformats-officedocument.drawing+xml"
const CT_CHART = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
const CT_COMMENTS = "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"
const CT_VML = "application/vnd.openxmlformats-officedocument.vmlDrawing"
const CT_TABLE = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"
const CT_THEME = "application/vnd.openxmlformats-officedocument.theme+xml"
const CT_THREADED_COMMENTS = "application/vnd.ms-excel.threadedcomments+xml"
const CT_PERSON = "application/vnd.ms-excel.person+xml"
const CT_EXTERNAL_LINK =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"
const CT_CELL_IMAGES = "application/vnd.openxmlformats-officedocument.drawing+xml"
const CT_PIVOT_TABLE = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"
const CT_PIVOT_CACHE_DEFINITION =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"
const CT_PIVOT_CACHE_RECORDS =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"
const CT_SLICER = "application/vnd.ms-excel.slicer+xml"
const CT_SLICER_CACHE = "application/vnd.ms-excel.slicerCache+xml"
const CT_TIMELINE = "application/vnd.ms-excel.timeline+xml"
const CT_TIMELINE_CACHE = "application/vnd.ms-excel.timelineCache+xml"
const CT_CHART_STYLE = "application/vnd.ms-office.chartstyle+xml"
const CT_CHART_COLORS = "application/vnd.ms-office.chartcolorstyle+xml"

const IMAGE_CONTENT_TYPES: Record<string, string> = { ...IMAGE_MIME, jpg: IMAGE_MIME.jpeg }

export interface ContentTypesOptions {
  sheetCount: number
  /** Tabs kept as the part they were opened from, by sheet number. */
  foreignSheets?: Map<number, { kind: string; path: string }>
  hasSharedStrings: boolean
  drawingIndices?: number[]
  chartIndices?: number[]
  imageExtensions?: Set<string>
  commentIndices?: number[]
  tableIndices?: number[]
  threadedCommentSheetIndices?: number[]
  hasTheme?: boolean
  printerSettings?: Set<string>
  hasPersons?: boolean
  externalLinkIndices?: number[]
  hasCellImages?: boolean
  pivotTableIndices?: number[]
  pivotCacheDefinitionIndices?: number[]
  pivotCacheRecordIndices?: number[]
  pivotCacheDefinitionPaths?: string[]
  pivotCacheRecordPaths?: string[]
  slicerIndices?: number[]
  slicerCacheIndices?: number[]
  timelineIndices?: number[]
  timelineCacheIndices?: number[]
  chartStyleIndices?: number[]
  chartColorsIndices?: number[]
  hasCoreProps?: boolean
  hasAppProps?: boolean
  hasCustomProps?: boolean
  hasMacros?: boolean
  hasFeaturePropertyBag?: boolean
  hasMetadata?: boolean
  extraDefaults?: [string, string][]
  extraOverrides?: [string, string][]
  rootLinks?: { type: string; path: string }[]
  workbookLinks?: { type: string; path: string }[]
}

export function writeContentTypes(
  sheetCountOrOptions: number | ContentTypesOptions,
  hasSharedStrings = false,
): string {
  const opts =
    typeof sheetCountOrOptions === "number"
      ? { sheetCount: sheetCountOrOptions, hasSharedStrings }
      : sheetCountOrOptions
  const children: string[] = []
  const declared = new Set<string>()
  function defaultType(Extension: string, ContentType: string) {
    declared.add(Extension.toLowerCase())
    children.push(xmlSelfClose("Default", { Extension, ContentType }))
  }
  function override(path: string, ContentType: string) {
    declared.add("/" + path.toLowerCase())
    children.push(xmlSelfClose("Override", { PartName: "/" + path, ContentType }))
  }
  function numbered(indices: number[] | undefined, path: (n: number) => string, type: string) {
    if (indices) for (const n of indices) override(path(n), type)
  }

  defaultType("rels", CT_RELS)
  defaultType("xml", CT_XML)
  if (opts.hasMacros) defaultType("bin", CT_VBA_PROJECT)
  if (opts.imageExtensions) {
    for (const ext of opts.imageExtensions) {
      const type = IMAGE_CONTENT_TYPES[ext]
      if (type) defaultType(ext, type)
    }
  }

  override(part.WORKBOOK, opts.hasMacros ? CT_WORKBOOK_MACRO : CT_WORKBOOK)
  for (let i = 1; i <= opts.sheetCount; i++)
    if (!opts.foreignSheets?.has(i)) override(part.worksheetPath(i), CT_WORKSHEET)
  override(part.STYLES, CT_STYLES)
  if (opts.hasTheme !== false) override(part.THEME, CT_THEME)
  for (const path of opts.printerSettings ?? [])
    override(path, "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings")
  if (opts.hasSharedStrings) override(part.STRINGS, CT_SHARED_STRINGS)
  numbered(opts.drawingIndices, part.drawingPath, CT_DRAWING)
  numbered(opts.chartIndices, part.chartPath, CT_CHART)
  if (opts.commentIndices?.length) defaultType("vml", CT_VML)
  numbered(opts.commentIndices, part.commentsPath, CT_COMMENTS)
  numbered(opts.tableIndices, part.tablePath, CT_TABLE)
  numbered(opts.threadedCommentSheetIndices, part.threadedPath, CT_THREADED_COMMENTS)
  if (opts.hasPersons) override(part.PERSONS, CT_PERSON)
  numbered(opts.externalLinkIndices, part.externalPath, CT_EXTERNAL_LINK)
  if (opts.hasCellImages) override(part.CELL_IMAGES, CT_CELL_IMAGES)
  numbered(opts.pivotTableIndices, part.pivotPath, CT_PIVOT_TABLE)
  numbered(opts.pivotCacheDefinitionIndices, part.definitionPath, CT_PIVOT_CACHE_DEFINITION)
  numbered(opts.pivotCacheRecordIndices, part.recordsPath, CT_PIVOT_CACHE_RECORDS)
  for (const path of opts.pivotCacheDefinitionPaths ?? []) override(path, CT_PIVOT_CACHE_DEFINITION)
  for (const path of opts.pivotCacheRecordPaths ?? []) override(path, CT_PIVOT_CACHE_RECORDS)
  numbered(opts.slicerIndices, (n) => `xl/slicers/slicer${n}.xml`, CT_SLICER)
  numbered(opts.slicerCacheIndices, part.slicerCachePath, CT_SLICER_CACHE)
  numbered(opts.timelineIndices, (n) => `xl/timelines/timeline${n}.xml`, CT_TIMELINE)
  numbered(opts.timelineCacheIndices, part.timelineCachePath, CT_TIMELINE_CACHE)
  numbered(opts.chartStyleIndices, (n) => `xl/charts/style${n}.xml`, CT_CHART_STYLE)
  numbered(opts.chartColorsIndices, (n) => `xl/charts/colors${n}.xml`, CT_CHART_COLORS)
  if (opts.hasMetadata) override(METADATA_PART_PATH, METADATA_CONTENT_TYPE)
  if (opts.hasFeaturePropertyBag) override(FPB_PART_PATH, FPB_CONTENT_TYPE)
  if (opts.hasCoreProps)
    override(part.CORE, "application/vnd.openxmlformats-package.core-properties+xml")
  if (opts.hasAppProps)
    override(part.APP, "application/vnd.openxmlformats-officedocument.extended-properties+xml")
  if (opts.hasCustomProps)
    override(part.CUSTOM, "application/vnd.openxmlformats-officedocument.custom-properties+xml")
  for (const [extension, type] of opts.extraDefaults ?? [])
    if (!declared.has(extension.toLowerCase())) defaultType(extension, type)
  for (const [path, type] of opts.extraOverrides ?? [])
    if (!declared.has("/" + path.toLowerCase())) override(path, type)
  return xmlDocument("Types", { xmlns: NS_CONTENT_TYPES }, children)
}
