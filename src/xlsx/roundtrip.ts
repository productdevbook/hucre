// ── XLSX Round-Trip Preservation ─────────────────────────────────────
// Read an XLSX file, modify cells, write it back without losing charts,
// images, macros, shapes, or other features that hucre doesn't natively
// understand.

import type {
  Cell,
  CellType,
  CellValue,
  Sheet,
  Workbook,
  ReadOptions,
  WriteSheet,
  Chart,
  SheetChart,
} from "../_types"
import { restoreSheetViews, viewAttributes, type SavedSheetViews } from "./view-state"
import { readWorkbookParts } from "./reader"
import { openWorkbook, type WorkbookPreferences } from "./workbook-reader"
import { ZipWriter } from "../zip/writer"
import { writeContentTypes } from "./content-types-writer"
import type { ContentTypesOptions } from "./content-types-writer"
import {
  writeRootRels,
  writeWorkbookXml,
  writeWorkbookRels,
  type PivotCacheRef,
  type PivotCacheRel,
} from "./workbook-writer"
import {
  dirname,
  matchesRelType,
  findRIdAttr,
  parseRelationships,
  resolvePath,
} from "./relationships"
import { parseSax } from "../xml/parser"
import { createStylesCollector } from "./styles-writer"
import { parseStyles } from "./styles"
import { BUILTIN_NUM_FMTS, BUILTIN_NUM_FMT_IDS } from "./builtin-num-fmts"
import { EXCEL_ERRORS } from "./worksheet-codes"
import { createSharedStrings, writeSharedStringsXml, writeWorksheetXml } from "./worksheet-writer"
import {
  FEATURE_PROPERTY_BAG_PART_PATH,
  FPB_PART_PATH,
  writeFeaturePropertyBagXml,
} from "./feature-property-bag"
import { METADATA_PART_PATH, writeMetadataXml } from "./metadata"
import type { ResolvedCell } from "./row-resolution"
import type { WorksheetResult } from "./worksheet-writer"
import { writeDrawing } from "./drawing-writer"
import type { DrawingResult } from "./drawing-writer"
import { writeChart } from "./chart-writer"
import { cloneChart } from "./chart-clone"
import { isOle2Container } from "../_input"
import { EncryptedFileError, InvalidArgumentError } from "../errors"
import { decryptAgile, encryptAgile } from "./crypto/agile"
import { assignBackgroundImagePaths } from "./background-image"
import { writeComments } from "./comments-writer"
import { openedValues, recordOpenedValues, rowValueAt, sameValue } from "../_opened-values"
import type { CommentsResult } from "./comments-writer"
import { writeTable } from "./table-writer"
import { buildNamedRanges, computeTableRange } from "./derived-ranges"
import { xmlDocument, xmlSelfClose } from "../xml/writer"
import { writeCoreProperties, writeAppProperties } from "./doc-props-writer"

// ── Types ────────────────────────────────────────────────────────────

/**
 * Everything `saveXlsx` needs from the original file in order to re-emit
 * the parts this library does not model. Deliberately **not** part of the
 * public surface: it is reachable only through the opaque
 * {@link ROUNDTRIP_STATE} key, so the preservation strategy can change
 * without a breaking release.
 *
 * @internal
 */
export interface RoundtripState {
  workbookViews: Record<string, string>[]
  workbookPr?: WorkbookPreferences
  sheetViews: WeakMap<Sheet, SavedSheetViews>
  originalSheetIndexes: WeakMap<Sheet, number>
  originalActiveSheet: number
  /** Raw ZIP entries from the original file (for preservation) */
  rawEntries: Map<string, Uint8Array>
  /** Paths of parts that were modified and need regeneration */
  modifiedParts: Set<string>
  /** Original content types XML */
  contentTypes: string
  /** Original root rels XML */
  rootRels: string
}

/**
 * Opaque key under which {@link openXlsx} stashes the preservation state on
 * the workbook it returns. A symbol, and defined non-enumerably, so the
 * state never shows up in `Object.keys`, `JSON.stringify`, or a spread —
 * consumers cannot accidentally grow a dependency on its shape.
 *
 * @internal
 */
export const ROUNDTRIP_STATE: unique symbol = Symbol("hucre.xlsx.roundtripState")

export interface RoundtripWorkbook extends Workbook {
  /**
   * Whether the workbook contains VBA macros (xl/vbaProject.bin).
   * When true, saveXlsx uses XLSM content types
   * (`application/vnd.ms-excel.sheet.macroEnabled.12`).
   * The output should be saved with an `.xlsm` extension.
   */
  hasMacros?: boolean
  /**
   * Internal preservation state. Opaque by design — read or write it and
   * your code breaks on the next patch release.
   *
   * @internal
   */
  readonly [ROUNDTRIP_STATE]: RoundtripState
}

/**
 * Read the preservation state off a workbook produced by {@link openXlsx}.
 *
 * @internal
 */
function roundtripState(workbook: RoundtripWorkbook): RoundtripState {
  const state = workbook[ROUNDTRIP_STATE]
  if (!state) {
    throw new InvalidArgumentError(
      "saveXlsx expects a workbook returned by openXlsx — this one carries no round-trip state. Use writeXlsx to write a plain Workbook.",
    )
  }
  return state
}

// ── Constants ────────────────────────────────────────────────────────

const encoder = /* @__PURE__ */ new TextEncoder()

const NS_RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships"
const REL_HYPERLINK =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
const REL_DRAWING = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"
const REL_COMMENTS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
const REL_VML_DRAWING =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing"
const REL_TABLE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table"
const REL_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
const REL_SLICER = "http://schemas.microsoft.com/office/2007/relationships/slicer"
const REL_TIMELINE = "http://schemas.microsoft.com/office/2011/relationships/timeline"
const REL_THREADED_COMMENT =
  "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment"
const REL_PIVOT_TABLE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable"

/**
 * Parts that hucre regenerates from parsed data.
 * Matched case-insensitively with normalized paths.
 */
const REGENERATED_PREFIXES = [
  "xl/workbook.xml",
  "xl/worksheets/",
  "xl/sharedstrings.xml",
  "xl/styles.xml",
  "[content_types].xml",
  "_rels/.rels",
  "xl/_rels/workbook.xml.rels",
  "docprops/core.xml",
  "docprops/app.xml",
]

/**
 * Additional parts regenerated per-sheet (drawings, comments, tables).
 * These are regenerated when a sheet has images/comments/tables.
 */
const REGENERATED_SHEET_PREFIXES = [
  "xl/drawings/drawing",
  "xl/drawings/_rels/drawing",
  "xl/drawings/vmldrawing",
  "xl/comments",
  "xl/tables/table",
  "xl/media/image",
  "xl/worksheets/_rels/sheet",
]

// ── openXlsx ─────────────────────────────────────────────────────────

/**
 * Read an XLSX file and return a Workbook with preserved raw data
 * for round-trip writing.
 *
 * Styles are read unless `readStyles: false` is passed: `saveXlsx`
 * rebuilds `xl/styles.xml` from the cells, so a style that was not read
 * is lost on save, number and date formats included (#600).
 */
export async function openXlsx(
  input: Uint8Array | ArrayBuffer,
  options?: ReadOptions,
): Promise<RoundtripWorkbook> {
  let data = input instanceof Uint8Array ? input : new Uint8Array(input)

  // Decrypt password-protected workbooks up front so both the parse and
  // the raw-entry capture below see the plaintext OOXML ZIP.
  if (isOle2Container(data)) {
    if (options?.password) {
      data = await decryptAgile(data, options.password, options.maxSpinCount)
    } else {
      throw new EncryptedFileError("xlsx")
    }
  }

  const parts = await openWorkbook(data, options)
  const consumed = new Set<string>()
  const sheetViews = new WeakMap<Sheet, SavedSheetViews>()
  const workbook = await readWorkbookParts(
    parts,
    { ...options, readStyles: options?.readStyles ?? true },
    consumed,
    sheetViews,
  )
  const strings = parts.workbookRels.find((rel) => matchesRelType(rel.type, "sharedStrings"))
  if (strings) consumed.add(resolvePath(parts.workbookDir, strings.target))

  // Save rebuilds worksheet data and the shared string table. Retain the
  // original relationships and opaque parts. Keep validating unselected
  // entries, and preserve nonstandard paths that save may copy verbatim.
  const rawEntries = new Map<string, Uint8Array>()
  for (const path of parts.zip.entries()) {
    if (path.endsWith("/")) continue
    if (consumed.has(path) && /^xl\/(?:worksheets\/sheet\d+|sharedStrings)\.xml$/i.test(path))
      continue
    rawEntries.set(path, await parts.zip.extract(path))
  }
  const decoder = new TextDecoder()
  const contentTypes = decoder.decode(rawEntries.get("[Content_Types].xml"))
  const rootRels = decoder.decode(rawEntries.get("_rels/.rels"))

  // 4. Detect VBA macros
  const hasMacros = rawEntries.has("xl/vbaProject.bin")

  // 5. Build RoundtripWorkbook. The preservation state is attached under a
  //    non-enumerable symbol so it survives `saveXlsx` without becoming a
  //    frozen part of the public shape.
  const rtWorkbook = { ...workbook, hasMacros } as RoundtripWorkbook

  const state: RoundtripState = {
    workbookViews: parts.workbookViews.map(viewAttributes),
    workbookPr: parts.workbookPr,
    sheetViews,
    originalSheetIndexes: new WeakMap(workbook.sheets.map((sheet, i) => [sheet, i])),
    originalActiveSheet: workbook.activeSheet ?? 0,
    rawEntries,
    modifiedParts: new Set<string>(),
    contentTypes,
    rootRels,
  }
  recordOpened(workbook.sheets)
  Object.defineProperty(rtWorkbook, ROUNDTRIP_STATE, {
    value: state,
    enumerable: false,
    writable: false,
    configurable: false,
  })

  return rtWorkbook
}

/**
 * The built-in ids the opened file's cell formats used, keyed by the code
 * the reader resolves them to. The reader turns id 14 into "m/d/yyyy"; writing
 * that back as a custom format would pin a locale-dependent date to
 * month-first. A code the file also declares as a custom `<numFmt>` is left
 * out, since it cannot be told from the built-in one.
 */
function builtinNumFmtIdsOf(stylesXml: Uint8Array | undefined): Map<string, number> {
  const ids = new Map<string, number>()
  if (!stylesXml) return ids
  const parsed = parseStyles(new TextDecoder().decode(stylesXml))
  const custom = new Set(parsed.numFmts.values())
  for (const xf of parsed.cellXfs) {
    if (parsed.numFmts.has(xf.numFmtId)) continue
    const code = BUILTIN_NUM_FMTS[xf.numFmtId]
    if (code !== undefined && !custom.has(code) && BUILTIN_NUM_FMT_IDS.get(code) === xf.numFmtId) {
      ids.set(code, xf.numFmtId)
    }
  }
  return ids
}

// Window zero's activeTab comes from the model; the other tab indexes follow their sheets.
function remapWindowTabs(
  views: Record<string, string>[],
  sheets: Sheet[],
  originalIndexes: WeakMap<Sheet, number>,
): Record<string, string>[] {
  const current = new Map(sheets.map((sheet, i) => [originalIndexes.get(sheet), i]))
  return views.map((view, window) => {
    const result = { ...view }
    for (const name of window ? ["firstSheet", "activeTab"] : ["firstSheet"]) {
      const index = Number(view[name] ?? 0)
      const next = current.get(index) ?? Math.max(0, Math.min(index, sheets.length - 1))
      if (view[name] !== undefined || (name === "activeTab" && next)) result[name] = String(next)
    }
    return result
  })
}

function recordOpened(sheets: Sheet[]): void {
  for (const sheet of sheets) {
    if (!sheet.cells) continue
    for (const [key, cell] of sheet.cells) recordOpenedValues(cell, rowValueAt(sheet.rows, key))
  }
}

function cellTypeOf(value: CellValue): CellType {
  if (value === null) return "empty"
  if (value instanceof Date) return "date"
  if (typeof value === "string") return EXCEL_ERRORS.has(value) ? "error" : "string"
  return typeof value === "number" ? "number" : "boolean"
}

/**
 * A styled cell has a `cells` entry carrying a copy of its value, and the
 * writer lets `cells` win over `rows`. So an edit made through `rows` —
 * the README's `rows[0][0] = "Updated!"` — was written over by that copy.
 * An entry `openXlsx` read, or a copy of one, takes its row value when
 * the row value changed and the entry's did not; when both changed, or
 * the entry was built by the caller, the entry wins as it always has. A
 * formula cell is left alone: its row value is the cached result, not
 * something to replace the formula with.
 */
function reconcileOpenedCell(
  cell: Partial<Cell>,
  row: CellValue | undefined,
  target: ResolvedCell,
): void {
  if (cell.formula !== undefined && !cell.richText?.length) return
  if (!cell.richText?.length && (row === undefined || sameValue(row, cell.value))) return
  // WriteSheet also accepts partial overrides. Only cells recorded at open
  // have a snapshot, and those are complete Cell objects.
  const at = openedValues(cell as Cell)
  if (!at) return
  const edited = !sameValue(cell.value, at[1])
  const useRow =
    cell.formula === undefined && !edited && row !== undefined && !sameValue(row, at[0])

  // Mutate only this row's temporary resolved cell. A single edit used to
  // copy the entire cells map, and explicit clears copied the row grid.
  if (edited && cell.value === null) target.value = null
  if (cell.richText?.length) {
    if (!edited && !useRow && cell.formula === undefined) return
    if (cell.richText.map((run) => run.text).join("") !== at[1]) return
    target.richText = undefined
  }
  if (useRow) {
    target.value = row
    target.type = cellTypeOf(row)
  }
}

// ── saveXlsx ─────────────────────────────────────────────────────────

/**
 * Write a RoundtripWorkbook back to XLSX, preserving unmodified parts.
 * Pass `{ encryption: { password } }` to emit a password-protected
 * (ECMA-376 Agile) workbook.
 */
export async function saveXlsx(
  workbook: RoundtripWorkbook,
  saveOptions?: { encryption?: { password: string; spinCount?: number } },
): Promise<Uint8Array> {
  const { sheets, properties, namedRanges, dateSystem, defaultFont, activeSheet } = workbook
  const {
    rawEntries,
    workbookViews,
    workbookPr,
    sheetViews,
    originalSheetIndexes,
    originalActiveSheet,
  } = roundtripState(workbook)

  // Convert Sheet[] to WriteSheet[] for the writer infrastructure
  const writeSheets: WriteSheet[] = sheets.map((sheet) => ({
    name: sheet.name,
    columns: sheet.columns,
    columnRanges: sheet.columnRanges,
    defaultColWidth: sheet.defaultColWidth,
    defaultRowHeight: sheet.defaultRowHeight,
    rows: sheet.rows,
    cells: sheet.cells,
    merges: sheet.merges,
    dataValidations: sheet.dataValidations,
    conditionalRules: sheet.conditionalRules,
    autoFilter: sheet.autoFilter,
    freezePane: sheet.freezePane,
    images: sheet.images,
    protection: sheet.protection,
    pageSetup: sheet.pageSetup,
    headerFooter: sheet.headerFooter,
    view: sheet.view,
    hidden: sheet.hidden,
    veryHidden: sheet.veryHidden,
    tables: sheet.tables,
    rowDefs: sheet.rowDefs,
    // Everything below is read by the reader and understood by the
    // writer, and was simply missing from this map — so opening a
    // workbook and saving it back destroyed it. See #359.
    splitPane: sheet.splitPane,
    rowBreaks: sheet.rowBreaks,
    colBreaks: sheet.colBreaks,
    outlineProperties: sheet.outlineProperties,
    sparklines: sheet.sparklines,
    textBoxes: sheet.textBoxes,
    backgroundImage: sheet.backgroundImage,
    // `threadedComments`, `pivotTables`, `charts` and `a11y` are absent on
    // purpose: the writer cannot author them, so they survive this path by
    // raw-part preservation instead. `WriteSheet` no longer declares a
    // `threadedComments` field at all, which is what stops someone adding
    // a line here and assuming it does something — see #404.
  }))

  // Create shared collectors
  const styles = createStylesCollector(defaultFont, {
    builtinNumFmtIds: builtinNumFmtIdsOf(rawEntries.get("xl/styles.xml")),
  })
  const sharedStrings = createSharedStrings()

  // Pre-compute global table start indices per sheet
  let globalTableCounter = 1
  const sheetTableStartIndices: Array<number | undefined> = []
  for (const sheet of writeSheets) {
    if (sheet.tables && sheet.tables.length > 0) {
      sheetTableStartIndices.push(globalTableCounter)
      globalTableCounter += sheet.tables.length
    } else {
      sheetTableStartIndices.push(undefined)
    }
  }

  // Generate worksheet XMLs (also populates styles and shared strings)
  const worksheetResults: WorksheetResult[] = []
  for (let i = 0; i < writeSheets.length; i++) {
    const sheet = writeSheets[i]
    const saved = sheetViews.get(sheets[i])
    const result = writeWorksheetXml(
      sheet,
      styles,
      sharedStrings,
      dateSystem,
      sheetTableStartIndices[i],
      undefined,
      undefined,
      reconcileOpenedCell,
      {
        baseColWidth: saved?.baseColWidth,
        restoreViews: restoreSheetViews(
          sheets[i],
          saved,
          (activeSheet ?? 0) === originalActiveSheet ? undefined : i === (activeSheet ?? 0),
        ),
      },
    )
    worksheetResults.push(result)
  }

  const hasSharedStrings = sharedStrings.count() > 0
  // Any cell written with `cm` needs xl/metadata.xml alongside it. When
  // the opened package already carried one we drop those bytes and emit
  // ours instead: the indexes on the cells are ours (always 1), so the
  // records they resolve against have to be too — and two entries for
  // the same path would be a corrupt archive. See #423.
  const hasMetadata = worksheetResults.some((r) => r.hasDynamicArray)

  // Generate drawing data for sheets that have images
  const drawingResults: Array<DrawingResult | null> = []
  const drawingIndices: number[] = []
  const imageExtensions = new Set<string>()
  // Where each sheet's images started in the global media numbering. The
  // chart pass below rebuilds some of these drawings and has to hand
  // `writeDrawing` the same start index, or the second pass would number
  // the media parts differently from the ones actually written. See #465.
  const imageStartIndices: number[] = []
  let globalImageIndex = 1

  for (let i = 0; i < writeSheets.length; i++) {
    const sheet = writeSheets[i]
    const images = sheet.images ?? []
    const hasTextBoxes = sheet.textBoxes !== undefined && sheet.textBoxes.length > 0
    imageStartIndices.push(globalImageIndex)
    // A drawing part hosts images *and* text boxes. Gating on images
    // alone meant a text-box-only sheet produced no drawing, and a sheet
    // with both produced one that silently dropped the text boxes —
    // writer.ts has always handled both. See #359.
    if (images.length > 0 || hasTextBoxes) {
      const result = writeDrawing(images, globalImageIndex, sheet.textBoxes)
      drawingResults.push(result)
      drawingIndices.push(i + 1)
      for (const img of result.images) {
        const ext = img.path.split(".").pop()
        if (ext) imageExtensions.add(ext)
      }
      globalImageIndex += images.length
    } else {
      drawingResults.push(null)
    }
  }

  // Background images live in xl/media alongside drawing images, so the
  // index has to come from the same counter — numbering them
  // independently would collide. Shared with writer.ts rather than
  // mirrored: two copies is how both ended up hard-coding .png for every
  // image, whatever it was. See #367, #427.
  const { paths: backgroundImagePaths, nextIndex: afterBackgrounds } = assignBackgroundImagePaths(
    writeSheets,
    globalImageIndex,
    imageExtensions,
  )
  globalImageIndex = afterBackgrounds

  // Generate comments data for sheets that have comments
  const commentsResults: Array<CommentsResult | null> = []
  const commentIndices: number[] = []

  for (let i = 0; i < writeSheets.length; i++) {
    const sheet = writeSheets[i]
    if (sheet.cells) {
      const result = writeComments(sheet.cells, i)
      if (result) {
        commentsResults.push(result)
        commentIndices.push(i + 1)
      } else {
        commentsResults.push(null)
      }
    } else {
      commentsResults.push(null)
    }
  }

  // Collect all table indices for content types
  const allTableIndices: number[] = []
  for (const result of worksheetResults) {
    for (const t of result.tables) {
      allTableIndices.push(t.globalTableIndex)
    }
  }

  // Build the set of paths we will regenerate
  const regeneratedPaths = new Set<string>()

  // Core parts always regenerated
  regeneratedPaths.add("[Content_Types].xml")
  regeneratedPaths.add("_rels/.rels")
  regeneratedPaths.add("xl/workbook.xml")
  regeneratedPaths.add("xl/_rels/workbook.xml.rels")
  regeneratedPaths.add("xl/styles.xml")
  regeneratedPaths.add("docProps/core.xml")
  regeneratedPaths.add("docProps/app.xml")
  if (hasSharedStrings) {
    regeneratedPaths.add("xl/sharedStrings.xml")
  }

  // Per-sheet parts
  for (let i = 0; i < worksheetResults.length; i++) {
    const idx = i + 1
    regeneratedPaths.add(`xl/worksheets/sheet${idx}.xml`)
    regeneratedPaths.add(`xl/worksheets/_rels/sheet${idx}.xml.rels`)

    const drawing = drawingResults[i]
    if (drawing) {
      regeneratedPaths.add(`xl/drawings/drawing${idx}.xml`)
      regeneratedPaths.add(`xl/drawings/_rels/drawing${idx}.xml.rels`)
      for (const img of drawing.images) {
        regeneratedPaths.add(img.path)
      }
    }

    const comments = commentsResults[i]
    if (comments) {
      regeneratedPaths.add(`xl/comments${idx}.xml`)
      regeneratedPaths.add(`xl/drawings/vmlDrawing${idx}.vml`)
    }

    const wsResult = worksheetResults[i]
    for (const tableEntry of wsResult.tables) {
      regeneratedPaths.add(`xl/tables/table${tableEntry.globalTableIndex}.xml`)
    }
  }

  // Detect Excel 365 threaded comments + persons surviving in raw entries.
  // Threaded comments live at xl/threadedComments/threadedCommentN.xml where
  // N matches the worksheet's 1-based index, so we just probe each sheet.
  const threadedCommentSheetIndices: number[] = []
  for (let i = 0; i < worksheetResults.length; i++) {
    const probe = `xl/threadedComments/threadedComment${i + 1}.xml`
    if (rawEntries.has(probe)) threadedCommentSheetIndices.push(i + 1)
  }
  const hasPersons = rawEntries.has("xl/persons/person.xml")

  // Collect external link parts that survived in the raw entries.
  // Roundtrip preserves the externalLinkN.xml bodies and their _rels;
  // the workbook.xml + workbook.xml.rels are regenerated and need to
  // re-declare each link so Excel keeps the references.
  const externalLinkIndices: number[] = []
  for (const path of rawEntries.keys()) {
    const m = path.match(/^xl\/externalLinks\/externalLink(\d+)\.xml$/i)
    if (m) externalLinkIndices.push(parseInt(m[1], 10))
  }
  externalLinkIndices.sort((a, b) => a - b)

  // Collect pivot cache definitions, pivot cache records, and per-sheet
  // pivot tables that survived in raw entries. Each survives as a body
  // file, but the references that wire them into the workbook get
  // regenerated from scratch — so we must declare them here.
  const pivotCacheDefinitionIndices: number[] = []
  const pivotCacheRecordIndices: number[] = []
  const pivotTableIndices: number[] = []
  // Collect slicer cache parts (xl/slicerCaches/slicerCacheN.xml) and
  // timeline cache parts (xl/timelineCaches/timelineCacheN.xml). These
  // live in the workbook rels and must be re-declared so Excel keeps
  // them; workbook.xml also gains an extLst pointing at them.
  const slicerCacheIndices: number[] = []
  const timelineCacheIndices: number[] = []
  // Per-sheet slicer / timeline parts. Indices are global across the
  // workbook (xl/slicers/slicer3.xml may belong to sheet2, etc.).
  const slicerIndices: number[] = []
  const timelineIndices: number[] = []
  for (const path of rawEntries.keys()) {
    let m = path.match(/^xl\/pivotCache\/pivotCacheDefinition(\d+)\.xml$/i)
    if (m) {
      pivotCacheDefinitionIndices.push(parseInt(m[1], 10))
      continue
    }
    m = path.match(/^xl\/pivotCache\/pivotCacheRecords(\d+)\.xml$/i)
    if (m) {
      pivotCacheRecordIndices.push(parseInt(m[1], 10))
      continue
    }
    m = path.match(/^xl\/pivotTables\/pivotTable(\d+)\.xml$/i)
    if (m) {
      pivotTableIndices.push(parseInt(m[1], 10))
      continue
    }
    m = path.match(/^xl\/slicerCaches\/slicerCache(\d+)\.xml$/i)
    if (m) {
      slicerCacheIndices.push(parseInt(m[1], 10))
      continue
    }
    m = path.match(/^xl\/timelineCaches\/timelineCache(\d+)\.xml$/i)
    if (m) {
      timelineCacheIndices.push(parseInt(m[1], 10))
      continue
    }
    m = path.match(/^xl\/slicers\/slicer(\d+)\.xml$/i)
    if (m) {
      slicerIndices.push(parseInt(m[1], 10))
      continue
    }
    m = path.match(/^xl\/timelines\/timeline(\d+)\.xml$/i)
    if (m) timelineIndices.push(parseInt(m[1], 10))
  }
  pivotCacheDefinitionIndices.sort((a, b) => a - b)
  pivotCacheRecordIndices.sort((a, b) => a - b)
  pivotTableIndices.sort((a, b) => a - b)
  slicerCacheIndices.sort((a, b) => a - b)
  timelineCacheIndices.sort((a, b) => a - b)
  slicerIndices.sort((a, b) => a - b)
  timelineIndices.sort((a, b) => a - b)

  // Detect WPS-style cell-images registry. The XML body and its rels
  // sit at xl/cellimages.xml and xl/_rels/cellimages.xml.rels — both
  // survive in the preserved raw entries, but the workbook.xml.rels is regenerated
  // and must re-declare the relationship so Excel/WPS still resolve
  // `=_xlfn.DISPIMG("<id>", 1)` formulas.
  //
  // The media each entry references usually lives under `xl/media/` —
  // those paths would normally be filtered out as "regenerated" because
  // sheet drawings re-emit them, so we collect the explicit paths here
  // and preserve them later.
  const hasCellImages = rawEntries.has("xl/cellimages.xml")
  const cellImageMediaPaths = collectCellImageMediaPaths(rawEntries)

  // rIds for external link relationships: assigned after all
  // sheet/styles/sharedStrings/theme/macros/featurePropertyBag/persons rIds.
  let nextWorkbookRelId = computeExternalLinkRelStart(
    writeSheets.length,
    hasSharedStrings,
    !!workbook.hasMacros,
    false, // featurePropertyBag — not yet roundtripped
    hasPersons,
    hasMetadata,
  )
  const externalLinkRels = externalLinkIndices.map((idx) => ({
    rId: `rId${nextWorkbookRelId++}`,
    target: `externalLinks/externalLink${idx}.xml`,
  }))
  // Reserve an rId for the WPS cell-images registry, when present, so it
  // sits between externalLinks and pivot caches in workbook.xml.rels.
  // The id is pre-assigned here (rather than computed inside
  // writeWorkbookRels) so the pre-assigned pivot / slicer / timeline
  // rIds further down can't collide with it.
  if (hasCellImages) nextWorkbookRelId++
  // rIds for pivot cache definition relationships. The same rIds also
  // flow into the workbook.xml `<pivotCaches>` block so cache references
  // stay sound.
  const originalPivotCaches = collectWorkbookPivotCaches(rawEntries)
  const pivotCacheRels: PivotCacheRel[] = originalPivotCaches.map((cache) => ({
    rId: `rId${nextWorkbookRelId++}`,
    target: cache.target,
  }))
  // Keep each cache ID paired with its original file. IDs can have gaps,
  // and declaration order can differ from filename order. Preserved pivot
  // tables and slicers still reference these IDs.
  const customPivotCacheDefinitionPaths: string[] = []
  const customPivotCacheRecordPaths: string[] = []
  for (const cache of originalPivotCaches) {
    if (!STANDARD_PIVOT_CACHE_DEFINITION.test(cache.path)) {
      customPivotCacheDefinitionPaths.push(cache.path)
    }
    for (const recordsPath of cache.recordsPaths) {
      if (!STANDARD_PIVOT_CACHE_RECORDS.test(recordsPath)) {
        customPivotCacheRecordPaths.push(recordsPath)
      }
    }
  }
  const pivotCacheRefs: PivotCacheRef[] = pivotCacheRels.map((rel, i) => ({
    cacheId: originalPivotCaches[i].cacheId,
    rId: rel.rId,
  }))
  const slicerCacheRels = slicerCacheIndices.map((idx) => ({
    rId: `rId${nextWorkbookRelId++}`,
    target: `slicerCaches/slicerCache${idx}.xml`,
  }))
  const timelineCacheRels = timelineCacheIndices.map((idx) => ({
    rId: `rId${nextWorkbookRelId++}`,
    target: `timelineCaches/timelineCache${idx}.xml`,
  }))

  // Per-sheet slicer / timeline relationships are recovered from each
  // sheet's original rels (xl/worksheets/_rels/sheetN.xml.rels) so the
  // regenerated rels can re-declare them. We only need the (sheetIndex
  // → list of {target}) mapping; rIds are reassigned per sheet below.
  const sheetSlicerTargets = collectSheetCacheTargets(rawEntries, sheets, "slicer")
  const sheetTimelineTargets = collectSheetCacheTargets(rawEntries, sheets, "timeline")

  // Map each pivot table to the sheet that hosts it. The mapping is
  // recovered by walking each sheet's original _rels file — that's
  // where Excel stored the pivotTable -> sheet wiring originally.
  const sheetPivotTableTargets = collectSheetPivotTableTargets(rawEntries, sheets)

  // ── Chart preservation ─────────────────────────────────────────
  // Detect chart parts that survived in the raw entries. We need to:
  //   1. declare Override entries in [Content_Types].xml so Excel
  //      treats the part as a known type rather than an orphan,
  //   2. force-preserve the original drawing XML (and its rels) for
  //      sheets where hucre is *not* regenerating the drawing —
  //      otherwise the drawing-level chart graphicFrame disappears
  //      and Excel drops the chart on next open.
  //
  // For sheets that hucre *does* regenerate (because the sheet has
  // hucre-managed images), the charts are re-authored from the model
  // into that same drawing by the model-chart pass below, anchors and
  // all — see #465. Preserving the original bodies here still matters
  // for every sheet hucre leaves alone.
  const chartIndices: number[] = []
  const chartStyleIndices: number[] = []
  const chartColorsIndices: number[] = []
  for (const path of rawEntries.keys()) {
    let m = path.match(/^xl\/charts\/chart(\d+)\.xml$/i)
    if (m) {
      chartIndices.push(parseInt(m[1], 10))
      continue
    }
    m = path.match(/^xl\/charts\/style(\d+)\.xml$/i)
    if (m) {
      chartStyleIndices.push(parseInt(m[1], 10))
      continue
    }
    m = path.match(/^xl\/charts\/colors(\d+)\.xml$/i)
    if (m) chartColorsIndices.push(parseInt(m[1], 10))
  }
  chartIndices.sort((a, b) => a - b)
  chartStyleIndices.sort((a, b) => a - b)
  chartColorsIndices.sort((a, b) => a - b)

  // Build the set of drawing paths to force-preserve. A drawing is
  // force-preserved when:
  //   • its XML references at least one chart, AND
  //   • hucre is not regenerating that exact drawing path (i.e. the
  //     drawing's number does not match a sheet that hucre is
  //     re-emitting drawings for).
  //
  // `preservedDrawingNumbers` mirrors the same set in numeric form so
  // `[Content_Types].xml` can declare an Override for each preserved
  // drawing (those wouldn't otherwise appear in `drawingIndices`).
  //
  // `sheetPreservedDrawingTargets[i]` is set to the rels-relative
  // target (e.g. `"../drawings/drawing3.xml"`) for sheet `i` when the
  // sheet's original rels pointed at a chart-only drawing. It tells
  // the per-sheet rels emitter to declare a drawing relationship and
  // the worksheet-body post-processor to inject `<drawing r:id="..."/>`.
  const preservedDrawingPaths = new Set<string>()
  const preservedDrawingNumbers: number[] = []
  const sheetPreservedDrawingTargets: Array<string | undefined> = sheets.map(() => undefined)
  if (chartIndices.length > 0) {
    const regeneratedDrawingNumbers = new Set<number>()
    for (let i = 0; i < drawingResults.length; i++) {
      if (drawingResults[i]) regeneratedDrawingNumbers.add(i + 1)
    }
    // First pass: discover which drawing files have chart references.
    const chartDrawingNumbers = new Set<number>()
    for (const [path, data] of rawEntries) {
      const m = path.match(/^xl\/drawings\/drawing(\d+)\.xml$/i)
      if (!m) continue
      const drawingNum = parseInt(m[1], 10)
      if (regeneratedDrawingNumbers.has(drawingNum)) continue
      if (!hasChartReference(data)) continue
      chartDrawingNumbers.add(drawingNum)
      preservedDrawingPaths.add(path.toLowerCase())
      preservedDrawingNumbers.push(drawingNum)
      const relsPath = `xl/drawings/_rels/drawing${drawingNum}.xml.rels`
      if (rawEntries.has(relsPath)) {
        preservedDrawingPaths.add(relsPath.toLowerCase())
      }
    }
    preservedDrawingNumbers.sort((a, b) => a - b)
    // Second pass: map each sheet to the drawing target it originally
    // pointed at (if any of those targets is a preserved chart drawing).
    if (chartDrawingNumbers.size > 0) {
      const decoder = new TextDecoder("utf-8")
      for (let i = 0; i < sheets.length; i++) {
        const expected = `xl/worksheets/_rels/sheet${i + 1}.xml.rels`
        let bytes: Uint8Array | undefined
        for (const [p, d] of rawEntries) {
          if (p.toLowerCase() === expected) {
            bytes = d
            break
          }
        }
        if (!bytes) continue
        const rels = parseRelationships(decoder.decode(bytes))
        for (const rel of rels) {
          if (!rel.type.endsWith("/relationships/drawing")) continue
          const drawingMatch = rel.target.match(/drawing(\d+)\.xml$/i)
          if (!drawingMatch) continue
          const drawingNum = parseInt(drawingMatch[1], 10)
          if (chartDrawingNumbers.has(drawingNum)) {
            sheetPreservedDrawingTargets[i] = rel.target
          }
          break
        }
      }
    }
  }

  // ── Model chart serialization (issue #136) ────────────────────────
  // Charts carried on a sheet's `charts` array as data (not preserved
  // raw parts) — e.g. a sheet brought in by copySheetToWorkbook, or
  // charts appended to a workbook after openXlsx — are serialized here
  // through the same drawing + chart pipeline the fresh writer uses.
  //
  // SAFETY: we never touch a drawing the roundtrip is *preserving* —
  // a preserved original chart drawing (`sheetPreservedDrawingTargets[i]`)
  // or any other original drawing relationship is left exactly alone, so
  // this can neither rewrite nor collide with foreign XML.
  //
  // A drawing hucre itself regenerated this run (`drawingResults[i]`, for
  // images and text boxes) is different: hucre owns every byte of it, so
  // the charts are folded into that same drawing rather than skipped.
  // Skipping was the old behaviour and it lost the chart outright — a
  // sheet with both an image and a chart came back with the image and no
  // chart at all, because the worksheet carries one `<drawing>` element
  // and the regenerated one had no graphicFrame in it. See #465.
  type ChartFileEntry = { globalIndex: number; xml: string; rels: string }
  interface ModelChartDrawing {
    drawing: DrawingResult
    drawingNumber: number
    charts: ChartFileEntry[]
  }
  const modelChartDrawings: Array<ModelChartDrawing | null> = sheets.map(() => null)
  /** Chart bodies folded into a sheet's regenerated *image* drawing (#465). */
  const imageDrawingCharts: Array<ChartFileEntry[]> = sheets.map(() => [])
  const newModelChartIndices: number[] = []
  {
    const sheetHasOriginalDrawingRel = (i: number): boolean => {
      const expected = `xl/worksheets/_rels/sheet${i + 1}.xml.rels`
      for (const [p, d] of rawEntries) {
        if (p.toLowerCase() !== expected) continue
        return parseRelationships(new TextDecoder("utf-8").decode(d)).some((r) =>
          r.type.endsWith("/relationships/drawing"),
        )
      }
      return false
    }

    // Allocate drawing / chart numbers past anything already used so the
    // new parts never collide with a preserved or regenerated drawing.
    const usedDrawingNumbers = new Set<number>(preservedDrawingNumbers)
    for (const path of rawEntries.keys()) {
      const m = path.match(/^xl\/drawings\/drawing(\d+)\.xml$/i)
      if (m) usedDrawingNumbers.add(parseInt(m[1], 10))
    }
    for (let i = 0; i < drawingResults.length; i++) {
      if (drawingResults[i]) usedDrawingNumbers.add(i + 1)
    }
    let nextDrawingNumber = (usedDrawingNumbers.size ? Math.max(...usedDrawingNumbers) : 0) + 1
    let nextChartNumber = (chartIndices.length ? chartIndices[chartIndices.length - 1] : 0) + 1

    for (let i = 0; i < sheets.length; i++) {
      const srcCharts = sheets[i].charts
      if (!srcCharts || srcCharts.length === 0) continue
      // Never touch a drawing we are preserving — see SAFETY note above.
      // A drawing hucre regenerated this run is ours to extend, and is
      // handled by the `ownsImageDrawing` branch below.
      const ownsImageDrawing = drawingResults[i] !== null
      if (!ownsImageDrawing) {
        if (sheetPreservedDrawingTargets[i] !== undefined) continue
        if (sheetHasOriginalDrawingRel(i)) continue
      }

      const writeCharts = toWriteCharts(srcCharts as Array<Chart | SheetChart>)
      if (writeCharts.length === 0) continue

      const charts: ChartFileEntry[] = []
      for (let c = 0; c < writeCharts.length; c++) {
        const written = writeChart(writeCharts[c], sheets[i].name)
        const g = nextChartNumber + c
        charts.push({ globalIndex: g, xml: written.chartXml, rels: written.chartRels })
        newModelChartIndices.push(g)
      }

      if (ownsImageDrawing) {
        // Rebuild the drawing hucre already produced for this sheet's
        // images and text boxes, this time with the graphicFrames in it.
        // Same drawing number (i + 1) and same media start index, so the
        // worksheet's existing `<drawing>` reference and every image part
        // this loop already accounted for stay exactly as they were.
        const sheet = writeSheets[i]
        drawingResults[i] = writeDrawing(
          sheet.images ?? [],
          imageStartIndices[i],
          sheet.textBoxes,
          writeCharts,
          nextChartNumber,
        )
        imageDrawingCharts[i] = charts
      } else {
        const drawingNumber = nextDrawingNumber++
        const drawing = writeDrawing([], globalImageIndex, undefined, writeCharts, nextChartNumber)
        modelChartDrawings[i] = { drawing, drawingNumber, charts }
        drawingIndices.push(drawingNumber)
        regeneratedPaths.add(`xl/drawings/drawing${drawingNumber}.xml`)
        regeneratedPaths.add(`xl/drawings/_rels/drawing${drawingNumber}.xml.rels`)
      }
      nextChartNumber += writeCharts.length

      for (const cf of charts) {
        regeneratedPaths.add(`xl/charts/chart${cf.globalIndex}.xml`)
        regeneratedPaths.add(`xl/charts/_rels/chart${cf.globalIndex}.xml.rels`)
      }
    }
  }

  // Known before the preservation walk because the worksheets were
  // serialized far above — the walk needs it to skip the opened package's
  // own copy of the part we are about to emit.
  const hasFeaturePropertyBag = styles.hasCheckboxFeature()

  // Build ZIP archive
  const zip = new ZipWriter()

  // 1. Add all preserved raw entries (parts we don't regenerate)
  for (const [path, data] of rawEntries) {
    // Remove calcChain.xml — it becomes stale when formulas change.
    // Excel rebuilds it automatically when opening the file.
    if (path.toLowerCase() === "xl/calcchain.xml") continue

    if (!regeneratedPaths.has(path)) {
      // Check if this path matches any regenerated prefix pattern (case-insensitive)
      const lowerPath = path.toLowerCase()
      let isRegenerated = false
      for (const prefix of REGENERATED_PREFIXES) {
        if (lowerPath === prefix || lowerPath.startsWith(prefix)) {
          isRegenerated = true
          break
        }
      }
      if (!isRegenerated) {
        for (const prefix of REGENERATED_SHEET_PREFIXES) {
          if (lowerPath.startsWith(prefix)) {
            isRegenerated = true
            break
          }
        }
      }
      // Cell-image media files would normally be swept up by the
      // `xl/media/image` prefix; force-preserve the ones cellimages.xml
      // actually references so the DISPIMG formulas keep resolving.
      if (isRegenerated && cellImageMediaPaths.has(lowerPath)) {
        isRegenerated = false
      }
      // The opened package's own metadata part is replaced, not kept,
      // whenever we emit ours — see `hasMetadata` above.
      if (!isRegenerated && hasMetadata && lowerPath === METADATA_PART_PATH) {
        isRegenerated = true
      }
      // Same for the feature property bag, which had no such rule: a
      // workbook opened with Excel 2024 checkboxes had its bag preserved
      // *and* re-emitted, so the saved package carried the part twice.
      // Excel treats a package with two parts of one name as damaged.
      // `ZipWriter` used to accept the duplicate silently, which is how
      // this survived — see #439 §AY.
      if (!isRegenerated && hasFeaturePropertyBag && lowerPath === FEATURE_PROPERTY_BAG_PART_PATH) {
        isRegenerated = true
      }
      // Drawings whose only contents are chart graphicFrames don't get
      // re-emitted by hucre's drawing writer; force-preserve them so
      // the chart references survive intact.
      if (isRegenerated && preservedDrawingPaths.has(lowerPath)) {
        isRegenerated = false
      }
      if (!isRegenerated) {
        // Preserve this entry as-is (don't compress, keep original bytes)
        zip.add(path, data, { compress: false })
      }
    }
  }

  // 2. Generate and add regenerated parts

  // [Content_Types].xml
  // `drawingIndices` covers the drawings hucre regenerated; we also
  // need to declare any drawings we force-preserved (chart-only) so
  // Excel doesn't see the preserved bytes as orphan.
  const allDrawingIndices = mergeSortedUnique(drawingIndices, preservedDrawingNumbers)
  const allChartIndices = mergeSortedUnique(chartIndices, newModelChartIndices)
  // Worksheets are already serialized by this point, so the collector
  // knows whether any cell asked for a checkbox xf. Previously hardcoded
  // false, which dropped Excel 2024 checkboxes on every round trip (#359).
  const ctOpts: ContentTypesOptions = {
    sheetCount: writeSheets.length,
    hasSharedStrings,
    drawingIndices: allDrawingIndices.length > 0 ? allDrawingIndices : undefined,
    imageExtensions: imageExtensions.size > 0 ? imageExtensions : undefined,
    commentIndices: commentIndices.length > 0 ? commentIndices : undefined,
    tableIndices: allTableIndices.length > 0 ? allTableIndices : undefined,
    threadedCommentSheetIndices:
      threadedCommentSheetIndices.length > 0 ? threadedCommentSheetIndices : undefined,
    hasPersons: hasPersons || undefined,
    externalLinkIndices: externalLinkIndices.length > 0 ? externalLinkIndices : undefined,
    hasCellImages: hasCellImages || undefined,
    pivotTableIndices: pivotTableIndices.length > 0 ? pivotTableIndices : undefined,
    pivotCacheDefinitionIndices:
      pivotCacheDefinitionIndices.length > 0 ? pivotCacheDefinitionIndices : undefined,
    pivotCacheRecordIndices:
      pivotCacheRecordIndices.length > 0 ? pivotCacheRecordIndices : undefined,
    pivotCacheDefinitionPaths:
      customPivotCacheDefinitionPaths.length > 0 ? customPivotCacheDefinitionPaths : undefined,
    pivotCacheRecordPaths:
      customPivotCacheRecordPaths.length > 0 ? customPivotCacheRecordPaths : undefined,
    slicerIndices: slicerIndices.length > 0 ? slicerIndices : undefined,
    slicerCacheIndices: slicerCacheIndices.length > 0 ? slicerCacheIndices : undefined,
    timelineIndices: timelineIndices.length > 0 ? timelineIndices : undefined,
    timelineCacheIndices: timelineCacheIndices.length > 0 ? timelineCacheIndices : undefined,
    chartIndices: allChartIndices.length > 0 ? allChartIndices : undefined,
    chartStyleIndices: chartStyleIndices.length > 0 ? chartStyleIndices : undefined,
    chartColorsIndices: chartColorsIndices.length > 0 ? chartColorsIndices : undefined,
    hasCoreProps: true,
    hasAppProps: true,
    hasMacros: workbook.hasMacros,
    hasFeaturePropertyBag,
    hasMetadata,
  }
  zip.add("[Content_Types].xml", encoder.encode(writeContentTypes(ctOpts)))

  // _rels/.rels
  zip.add("_rels/.rels", encoder.encode(writeRootRels({ hasCoreProps: true, hasAppProps: true })))

  // docProps
  zip.add("docProps/core.xml", encoder.encode(writeCoreProperties(properties)))
  zip.add("docProps/app.xml", encoder.encode(writeAppProperties(properties)))

  // xl/workbook.xml
  const allNamedRanges = buildNamedRanges(writeSheets, namedRanges)
  zip.add(
    "xl/workbook.xml",
    encoder.encode(
      writeWorkbookXml(
        writeSheets,
        allNamedRanges.length > 0 ? allNamedRanges : undefined,
        dateSystem,
        activeSheet,
        // The reader populates this; passing undefined here silently
        // unlocked every structurally-protected workbook that went
        // through open → save. See #359.
        workbook.workbookProtection,
        externalLinkRels.length > 0 ? externalLinkRels : undefined,
        pivotCacheRefs.length > 0 ? pivotCacheRefs : undefined,
        slicerCacheRels.length > 0 ? slicerCacheRels : undefined,
        timelineCacheRels.length > 0 ? timelineCacheRels : undefined,
        {
          views: remapWindowTabs(workbookViews, sheets, originalSheetIndexes),
          properties: workbookPr,
        },
      ),
    ),
  )

  // xl/_rels/workbook.xml.rels
  zip.add(
    "xl/_rels/workbook.xml.rels",
    encoder.encode(
      writeWorkbookRels(
        writeSheets.length,
        hasSharedStrings,
        workbook.hasMacros,
        hasFeaturePropertyBag,
        hasPersons,
        externalLinkRels.length > 0 ? externalLinkRels : undefined,
        pivotCacheRels.length > 0 ? pivotCacheRels : undefined,
        slicerCacheRels.length > 0 ? slicerCacheRels : undefined,
        timelineCacheRels.length > 0 ? timelineCacheRels : undefined,
        hasCellImages,
        hasMetadata,
      ),
    ),
  )

  // xl/styles.xml
  zip.add("xl/styles.xml", encoder.encode(styles.toXml()))

  // xl/metadata.xml — declared above, so the part has to exist. Any
  // copy the opened package carried was skipped during preservation.
  if (hasMetadata) {
    zip.add(METADATA_PART_PATH, encoder.encode(writeMetadataXml()))
  }

  // xl/featurePropertyBag/featurePropertyBag.xml — declared above, so
  // the part has to exist.
  if (hasFeaturePropertyBag) {
    zip.add(FPB_PART_PATH, encoder.encode(writeFeaturePropertyBagXml()))
  }

  // xl/sharedStrings.xml
  if (hasSharedStrings) {
    zip.add("xl/sharedStrings.xml", encoder.encode(writeSharedStringsXml(sharedStrings)))
  }

  // xl/worksheets/sheetN.xml + rels + drawings + comments + tables
  for (let i = 0; i < worksheetResults.length; i++) {
    const result = worksheetResults[i]
    const drawing = drawingResults[i]
    const comments = commentsResults[i]

    // Generate worksheet .rels if needed
    const hasHyperlinks = result.hyperlinkRelationships.length > 0
    const hasDrawing = drawing !== null && result.drawingRId !== null
    const hasComments = comments !== null && result.legacyDrawingRId !== null
    const hasTables = result.tables.length > 0
    const slicerTargets = sheetSlicerTargets[i] ?? []
    const timelineTargets = sheetTimelineTargets[i] ?? []
    const hasSlicers = slicerTargets.length > 0
    const hasTimelines = timelineTargets.length > 0
    const hasThreadedComments = threadedCommentSheetIndices.includes(i + 1)
    const sheetPivotTargets = sheetPivotTableTargets[i] ?? []
    const hasSheetPivotTables = sheetPivotTargets.length > 0
    // When the sheet's original drawing held charts and hucre is not
    // rebuilding the drawing for this sheet, we'll re-anchor the
    // preserved drawing into the regenerated worksheet body. The rId
    // is finalized below once we know how many other rels we emit.
    const preservedDrawingTarget = sheetPreservedDrawingTargets[i]
    const hasPreservedDrawing = preservedDrawingTarget !== undefined && !hasDrawing
    let preservedDrawingRId: string | undefined
    // Model charts serialized for this sheet (issue #136). Like the
    // preserved-drawing case, the regenerated worksheet body has no
    // `<drawing>` element, so we emit a drawing relationship and inject
    // the reference below.
    const modelDrawing = modelChartDrawings[i]
    const hasModelChartDrawing = modelDrawing !== null
    // The worksheet writer emits <picture r:id> whenever the sheet has a
    // background image; without the matching relationship and media part
    // that reference dangles, which Excel reports as corrupt. See #367.
    const hasPicture = result.pictureRId !== null && backgroundImagePaths[i] !== null
    let worksheetXml = result.xml

    if (
      hasHyperlinks ||
      hasDrawing ||
      hasComments ||
      hasTables ||
      hasSlicers ||
      hasTimelines ||
      hasThreadedComments ||
      hasSheetPivotTables ||
      hasPreservedDrawing ||
      hasModelChartDrawing ||
      hasPicture
    ) {
      const relElements: string[] = []
      // Track the highest existing rId so newly added slicer/timeline
      // relationships pick a number that doesn't collide with anything
      // the worksheet writer already assigned.
      let nextSheetRid = 1
      const bumpToAfter = (rId: string): void => {
        const m = rId.match(/(\d+)$/)
        if (m) {
          const n = parseInt(m[1], 10)
          if (n + 1 > nextSheetRid) nextSheetRid = n + 1
        }
      }

      for (const rel of result.hyperlinkRelationships) {
        relElements.push(
          xmlSelfClose("Relationship", {
            Id: rel.id,
            Type: REL_HYPERLINK,
            Target: rel.target,
            TargetMode: "External",
          }),
        )
        bumpToAfter(rel.id)
      }

      if (hasDrawing && result.drawingRId) {
        relElements.push(
          xmlSelfClose("Relationship", {
            Id: result.drawingRId,
            Type: REL_DRAWING,
            Target: `../drawings/drawing${i + 1}.xml`,
          }),
        )
        bumpToAfter(result.drawingRId)
      }

      if (hasComments && result.legacyDrawingRId && result.commentsRId) {
        relElements.push(
          xmlSelfClose("Relationship", {
            Id: result.legacyDrawingRId,
            Type: REL_VML_DRAWING,
            Target: `../drawings/vmlDrawing${i + 1}.vml`,
          }),
        )
        relElements.push(
          xmlSelfClose("Relationship", {
            Id: result.commentsRId,
            Type: REL_COMMENTS,
            Target: `../comments${i + 1}.xml`,
          }),
        )
        bumpToAfter(result.legacyDrawingRId)
        bumpToAfter(result.commentsRId)
      }

      for (const tableEntry of result.tables) {
        relElements.push(
          xmlSelfClose("Relationship", {
            Id: tableEntry.rId,
            Type: REL_TABLE,
            Target: `../tables/table${tableEntry.globalTableIndex}.xml`,
          }),
        )
        bumpToAfter(tableEntry.rId)
      }

      // Background image (picture) relationship. The worksheet writer has
      // already emitted <picture r:id> pointing at this rId. See #367.
      if (hasPicture && result.pictureRId && backgroundImagePaths[i]) {
        const bgMediaPath = backgroundImagePaths[i]!
        relElements.push(
          xmlSelfClose("Relationship", {
            Id: result.pictureRId,
            Type: REL_IMAGE,
            // "xl/media/imageN.<ext>" → "../media/imageN.<ext>"
            Target: `../${bgMediaPath.slice(3)}`,
          }),
        )
        bumpToAfter(result.pictureRId)
      }

      // Re-emit slicer relationships read from the original sheet rels.
      // The rIds shift to avoid collisions; they don't need to match the
      // original because hucre regenerates the worksheet body without
      // the `<x14:slicerList>` extension that referenced them.
      for (const target of slicerTargets) {
        relElements.push(
          xmlSelfClose("Relationship", {
            Id: `rId${nextSheetRid++}`,
            Type: REL_SLICER,
            Target: target,
          }),
        )
      }

      for (const target of timelineTargets) {
        relElements.push(
          xmlSelfClose("Relationship", {
            Id: `rId${nextSheetRid++}`,
            Type: REL_TIMELINE,
            Target: target,
          }),
        )
      }

      // Re-anchor the preserved chart-bearing drawing. The worksheet
      // body's regenerated form has no `<drawing>` element (hucre only
      // emits one when the sheet has hucre-managed images), so we
      // inject one immediately below pointing at the rId we just
      // assigned.
      if (hasPreservedDrawing && preservedDrawingTarget) {
        preservedDrawingRId = `rId${nextSheetRid++}`
        relElements.push(
          xmlSelfClose("Relationship", {
            Id: preservedDrawingRId,
            Type: REL_DRAWING,
            Target: preservedDrawingTarget,
          }),
        )
        worksheetXml = insertDrawingElement(worksheetXml, result, preservedDrawingRId)
      }

      // Wire up the model-chart drawing (issue #136): emit the drawing
      // relationship and splice `<drawing r:id="..."/>` into the body.
      if (hasModelChartDrawing && modelDrawing) {
        const modelDrawingRId = `rId${nextSheetRid++}`
        relElements.push(
          xmlSelfClose("Relationship", {
            Id: modelDrawingRId,
            Type: REL_DRAWING,
            Target: `../drawings/drawing${modelDrawing.drawingNumber}.xml`,
          }),
        )
        worksheetXml = insertDrawingElement(worksheetXml, result, modelDrawingRId)
      }

      // Threaded comments (Excel 365). The rId only needs to be unique
      // within this rels file — `nextSheetRid` already tracks the next
      // free rId past every relationship emitted above (including the
      // slicer/timeline ones).
      if (hasThreadedComments) {
        relElements.push(
          xmlSelfClose("Relationship", {
            Id: `rId${nextSheetRid++}`,
            Type: REL_THREADED_COMMENT,
            Target: `../threadedComments/threadedComment${i + 1}.xml`,
          }),
        )
      }

      // Pivot tables hosted on this sheet. Re-emit each one we recovered
      // from the original sheet rels — Excel needs the sheet -> pivot
      // table wiring or it won't render the pivot at all.
      for (const target of sheetPivotTargets) {
        relElements.push(
          xmlSelfClose("Relationship", {
            Id: `rId${nextSheetRid++}`,
            Type: REL_PIVOT_TABLE,
            Target: target,
          }),
        )
      }

      const relsXml = xmlDocument("Relationships", { xmlns: NS_RELATIONSHIPS }, relElements)
      zip.add(`xl/worksheets/_rels/sheet${i + 1}.xml.rels`, encoder.encode(relsXml))
    }

    // Worksheet body — added after rels processing so the chart
    // re-anchor injection above can patch the XML before it's written.
    zip.add(`xl/worksheets/sheet${i + 1}.xml`, encoder.encode(worksheetXml))

    // Background image bytes. Stored uncompressed — PNG/JPEG are already
    // compressed, so deflating again only costs time.
    const bgPath = backgroundImagePaths[i]
    if (hasPicture && bgPath && writeSheets[i]!.backgroundImage) {
      zip.add(bgPath, writeSheets[i]!.backgroundImage!, { compress: false })
    }

    // Add drawing files
    if (drawing) {
      zip.add(`xl/drawings/drawing${i + 1}.xml`, encoder.encode(drawing.drawingXml))
      zip.add(`xl/drawings/_rels/drawing${i + 1}.xml.rels`, encoder.encode(drawing.drawingRels))
      for (const img of drawing.images) {
        zip.add(img.path, img.data, { compress: false })
      }
      // Charts folded into this same drawing (#465).
      for (const cf of imageDrawingCharts[i]) {
        zip.add(`xl/charts/chart${cf.globalIndex}.xml`, encoder.encode(cf.xml))
        zip.add(`xl/charts/_rels/chart${cf.globalIndex}.xml.rels`, encoder.encode(cf.rels))
      }
    }

    // Add model-chart drawing + chart bodies (issue #136)
    if (modelDrawing) {
      zip.add(
        `xl/drawings/drawing${modelDrawing.drawingNumber}.xml`,
        encoder.encode(modelDrawing.drawing.drawingXml),
      )
      zip.add(
        `xl/drawings/_rels/drawing${modelDrawing.drawingNumber}.xml.rels`,
        encoder.encode(modelDrawing.drawing.drawingRels),
      )
      for (const cf of modelDrawing.charts) {
        zip.add(`xl/charts/chart${cf.globalIndex}.xml`, encoder.encode(cf.xml))
        zip.add(`xl/charts/_rels/chart${cf.globalIndex}.xml.rels`, encoder.encode(cf.rels))
      }
    }

    // Add comments and VML drawing files
    if (comments) {
      zip.add(`xl/comments${i + 1}.xml`, encoder.encode(comments.commentsXml))
      zip.add(`xl/drawings/vmlDrawing${i + 1}.vml`, encoder.encode(comments.vmlXml))
    }

    // Add table XML files
    const sheet = writeSheets[i]
    if (sheet.tables && sheet.tables.length > 0) {
      for (let t = 0; t < sheet.tables.length; t++) {
        const tableDef = sheet.tables[t]
        const tableEntry = result.tables[t]
        const globalIdx = tableEntry.globalTableIndex

        let tableRange = tableDef.range
        if (!tableRange) {
          tableRange = computeTableRange(tableDef, sheet)
        }

        const tableDefWithRange = { ...tableDef, range: tableRange }
        const tableResult = writeTable(tableDefWithRange, globalIdx, globalIdx)
        zip.add(`xl/tables/table${globalIdx}.xml`, encoder.encode(tableResult.tableXml))
      }
    }
  }

  const out = await zip.build()
  const enc = saveOptions?.encryption
  return enc?.password ? encryptAgile(out, enc.password, { spinCount: enc.spinCount }) : out
}

// ── Helpers ──────────────────────────────────────────────────────────

const STANDARD_PIVOT_CACHE_DEFINITION = /^xl\/pivotCache\/pivotCacheDefinition\d+\.xml$/i
const STANDARD_PIVOT_CACHE_RECORDS = /^xl\/pivotCache\/pivotCacheRecords\d+\.xml$/i

interface PivotCachePart {
  cacheId: number
  target: string
  path: string
  recordsPaths: string[]
}

/**
 * Recover each original pivot cache ID and its existing target from the package.
 * Targets are rebased for the output workbook at xl/workbook.xml.
 */
function collectWorkbookPivotCaches(rawEntries: ReadonlyMap<string, Uint8Array>): PivotCachePart[] {
  const decoder = new TextDecoder("utf-8")
  const rootRels = parseRelationships(decoder.decode(rawEntries.get("_rels/.rels")))
  const workbookRel = rootRels.find((r) => r.type.endsWith("/officeDocument"))
  if (!workbookRel) return []
  const workbookPath = resolvePath("", workbookRel.target)
  const workbookDir = dirname(workbookPath)
  const workbookBytes = rawEntries.get(workbookPath)
  const relsBytes = rawEntries.get(workbookPath.replace(/([^/]+)$/, "_rels/$1.rels"))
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
      // Rebase cache targets to xl/, where saveXlsx writes the workbook.
      const target = cachePath.startsWith("xl/") ? cachePath.slice(3) : `/${cachePath}`
      const cacheRelsBytes = rawEntries.get(cachePath.replace(/([^/]+)$/, "_rels/$1.rels"))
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

/**
 * Pull the set of media paths referenced by `xl/_rels/cellimages.xml.rels`
 * out of the raw entry map. Returns lowercase paths so the caller can
 * match case-insensitively against the prefix filter. Returns an empty
 * set when the rels part is missing.
 */
function collectCellImageMediaPaths(rawEntries: ReadonlyMap<string, Uint8Array>): Set<string> {
  const out = new Set<string>()
  const relsBytes = rawEntries.get("xl/_rels/cellimages.xml.rels")
  if (!relsBytes) return out
  const relsXml = new TextDecoder("utf-8").decode(relsBytes)
  // Targets are relative to xl/cellimages.xml, so we resolve them
  // against `xl/`. Anything starting with `/` is package-absolute.
  const re = /Target\s*=\s*"([^"]+)"/g
  let m: RegExpExecArray | null
  while ((m = re.exec(relsXml)) !== null) {
    const target = m[1]
    let resolved: string
    if (target.startsWith("/")) {
      resolved = target.slice(1)
    } else {
      // Resolve `../media/imageN.png` against `xl/`
      const parts = "xl/".split("/").filter(Boolean)
      for (const seg of target.split("/").filter(Boolean)) {
        if (seg === "..") parts.pop()
        else if (seg !== ".") parts.push(seg)
      }
      resolved = parts.join("/")
    }
    out.add(resolved.toLowerCase())
  }
  return out
}

const REL_TYPE_SLICER = /\/relationships\/slicer$/
const REL_TYPE_TIMELINE = /\/relationships\/timeline$/

/**
 * Insert `<drawing r:id="rIdN"/>` into a worksheet body the writer just
 * produced.
 *
 * Per CT_Worksheet the element must appear after
 * `cellWatches`/`ignoredErrors`/`smartTags` and before `legacyDrawing`,
 * `picture`, `oleObjects`, `controls`, `webPublishItems`, `tableParts`
 * and `extLst`. The writer never emits one for a sheet whose drawing is
 * *preserved* rather than generated, and the body is serialized before
 * the rId is known — so one has to go in afterwards.
 *
 * This used to find the spot by searching the finished string for
 * thirteen candidate successor tags and inserting before the first
 * present, falling back to `</worksheet>`. Safe, because the input is
 * hucre's own output and cell text is escaped — but it was a heuristic
 * standing in for something the writer knows exactly. It now says so:
 * `drawingInsertOffset` is the position, and this is one splice. See
 * #474.
 */
function insertDrawingElement(worksheetXml: string, result: WorksheetResult, rId: string): string {
  // A sheet that already has its own drawing is not this function's
  // business; the caller's guards mean it should never arrive here.
  if (worksheetXml.includes("<drawing ")) return worksheetXml

  const at = result.drawingInsertOffset
  if (at < 0 || at > worksheetXml.length) return worksheetXml
  return `${worksheetXml.slice(0, at)}<drawing r:id="${rId}"/>${worksheetXml.slice(at)}`
}

/**
 * Cheap detector for `<c:chart` references inside drawing XML. Tolerates
 * any namespace prefix because the prefix is determined by the
 * `xmlns:c` declaration; the local name is always `chart`. Avoids
 * re-parsing the XML — drawings can be large and we only need a
 * boolean "does this contain a chart anchor?" answer.
 */
function hasChartReference(data: Uint8Array): boolean {
  const text = new TextDecoder("utf-8").decode(data)
  const idx = text.indexOf(":chart")
  if (idx < 0) return false
  // Make sure we matched a `:chart` element, not something like
  // `:chartSpace` or `:chartstyle` that happens to share the prefix.
  // Any of `< `, `\t`, `\n`, `\r`, `>`, `/` immediately after `:chart`
  // unambiguously closes the local name.
  let i = idx
  while ((i = text.indexOf(":chart", i)) !== -1) {
    const end = text.charAt(i + ":chart".length)
    if (end === " " || end === "\t" || end === "\n" || end === "\r" || end === ">" || end === "/") {
      return true
    }
    i++
  }
  return false
}

/**
 * Merge two ascending number arrays into a sorted, de-duplicated list.
 * Used to combine the indices of drawings hucre regenerated with the
 * indices of drawings we force-preserved.
 */
function mergeSortedUnique(a: number[], b: number[]): number[] {
  if (b.length === 0) return a.slice()
  const out = new Set<number>(a)
  for (const n of b) out.add(n)
  return Array.from(out).sort((x, y) => x - y)
}

/**
 * Normalize a sheet's `charts` entries to writer-ready {@link SheetChart}
 * objects (issue #136).
 *
 * Entries are accepted in either model: a write-model {@link SheetChart}
 * (it carries a `type` discriminator) passes through, gaining a default
 * top-left anchor only if it has none; a parsed read-model {@link Chart}
 * (it carries `kinds`) is bridged via {@link cloneChart}, forwarding its
 * own `anchor` when present and falling back to the top-left cell for
 * absolute-anchored charts.
 *
 * Charts that cannot be expressed in the write model — non-writable kinds
 * (radar / surface / stock / …) or series with no formula reference — are
 * dropped rather than throwing, so a save never fails on a chart the
 * writer can't represent.
 */
function toWriteCharts(charts: Array<Chart | SheetChart>): SheetChart[] {
  const out: SheetChart[] = []
  for (const c of charts) {
    if (!c || typeof c !== "object") continue
    if ("type" in c && c.type) {
      // Already a write-model SheetChart.
      out.push(c.anchor ? c : { ...c, anchor: { from: { row: 0, col: 0 } } })
      continue
    }
    // Parsed read-model Chart → bridge to the write model.
    try {
      out.push(
        cloneChart(c as Chart, { anchor: (c as Chart).anchor ?? { from: { row: 0, col: 0 } } }),
      )
    } catch {
      // Non-writable kind or series without a formula ref — skip it.
    }
  }
  return out
}

/**
 * Walk each sheet's original `xl/worksheets/_rels/sheetN.xml.rels` (when
 * present in the raw entries) and pull out the `Target` of every slicer
 * or timeline relationship so the regenerated rels can re-emit them
 * pointing at the same parts.
 *
 * Targets are returned relative to the sheet rels file (e.g.
 * `"../slicers/slicer1.xml"`).
 */
function collectSheetCacheTargets(
  rawEntries: ReadonlyMap<string, Uint8Array>,
  sheets: Sheet[],
  kind: "slicer" | "timeline",
): string[][] {
  const decoder = new TextDecoder("utf-8")
  const out: string[][] = []
  const matcher = kind === "slicer" ? REL_TYPE_SLICER : REL_TYPE_TIMELINE
  for (let i = 0; i < sheets.length; i++) {
    // Sheet rels are emitted as xl/worksheets/_rels/sheetN.xml.rels in
    // the regenerated output, but the original file may use a different
    // case — match case-insensitively.
    const expected = `xl/worksheets/_rels/sheet${i + 1}.xml.rels`
    let bytes: Uint8Array | undefined
    for (const [path, data] of rawEntries) {
      if (path.toLowerCase() === expected) {
        bytes = data
        break
      }
    }
    if (!bytes) {
      out.push([])
      continue
    }
    const rels = parseRelationships(decoder.decode(bytes))
    const targets: string[] = []
    for (const rel of rels) {
      if (matcher.test(rel.type)) targets.push(rel.target)
    }
    out.push(targets)
  }
  return out
}

/**
 * Walk each preserved sheet rels file and pull out its pivot table
 * targets so we can re-emit the sheet -> pivot wiring after the rels
 * are regenerated. Returns one entry per sheet (in workbook order),
 * each a list of relative `Target` paths suitable for plugging back
 * into the regenerated rels.
 */
function collectSheetPivotTableTargets(
  rawEntries: ReadonlyMap<string, Uint8Array>,
  sheets: ReadonlyArray<{ name: string }>,
): string[][] {
  const decoder = new TextDecoder("utf-8")
  const out: string[][] = sheets.map(() => [])
  for (let i = 0; i < sheets.length; i++) {
    const relsPath = `xl/worksheets/_rels/sheet${i + 1}.xml.rels`
    const data = rawEntries.get(relsPath)
    if (!data) continue
    let rels
    try {
      rels = parseRelationships(decoder.decode(data))
    } catch {
      continue
    }
    for (const rel of rels) {
      // Match by suffix to tolerate Strict/Transitional namespaces.
      if (rel.type.endsWith("/pivotTable")) {
        out[i].push(rel.target)
      }
    }
  }
  return out
}

/**
 * Mirror the `nextRid` counter inside `writeWorkbookRels` to determine
 * the starting rId for external link relationships. Keep this in sync
 * with `writeWorkbookRels` — order is: worksheets, styles, optional
 * sharedStrings, theme, optional metadata, optional vbaProject, optional
 * FeaturePropertyBag, optional persons, then externalLinks.
 */
function computeExternalLinkRelStart(
  sheetCount: number,
  hasSharedStrings: boolean,
  hasMacros: boolean,
  hasFeaturePropertyBag: boolean,
  hasPersons: boolean,
  hasMetadata: boolean,
): number {
  let next = sheetCount + 1 // worksheets occupy rId1..rId{sheetCount}
  next++ // styles
  if (hasSharedStrings) next++
  next++ // theme
  if (hasMetadata) next++
  if (hasMacros) next++
  if (hasFeaturePropertyBag) next++
  if (hasPersons) next++
  return next
}
