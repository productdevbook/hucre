import type { Sheet, Workbook, ReadOptions, WriteSheet } from "../_types"
import { restoreSheetViews, viewAttributes, type SavedSheetViews } from "./view-state"
import { readWorkbookParts } from "./reader"
import { openWorkbook, type WorkbookPreferences } from "./workbook-reader"
import { matchesRelType, resolvePath } from "./relationships"
import { createStylesCollector } from "./styles-writer"
import { parseStyles } from "./styles"
import { BUILTIN_NUM_FMTS, BUILTIN_NUM_FMT_IDS } from "./builtin-num-fmts"
import { isOle2Container } from "../_input"
import { EncryptedFileError, InvalidArgumentError } from "../errors"
import { decryptAgile } from "./crypto/agile"
import { recordOpenedSheets } from "../_opened-values"
import { MACROS, STYLES } from "./package-parts"
import { preparePackage, writePackage, type SavedWorkbook } from "./package-writer"
import { prepareSheetParts } from "./sheet-parts"
import { openedSheet } from "./sheet-capture"
import { cellsAt, chartFormulas } from "./preserved-chart"
import { restoreParts, copyPreserved } from "./preserved-parts"

/** @internal */
export interface RoundtripState {
  workbookViews: Record<string, string>[]
  workbookPr?: WorkbookPreferences
  sheetViews: WeakMap<Sheet, SavedSheetViews>
  originalSheetIndexes: WeakMap<Sheet, number>
  originalSheetPaths: string[]
  originalActiveSheet: number
  rawEntries: Map<string, Uint8Array>
  modifiedParts: Set<string>
  contentTypes: string
  rootRels: string
}

/** @internal */
export const ROUNDTRIP_STATE: unique symbol = Symbol("hucre.xlsx.roundtripState")

export interface RoundtripWorkbook extends Workbook {
  /** Save a workbook with VBA macros using the .xlsm extension. */
  hasMacros?: boolean

  /** @internal */
  readonly [ROUNDTRIP_STATE]: RoundtripState
}

function roundtripState(workbook: RoundtripWorkbook): RoundtripState {
  const state = workbook[ROUNDTRIP_STATE]
  if (!state) {
    throw new InvalidArgumentError(
      "saveXlsx expects a workbook returned by openXlsx — this one carries no round-trip state. Use writeXlsx to write a plain Workbook.",
    )
  }
  return state
}

// Saving rebuilds styles from cells, so skipping styles on open loses number formats.
export async function openXlsx(
  input: Uint8Array | ArrayBuffer,
  options?: ReadOptions,
): Promise<RoundtripWorkbook> {
  let data = ArrayBuffer.isView(input) ? input : new Uint8Array(input)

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
    openedSheet,
  )
  const strings = parts.workbookRels.find((rel) => matchesRelType(rel.type, "sharedStrings"))
  if (strings) consumed.add(resolvePath(parts.workbookDir, strings.target))

  // Only discard consumed parts that save always rebuilds under their standard paths.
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

  const hasMacros = rawEntries.has(MACROS)

  const rtWorkbook = { ...workbook, hasMacros } as RoundtripWorkbook

  const targets = parts.sheetRelMap
  if (parts.nonWorksheetKinds.size) {
    for (const rel of parts.workbookRels)
      if (parts.nonWorksheetKinds.has(rel.id))
        targets.set(rel.id, resolvePath(parts.workbookDir, rel.target))
  }
  const indexes = options?.sheets && new Map(parts.sheets.map((info, i) => [info.name, i]))
  const state: RoundtripState = {
    workbookViews: parts.workbookViews.map(viewAttributes),
    workbookPr: parts.workbookPr,
    sheetViews,
    originalSheetIndexes: new WeakMap(
      workbook.sheets.map((sheet, i) => [sheet, indexes?.get(sheet.name) ?? i]),
    ),
    originalSheetPaths: parts.sheets.map((info) => targets.get(info.rId) ?? ""),
    originalActiveSheet: workbook.activeSheet ?? 0,
    rawEntries,
    modifiedParts: new Set<string>(),
    contentTypes,
    rootRels,
  }
  recordOpenedSheets(workbook.sheets)
  // Series often share their categories, and charts their series.
  const digests = new Map<string, string | undefined>()
  for (const sheet of workbook.sheets)
    for (const chart of sheetViews.get(sheet)?.opened?.charts ?? []) {
      chart.cells = digests
      for (const formula of chartFormulas(chart.chart))
        if (!digests.has(formula)) digests.set(formula, cellsAt(workbook.sheets, formula))
    }
  Object.defineProperty(rtWorkbook, ROUNDTRIP_STATE, {
    value: state,
    enumerable: false,
    writable: false,
    configurable: false,
  })

  return rtWorkbook
}

// Writing a built-in date format as a custom code would freeze its locale.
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

function writeSheet(sheet: Sheet): WriteSheet {
  // Read-model charts and pivots need their original package relationships.
  return {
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
    splitPane: sheet.splitPane,
    rowBreaks: sheet.rowBreaks,
    colBreaks: sheet.colBreaks,
    outlineProperties: sheet.outlineProperties,
    sparklines: sheet.sparklines,
    textBoxes: sheet.textBoxes,
    backgroundImage: sheet.backgroundImage,
  }
}

function savedWorkbook(workbook: RoundtripWorkbook, state: RoundtripState): SavedWorkbook {
  const { sheets, activeSheet, hasMacros } = workbook
  const { workbookViews, originalSheetIndexes, originalActiveSheet } = state
  return {
    hasMacros,
    views: remapWindowTabs(workbookViews, sheets, originalSheetIndexes),
    properties: state.workbookPr,
    sheetView(i) {
      const sheet = sheets[i]
      const saved = state.sheetViews.get(sheet)
      const active = activeSheet ?? 0
      return {
        baseColWidth: saved?.baseColWidth,
        restoreViews: restoreSheetViews(
          sheet,
          saved,
          active === originalActiveSheet ? undefined : i === active,
        ),
      }
    },
  }
}

export async function saveXlsx(
  workbook: RoundtripWorkbook,
  saveOptions?: { encryption?: { password: string; spinCount?: number } },
): Promise<Uint8Array> {
  const state = roundtripState(workbook)
  const { rawEntries } = state
  const { sheets, properties, namedRanges, dateSystem, activeSheet, workbookProtection } = workbook
  const styles = createStylesCollector(workbook.defaultFont, {
    builtinNumFmtIds: builtinNumFmtIdsOf(rawEntries.get(STYLES)),
  })
  const options = {
    sheets: sheets.map(writeSheet),
    properties,
    namedRanges,
    dateSystem,
    activeSheet,
    workbookProtection,
    encryption: saveOptions?.encryption,
  }
  const pkg = preparePackage(options, styles, savedWorkbook(workbook, state))
  const preserved = restoreParts(pkg, sheets, state)
  prepareSheetParts(pkg)
  copyPreserved(pkg, state, preserved)
  return writePackage(pkg)
}
