// ── Streaming XLSX Reader ────────────────────────────────────────────
// Yields rows one at a time from an XLSX file via SAX parsing.
// Parses shared strings and styles upfront (small), then streams
// worksheet rows without buffering the entire sheet in memory.

import type { CellType, CellValue, RandomAccessInput, ReadOptions, StreamRow } from "../_types"
import type { SharedString } from "./shared-strings"
import type { ParsedStyles } from "./styles"
import type { Relationship } from "./relationships"
import { EncryptedFileError, ParseError, ZipError } from "../errors"
import { MAX_COL_INDEX, MAX_DECOMPRESSED_BYTES, MAX_INPUT_BYTES } from "../limits"
import { isOle2Container } from "../_input"
import { decryptAgile } from "./crypto/agile"
import { inputTooLarge, positiveOr } from "../zip/bounds"
import { ZipReader } from "../zip/reader"
import { DataDescriptorUnresolved, ZipStreamReader } from "../zip/stream-reader"
import {
  BudgetExceededError,
  isRandomAccessInput,
  RandomAccessZip,
  readRange,
  sourceSize,
} from "../zip/random-access"
import { matchesRelType } from "./reader"
import { parseXml, parseSaxStream, decodeOoxmlEscapes } from "../xml/parser"
import { parseContentTypes } from "./content-types"
import { dirname, findRIdAttr, parseRelationships, resolvePath } from "./relationships"
import { parseSharedStrings } from "./shared-strings"
import { parseStyles, isDateStyle } from "./styles"
import { cellCarriesData, parseCellRef, parseIsoCellDate } from "./worksheet"
import { dateToSerial, serialToDate } from "../_date"
import {
  applyRangeFilter,
  parseRangeFilter,
  resolveTargetSheet,
  type RangeFilter,
} from "../_stream-rows"

// ── Types ────────────────────────────────────────────────────────────

// StreamRow now lives in _types.ts and is shared with the ODS reader —
// the two had near-identical shapes under two names. Re-exported here so
// `import type { StreamRow } from "hucre/xlsx"` keeps working.
export type { StreamRow } from "../_types"

/** {@link ReadOptions} plus what only the XLSX stream takes. */
export interface StreamXlsxOptions extends ReadOptions {
  /** Target sheet (number index or name). Default: first sheet. */
  sheet?: number | string
  /**
   * Also yield each cell's `Cell.type` as `readXlsx` reports it, in
   * {@link StreamRow.types}, and `Cell.formulaResultType` in
   * {@link StreamRow.formulaResultTypes}. Off by default: it costs two more
   * arrays per row.
   */
  cellTypes?: boolean
}

// ── OOXML Relationship Types ─────────────────────────────────────────
// Use lenient matching (matchesRelType) so both Transitional and Strict
// OOXML namespace URIs are accepted, matching the batch reader.

const REL_WORKBOOK = "officeDocument"
const REL_WORKSHEET = "worksheet"
const REL_SHARED_STRINGS = "sharedStrings"
const REL_STYLES = "styles"

// ── Helpers ──────────────────────────────────────────────────────────

/**
 * Decode a package part with no string-length ceiling.
 *
 * The buffered readers route the same job through `_decode.decodePart`,
 * which catches V8's `MAX_STRING_LENGTH` and reports it as the #514
 * `ParseError` naming the part. This path does not, and that is what
 * `docs/PARITY.md` records — `streamXlsxRows` is the answer *to* the
 * ceiling for worksheets, since it never builds one string for them.
 *
 * The parts decoded here are the small ones (content types, rels, the
 * workbook, styles); a `sharedStrings.xml` over the ceiling would still
 * throw V8's raw error. The name is `Unchecked` so a line moved between
 * the two readers cannot quietly drop the check.
 */
function decodeUtf8Unchecked(data: Uint8Array): string {
  return new TextDecoder("utf-8").decode(data)
}

// ── Workbook XML Parsing (minimal — just sheet info + date system) ───

interface SheetInfo {
  name: string
  sheetId: number
  rId: string
}

/**
 * Read the sheet names, relationship IDs, and date system needed to stream rows.
 * Worksheet data is parsed separately.
 */
function parseWorkbookXml(
  xml: string,
  options?: ReadOptions,
): { sheets: SheetInfo[]; dateSystem: "1900" | "1904" } {
  const doc = parseXml(xml)
  const sheets: SheetInfo[] = []
  let dateSystem: "1900" | "1904" = "1900"

  if (options?.dateSystem === "1904") {
    dateSystem = "1904"
  } else if (options?.dateSystem === "1900") {
    dateSystem = "1900"
  }

  for (const child of doc.children) {
    if (typeof child === "string") continue
    const local = child.local || child.tag

    if (local === "workbookPr") {
      if (child.attrs["date1904"] === "1" || child.attrs["date1904"] === "true") {
        if (!options?.dateSystem || options.dateSystem === "auto") {
          dateSystem = "1904"
        }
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

          if (name && rId) {
            sheets.push({ name, sheetId, rId })
          }
        }
      }
    }
  }

  return { sheets, dateSystem }
}

// ── Worksheet SAX handlers (shared between sync and streaming paths) ─

interface StreamCell {
  col: number
  value: CellValue
  type: CellType
  resultType: "error" | undefined
}

interface RowSaxState {
  inSheetData: boolean
  inRow: boolean
  inCell: boolean
  inValue: boolean
  inFormula: boolean
  inInlineStr: boolean
  inInlineT: boolean
  inInlineR: boolean
  inInlineRT: boolean
  currentRowIndex: number
  currentRowCells: StreamCell[]
  cellRef: string
  cellType: string
  cellStyleIndex: number
  cellValueText: string
  /** Whether the current cell has a `<v>`: a `t="str"` formula without one has no cached result. See #649. */
  cellHasValue: boolean
  inlineText: string
  inlineRichTextParts: string[]
  currentRunText: string
  /** Implicit column counter for cells without r attribute */
  implicitCol: number
  /** Whether the current cell has a formula: `<f>` text, or a shared-formula `<f/>` with an `si`. */
  cellHasFormula: boolean
  /** Whether rows carry `types` and `formulaResultTypes`. */
  withTypes: boolean
  /** Columns of the current row's cells that `readXlsx` would count; see `cellCarriesData` in `worksheet.ts`. */
  rowContentCols: number[]
}

function createRowSaxState(withTypes: boolean): RowSaxState {
  return {
    inSheetData: false,
    inRow: false,
    inCell: false,
    inValue: false,
    inFormula: false,
    inInlineStr: false,
    inInlineT: false,
    inInlineR: false,
    inInlineRT: false,
    currentRowIndex: -1,
    currentRowCells: [],
    cellRef: "",
    cellType: "",
    cellStyleIndex: -1,
    cellValueText: "",
    cellHasValue: false,
    inlineText: "",
    inlineRichTextParts: [],
    currentRunText: "",
    implicitCol: 0,
    cellHasFormula: false,
    withTypes,
    rowContentCols: [],
  }
}

function buildRowFromCells(index: number, cells: StreamCell[], withTypes: boolean): StreamRow {
  // Use reduce instead of Math.max(...spread) to avoid RangeError on wide rows (>65K cols)
  const maxCol = cells.reduce((m, c) => (c.col > m ? c.col : m), -1)
  // The batch reader bound-checks cell coordinates; this one did not, so
  // `<c r="AAAAAA1">` allocated a 12M-element array per row and a longer
  // reference reached a raw RangeError, escaping the typed-error
  // contract. See #363.
  if (maxCol > MAX_COL_INDEX) {
    throw new ParseError(
      `Cell column ${maxCol} is outside the supported sheet bounds (max ${MAX_COL_INDEX + 1})`,
    )
  }
  const values: CellValue[] = maxCol >= 0 ? Array.from({ length: maxCol + 1 }, () => null) : []
  const row: StreamRow = { index, values }
  if (withTypes) {
    const types = Array.from({ length: values.length }, (): CellType => "empty")
    const resultTypes = Array.from({ length: values.length }, (): "error" | undefined => undefined)
    for (const cell of cells) {
      types[cell.col] = cell.type
      resultTypes[cell.col] = cell.resultType
    }
    row.types = types
    row.formulaResultTypes = resultTypes
  }
  for (const cell of cells) {
    values[cell.col] = cell.value
  }
  return row
}

function handleOpenTag(tag: string, attrs: Record<string, string>, s: RowSaxState): void {
  const local = tag.includes(":") ? tag.slice(tag.indexOf(":") + 1) : tag

  switch (local) {
    case "sheetData":
      s.inSheetData = true
      break
    case "row":
      if (s.inSheetData) {
        s.inRow = true
        s.currentRowIndex = attrs["r"] ? Number(attrs["r"]) - 1 : s.currentRowIndex + 1
        s.currentRowCells = []
        s.rowContentCols = []
        s.implicitCol = 0
      }
      break
    case "c":
      if (s.inRow) {
        s.inCell = true
        s.cellRef = attrs["r"] ?? ""
        s.cellType = attrs["t"] ?? ""
        s.cellStyleIndex = attrs["s"] ? Number(attrs["s"]) : -1
        s.cellValueText = ""
        s.cellHasValue = false
        s.inlineText = ""
        s.inlineRichTextParts = []
        s.cellHasFormula = false
      }
      break
    case "v":
      if (s.inCell) {
        s.inValue = true
        s.cellHasValue = true
      }
      break
    case "f":
      if (s.inCell) {
        s.inFormula = true
        if (attrs["t"] === "shared" && Number(attrs["si"]) >= 0) s.cellHasFormula = true
      }
      break
    case "is":
      if (s.inCell) s.inInlineStr = true
      break
    case "t":
      if (s.inInlineStr && !s.inInlineR) {
        s.inInlineT = true
      } else if (s.inInlineR) {
        s.inInlineRT = true
      }
      break
    case "r":
      if (s.inInlineStr) {
        s.inInlineR = true
        s.currentRunText = ""
      }
      break
  }
}

function handleText(text: string, s: RowSaxState): void {
  if (s.inValue) {
    s.cellValueText += text
  } else if (s.inFormula) {
    if (text !== "") s.cellHasFormula = true
  } else if (s.inInlineT) {
    s.inlineText += text
  } else if (s.inInlineRT) {
    s.currentRunText += text
  }
}

/**
 * Handle a closing tag. Returns a completed StreamRow if a row just ended, otherwise null.
 */
function handleCloseTag(
  tag: string,
  s: RowSaxState,
  sharedStrings: SharedString[],
  styles: ParsedStyles | null,
  dateSystem: "1900" | "1904",
  dates: ReadOptions["dates"],
): StreamRow | null {
  const local = tag.includes(":") ? tag.slice(tag.indexOf(":") + 1) : tag

  switch (local) {
    case "sheetData":
      s.inSheetData = false
      break
    case "row":
      if (s.inRow) {
        const row = buildRowFromCells(s.currentRowIndex, s.currentRowCells, s.withTypes)
        s.inRow = false
        return row
      }
      break
    case "c":
      if (s.inCell) {
        const carries = cellCarriesData(
          s.cellType,
          s.cellValueText,
          s.inlineText,
          s.inlineRichTextParts.length,
          s.cellHasFormula,
          s.cellStyleIndex,
          styles,
        )
        // A cell `readXlsx` does not count has no value there, so it has
        // none here either. Resolved anyway, `<c t="b"/>` came out
        // `false`, an empty `t="str"` `""`, and `<c t="s"/>` the first
        // shared string — `Number("")` is 0 — in a row that had other
        // data, where `readXlsx` had nothing at that position.
        // A boolean formula with no `<v>` has no cached result, not `false`; a
        // boolean cell with no formula, a checkbox, is `false`. See #644.
        const uncached = s.cellType === "b" && s.cellValueText === "" && s.cellHasFormula
        // A `t="str"` formula with no `<v>` has no cached result either. See #649.
        const resolves = carries && !uncached && (s.cellType !== "str" || s.cellHasValue)
        const value = resolves
          ? resolveStreamCellValue(
              s.cellType,
              s.cellStyleIndex,
              s.cellValueText,
              s.inlineText,
              s.inlineRichTextParts,
              sharedStrings,
              styles,
              dateSystem,
              dates,
            )
          : null
        const col = s.cellRef ? parseCellRef(s.cellRef).col : s.implicitCol
        const type: CellType =
          s.withTypes && carries
            ? resolveStreamCellType(
                s.cellType,
                s.cellValueText,
                s.inlineRichTextParts.length > 0,
                s.cellHasFormula,
                sharedStrings,
                value,
              )
            : "empty"
        const resultType = carries && s.cellHasFormula && s.cellType === "e" ? "error" : undefined
        // Cells without an r attribute use implicit column ordering.
        s.currentRowCells.push({ col, value, type, resultType })
        s.implicitCol = col + 1
        if (carries) s.rowContentCols.push(col)
        s.inCell = false
      }
      break
    case "v":
      s.inValue = false
      break
    case "f":
      s.inFormula = false
      break
    case "is":
      s.inInlineStr = false
      break
    case "t":
      if (s.inInlineRT) {
        s.inInlineRT = false
      } else if (s.inInlineT) {
        s.inInlineT = false
      }
      break
    case "r":
      if (s.inInlineR) {
        s.inlineRichTextParts.push(decodeOoxmlEscapes(s.currentRunText))
        s.inInlineR = false
      }
      break
  }
  return null
}

/** Whether the row just closed has a counted cell, inside the range's columns when there is one. */
function rowHasContent(s: RowSaxState, range: RangeFilter | undefined): boolean {
  if (!range) return s.rowContentCols.length > 0
  return s.rowContentCols.some((col) => col >= range.startCol && col <= range.endCol)
}

// ── Streaming row parser via SAX (async — ReadableStream) ──────────

/**
 * Rows the parser may run ahead of the consumer before it stops pulling.
 *
 * The SAX handlers are synchronous, so the parser can only pause between
 * chunks; `PARSE_SLICE_BYTES` keeps that gap small. Without a bound a
 * consumer slower than the parser got the whole sheet queued as
 * `StreamRow`s, which is the memory the streaming reader exists to avoid.
 * See #668.
 */
const MAX_PENDING_ROWS = 1024

/** Largest piece of an upstream chunk handed to the parser in one pull. */
const PARSE_SLICE_BYTES = 64 * 1024

async function* parseWorksheetRowsStreaming(
  stream: ReadableStream<Uint8Array>,
  sharedStrings: SharedString[],
  styles: ParsedStyles | null,
  dateSystem: "1900" | "1904",
  dates: ReadOptions["dates"],
  filters: { range?: RangeFilter; maxRows?: number; cellTypes?: boolean } = {},
  onClose?: () => Promise<void>,
): AsyncGenerator<StreamRow, void, undefined> {
  const s = createRowSaxState(filters.cellTypes === true)
  const pendingRows: StreamRow[] = []
  let resolve: (() => void) | null = null
  let done = false
  let aborted = false
  let resumeParser: (() => void) | null = null
  const releaseParser = (): void => {
    if (resumeParser) {
      resumeParser()
      resumeParser = null
    }
  }

  let closePromise: Promise<void> | null = null
  const closeOnce = (): Promise<void> => {
    if (!closePromise) {
      closePromise = onClose ? onClose().catch(() => {}) : Promise.resolve()
    }
    return closePromise
  }

  // Wrap the source reader so we can short-circuit chunk pulls (and cancel
  // the underlying ZIP/decompression stream) once a stop condition fires.
  // We hold the source reader exclusively here so that calling
  // `cancel(reason)` propagates without conflicting with locks.
  const sourceReader = stream.getReader()
  const cancelSource = (reason?: unknown): void => {
    // Close the forward ZIP reader alongside cancelling the worksheet stream:
    // if the descriptor scanner is waiting on input, its generator's return()
    // queues behind the pending read, so only zr.close() cancels and unlocks
    // the caller's stream.
    void closeOnce()
    sourceReader.cancel(reason).catch(() => {})
  }
  let held: Uint8Array | null = null
  const cancellable = new ReadableStream<Uint8Array>({
    async pull(controller) {
      while (!aborted && pendingRows.length >= MAX_PENDING_ROWS) {
        await new Promise<void>((r) => {
          resumeParser = r
        })
      }
      if (aborted) {
        controller.close()
        return
      }
      try {
        if (!held) {
          const { done: rDone, value } = await sourceReader.read()
          if (rDone) {
            controller.close()
            return
          }
          held = value
        }
        if (held.length > PARSE_SLICE_BYTES) {
          controller.enqueue(held.subarray(0, PARSE_SLICE_BYTES))
          held = held.subarray(PARSE_SLICE_BYTES)
        } else {
          controller.enqueue(held)
          held = null
        }
      } catch (err) {
        controller.error(err)
      }
    },
    cancel(reason) {
      cancelSource(reason)
    },
  })

  let emittedDataRows = 0
  const maxRows = filters.maxRows ?? 0
  const range = filters.range

  const parsePromiseRaw = parseSaxStream(cancellable, {
    onOpenTag(tag, attrs) {
      if (aborted) return
      handleOpenTag(tag, attrs, s)
    },
    onText(text) {
      if (aborted) return
      handleText(text, s)
    },
    onCloseTag(tag) {
      if (aborted) return
      const row = handleCloseTag(tag, s, sharedStrings, styles, dateSystem, dates)
      if (row) {
        // If the SAX-emitted row is past the range end, we can stop now —
        // worksheet rows are written in ascending order in valid OOXML.
        if (range && row.index > range.endRow) {
          aborted = true
          stoppedEarly = true
          cancelSource()
          if (resolve) {
            resolve()
            resolve = null
          }
          return
        }
        // A row `readXlsx` puts nothing in is not yielded, and does not
        // count toward `maxRows`. Excel writes a `<row>` for every row that
        // ever had a format, a height or a hidden flag — often with a
        // self-closing `<c r="B7" s="3"/>` per styled position and no value
        // at all — and a small Excel-saved workbook was reported to stream
        // 722 rows where `read()` returned 121. The buffered reader stopped counting those
        // cells in #492; this one yielded them as all-null rows, while
        // `docs/PARITY.md` said every stream reader skipped an empty row.
        //
        // After the range-end check on purpose: that check is about where
        // the `<row>` element is, and an empty row past the range has to
        // stop the read as surely as a full one.
        if (!rowHasContent(s, range)) return
        const filtered = range ? applyRangeFilter(row, range) : row
        if (filtered) {
          pendingRows.push(filtered)
          emittedDataRows++
          if (resolve) {
            resolve()
            resolve = null
          }
          if (maxRows > 0 && emittedDataRows >= maxRows) {
            aborted = true
            stoppedEarly = true
            cancelSource()
          }
        }
      }
    },
  })
  // Both settlements have to wake the consumer loop below. Handling only
  // fulfilment left `done` false forever on a parse error, so the loop
  // awaited a promise nobody would ever resolve — the generator hung
  // instead of surfacing the error. See #363.
  let parseError: unknown
  let parseFailed = false
  // `aborted` is also set by the generator's finally block, so it cannot
  // tell a deliberate early stop from ordinary completion. Track the
  // former separately, since only then is a parser error expected.
  let stoppedEarly = false
  const wake = (): void => {
    done = true
    if (resolve) {
      resolve()
      resolve = null
    }
  }
  const parsePromise = parsePromiseRaw.then(wake, (err: unknown) => {
    parseError = err
    parseFailed = true
    wake()
  })

  try {
    while (!done || pendingRows.length > 0) {
      if (pendingRows.length > 0) {
        const next = pendingRows.shift()!
        if (pendingRows.length < MAX_PENDING_ROWS / 2) releaseParser()
        yield next
      } else if (!done) {
        await new Promise<void>((r) => {
          resolve = r
        })
      }
    }
  } finally {
    // Release the upstream reader if the consumer abandoned the generator
    // before the stream finished. Cancellation is idempotent — if we've
    // already cancelled because of maxRows/range, this is a no-op.
    aborted = true
    releaseParser()
    cancelSource()
    await closeOnce()
  }

  await parsePromise
  // A parse failure used to be swallowed here, so a malformed sheet
  // looked like a short-but-successful read. Cancellation is different:
  // when we stopped the source ourselves for maxRows/range, whatever the
  // parser reports on the way down is expected, not an error.
  if (parseFailed && !stoppedEarly) throw parseError
}

// ── Cell value resolution (streaming — no Cell objects) ──────────────

function resolveStreamCellValue(
  type: string,
  styleIndex: number,
  valueText: string,
  inlineText: string,
  inlineRichTextParts: string[],
  sharedStrings: SharedString[],
  styles: ParsedStyles | null,
  dateSystem: "1900" | "1904",
  dates: ReadOptions["dates"],
): CellValue {
  switch (type) {
    case "s": {
      // Shared string
      const idx = Number(valueText)
      if (!Number.isNaN(idx) && idx >= 0 && idx < sharedStrings.length) {
        return sharedStrings[idx].text
      }
      return null // Out-of-bounds SST index — return null, not the raw index string
    }
    case "str": {
      // Inline formula string result
      return decodeOoxmlEscapes(valueText)
    }
    case "inlineStr": {
      // Inline string with <is> element
      if (inlineRichTextParts.length > 0) {
        return inlineRichTextParts.join("")
      }
      return decodeOoxmlEscapes(inlineText)
    }
    case "b": {
      // Boolean
      return valueText === "1" || valueText.toLowerCase() === "true"
    }
    case "e": {
      // Error
      return valueText
    }
    case "d": {
      // ISO 8601 date (ECMA-376 §18.18.11 ST_CellType), which openpyxl
      // writes whenever `iso_dates=True`. Without this it fell to the
      // `n` arm, where `Number("2024-03-17")` is NaN and the text came
      // back as a string — while `readXlsx` returned a `Date` for the
      // same cell. See #496.
      //
      // The value is an instant, not an offset from an epoch, so the
      // 1904 system does not apply to it — except under `dates: "serial"`,
      // where it becomes the serial in the workbook's system, exactly as
      // in the buffered reader. See #600.
      const parsed = parseIsoCellDate(valueText)
      if (parsed) return dates === "serial" ? dateToSerial(parsed, dateSystem === "1904") : parsed
      // A bare time (`13:45:30`, openpyxl's `datetime.time`) has no day
      // to anchor it; left as text rather than guessed onto an epoch,
      // which is what the buffered reader does too.
      return valueText === "" ? null : valueText
    }
    case "n":
    default: {
      // Number (explicit or implied)
      if (valueText === "") {
        return null
      }

      const num = Number(valueText)
      if (!Number.isNaN(num)) {
        // Check if this is a date via style, unless the caller asked for
        // the serial itself. See #600.
        if (dates !== "serial" && styles && styleIndex >= 0 && isDateStyle(styles, styleIndex)) {
          return serialToDate(num, dateSystem === "1904")
        }
        return num
      }
      return valueText || null
    }
  }
}

/**
 * The `Cell.type` `readXlsx` gives the same cell; keep the two in step
 * with the `switch (type)` in `processCell` (`worksheet.ts`). Only called
 * for a cell that carries data.
 */
function resolveStreamCellType(
  type: string,
  valueText: string,
  hasInlineRuns: boolean,
  hasFormula: boolean,
  sharedStrings: SharedString[],
  value: CellValue,
): CellType {
  switch (type) {
    case "s": {
      if (value === null) return "empty"
      const richText = sharedStrings[Number(valueText)]?.richText
      return richText && richText.length > 0 ? "richText" : "string"
    }
    case "inlineStr":
      return hasInlineRuns ? "richText" : "string"
    case "str":
      return hasFormula ? "formula" : "string"
    case "b":
      return hasFormula ? "formula" : "boolean"
    case "e":
      return hasFormula ? "formula" : "error"
    default: {
      if (hasFormula) return "formula"
      if (value === null) return "empty"
      if (value instanceof Date) return "date"
      return typeof value === "number" ? "number" : "string"
    }
  }
}

// ── Main streaming reader ───────────────────────────────────────────

// ── True streaming path (ReadableStream input) ───────────────────────
// Parse ZIP local headers as bytes arrive, collect the small metadata
// parts, and pipe the single target worksheet straight into the SAX
// parser — never buffering the whole archive or the whole worksheet.

interface ResolvedMeta {
  wsPath: string
  sharedStrings: SharedString[]
  parsedStyles: ParsedStyles | null
  dateSystem: "1900" | "1904"
}

/** A ZIP entry that holds row data for a worksheet (not its `_rels`). */
function isWorksheetEntry(name: string): boolean {
  return /^xl\/worksheets\/sheet\d+\.xml$/i.test(name)
}

/** Metadata parts the worksheet resolver needs, all small. Everything else streams or skips. */
function shouldCollectEntry(name: string): boolean {
  if (name === "[Content_Types].xml") return true
  if (name.endsWith(".rels")) return true
  return /^xl\/(workbook|sharedStrings|styles)\.xml$/i.test(name)
}

/**
 * Resolve the target worksheet path + shared strings + styles + date
 * system purely from the collected metadata map. Returns null when a
 * needed part hasn't been seen yet (so the caller must fall back to the
 * random-access reader) or the target sheet doesn't exist.
 */
function resolveFromParts(
  parts: Map<string, Uint8Array>,
  options?: StreamXlsxOptions,
): ResolvedMeta | null {
  // [Content_Types].xml is validation, not something the sheet needs to
  // resolve, and it is still required before the sheet here on purpose.
  // Relaxing it would only help a producer that writes it alone after the
  // sheet, and none does: Excel and hucre write it first; openpyxl,
  // ExcelJS's streaming writer and the instrument exports write it late
  // *with* the workbook or styles, which force the fallback anyway. What
  // relaxing would add is a package `read()` rejects for a missing
  // content-types part streaming without complaint. A source that can
  // seek has no order to worry about: the random-access path checks it
  // against the directory, exactly as the buffered path does.
  const ct = parts.get("[Content_Types].xml")
  const rootRelsBytes = parts.get("_rels/.rels")
  if (!ct || !rootRelsBytes) return null
  parseContentTypes(decodeUtf8Unchecked(ct))

  const rootRels = parseRelationships(decodeUtf8Unchecked(rootRelsBytes))
  const workbookRel = rootRels.find((r) => matchesRelType(r.type, REL_WORKBOOK))
  if (!workbookRel) return null
  const workbookPath = workbookRel.target.startsWith("/")
    ? workbookRel.target.slice(1)
    : workbookRel.target

  const wbBytes = parts.get(workbookPath)
  if (!wbBytes) return null

  const workbookDir = dirname(workbookPath)
  const workbookRelsPath = workbookDir
    ? `${workbookDir}/_rels/${workbookPath.slice(workbookDir.length + 1)}.rels`
    : `_rels/${workbookPath}.rels`
  const wbRelsBytes = parts.get(workbookRelsPath)
  const workbookRels = wbRelsBytes ? parseRelationships(decodeUtf8Unchecked(wbRelsBytes)) : []

  const { sheets: sheetInfos, dateSystem } = parseWorkbookXml(decodeUtf8Unchecked(wbBytes), options)
  const targetSheet = resolveTargetSheet(sheetInfos, options?.sheet)
  if (!targetSheet) return null

  const sheetRelMap = new Map<string, string>()
  // A tab that is not a worksheet has no rows. Recognising it here is
  // what separates "nothing to stream" from "the part is missing", which
  // is real damage and still throws. See #499.
  const nonWorksheetRIds = new Set<string>()
  for (const rel of workbookRels) {
    if (matchesRelType(rel.type, REL_WORKSHEET)) {
      sheetRelMap.set(rel.id, resolvePath(workbookDir, rel.target))
    } else if (matchesRelType(rel.type, "chartsheet") || matchesRelType(rel.type, "dialogsheet")) {
      nonWorksheetRIds.add(rel.id)
    }
  }
  const wsPath = sheetRelMap.get(targetSheet.rId)
  if (!wsPath) return null

  // Shared strings — if the workbook references them they MUST already be
  // collected (they precede the worksheet); otherwise we can't resolve
  // string cells while streaming, so bail to the buffered path.
  let sharedStrings: SharedString[] = []
  const ssRel = workbookRels.find((r) => matchesRelType(r.type, REL_SHARED_STRINGS))
  if (ssRel) {
    const ssPath = resolvePath(workbookDir, ssRel.target)
    const ssBytes = parts.get(ssPath)
    if (!ssBytes) return null
    sharedStrings = parseSharedStrings(decodeUtf8Unchecked(ssBytes))
  }

  let parsedStyles: ParsedStyles | null = null
  const stylesRel = workbookRels.find((r) => matchesRelType(r.type, REL_STYLES))
  if (stylesRel) {
    const stylesPath = resolvePath(workbookDir, stylesRel.target)
    const stylesBytes = parts.get(stylesPath)
    if (!stylesBytes) return null
    parsedStyles = parseStyles(decodeUtf8Unchecked(stylesBytes))
  }

  return { wsPath, sharedStrings, parsedStyles, dateSystem }
}

type PrepareResult =
  | {
      mode: "stream"
      wsStream: ReadableStream<Uint8Array>
      meta: ResolvedMeta
      close: () => Promise<void>
    }
  | { mode: "fallback"; data: Uint8Array }

/**
 * Drive a {@link ZipStreamReader} over the input: collect metadata, then
 * stream the target worksheet. Falls back (returns the fully buffered
 * archive) whenever an entry can't be streamed by local header alone, the
 * target can't be resolved in stream order, or the target sheet is absent.
 */
async function prepareStreaming(
  input: ReadableStream<Uint8Array>,
  options?: StreamXlsxOptions,
): Promise<PrepareResult> {
  const zr = new ZipStreamReader(
    input,
    options?.maxDecompressedBytes ?? MAX_DECOMPRESSED_BYTES,
    options?.maxInputBytes ?? MAX_INPUT_BYTES,
  )
  const parts = new Map<string, Uint8Array>()
  const maxInputBytes = options?.maxInputBytes
  let resolved: ResolvedMeta | null = null

  // Anything that escapes this loop abandons the reader mid-archive. Without
  // the close() the source stayed locked forever — the caller could neither
  // retry nor release whatever backs the stream.
  try {
    for (;;) {
      const entry = await zr.nextEntry()
      if (!entry) {
        // Reached the central directory without streaming the target — fall
        // back so the buffered path handles resolution / "sheet not found".
        return { mode: "fallback", data: await zr.drainToBuffer(maxInputBytes) }
      }
      if (!entry.streamable) {
        return { mode: "fallback", data: await zr.drainToBuffer(maxInputBytes) }
      }

      if (isWorksheetEntry(entry.name)) {
        if (!resolved) resolved = resolveFromParts(parts, options)
        if (!resolved) return { mode: "fallback", data: await zr.drainToBuffer(maxInputBytes) }
        if (entry.name === resolved.wsPath) {
          const wsStream = zr.entryStream(entry)
          return { mode: "stream", wsStream, meta: resolved, close: () => zr.close() }
        }
        await zr.skipEntry()
        continue
      }

      if (shouldCollectEntry(entry.name)) {
        parts.set(entry.name, await zr.readEntryBytes(entry))
      } else {
        await zr.skipEntry()
      }
    }
  } catch (err) {
    // A data descriptor the scan could not find, or a boundary that did
    // not hold up when a part was read whole, is a layout this walk cannot
    // follow, not a verdict on the archive: every byte is still in the
    // fallback log, so the buffered reader gets to judge it.
    if (err instanceof DataDescriptorUnresolved) {
      try {
        return { mode: "fallback", data: await zr.drainToBuffer(maxInputBytes) }
      } catch (drainErr) {
        await zr.close()
        throw drainErr
      }
    }
    await zr.close()
    throw err
  }
}

// ── Random-access path ───────────────────────────────────────────────
// The directory says where everything is, so the order the producer
// wrote the parts in does not matter. The resolver is the buffered
// path's own (`resolveFromPackage`), which is what keeps the two
// agreeing on every row, date and error message.

type RandomAccessPlan =
  | { mode: "stream"; zip: RandomAccessZip; meta: ResolvedMeta }
  | { mode: "empty" }
  | { mode: "whole" }

/** A part the random-access reader declines; the file is read whole instead. */
class WholeFileNeeded extends Error {}

async function planRandomAccess(
  source: RandomAccessInput,
  options?: StreamXlsxOptions,
): Promise<RandomAccessPlan> {
  const size = sourceSize(source)
  // An encrypted workbook is an OLE2 container, not a ZIP, and has to be
  // decrypted whole before anything in it can be read.
  if (size >= 8 && isOle2Container(await readRange(source, 0, 8))) return { mode: "whole" }

  const cap = positiveOr(options?.maxInputBytes, MAX_INPUT_BYTES)
  let zip: RandomAccessZip
  try {
    zip = await RandomAccessZip.open(source, {
      maxDecompressedBytes: options?.maxDecompressedBytes,
      maxBufferedBytes: options?.maxInputBytes,
    })
  } catch (err) {
    // A directory this reader cannot make sense of goes to the buffered
    // reader when the file can be held, so the outcome — and the error
    // message, if it is one — is the one a Uint8Array would get. The same
    // applies when cumulative tail+directory charges exceed `cap` on a small
    // file whose full byte size still fits `cap` (`readWhole` accepts it).
    // Other ParseErrors (e.g. a broken RandomAccessInput contract) still propagate.
    if ((err instanceof ZipError || err instanceof BudgetExceededError) && size <= cap) {
      return { mode: "whole" }
    }
    throw err
  }

  const pkg = {
    has: (path: string) => zip.has(path),
    extract: (path: string) => {
      if (!zip.canExtract(path)) throw new WholeFileNeeded()
      return zip.extract(path)
    },
  }
  let meta: ResolvedMeta | null
  try {
    meta = await resolveFromPackage(pkg, options)
  } catch (err) {
    if (err instanceof WholeFileNeeded || (err instanceof BudgetExceededError && size <= cap)) {
      return { mode: "whole" }
    }
    throw err
  }
  if (!meta) return { mode: "empty" }
  if (!zip.canExtract(meta.wsPath)) return { mode: "whole" }
  // Without the native inflater the sheet's compressed body is buffered and
  // charged too. When that would pass the cap but the file itself does not,
  // reading it whole is what a Uint8Array of the same file would get.
  if (!zip.streamFitsBudget(meta.wsPath) && size <= cap) return { mode: "whole" }
  return { mode: "stream", zip, meta }
}

/** Read a random-access source whole, under the same ceiling a stream gets. */
async function readWhole(
  source: RandomAccessInput,
  maxInputBytes: number | undefined,
): Promise<Uint8Array> {
  const size = sourceSize(source)
  const cap = positiveOr(maxInputBytes, MAX_INPUT_BYTES)
  // "Input", not "Input stream": this source is read, not drained.
  if (size > cap) throw inputTooLarge(cap, "Input")
  return readRange(source, 0, size)
}

/**
 * Create an async iterable that yields rows one at a time.
 * Parses shared strings and styles upfront (they're small),
 * then streams worksheet rows via SAX parsing.
 *
 * Input, and what each costs:
 * - {@link RandomAccessInput} (a file handle, a `Blob` via
 *   `randomAccessFromBlob`, ranged HTTP) — the archive's directory is
 *   read from the end, the metadata parts whole, and the worksheet a
 *   bounded window at a time when `DecompressionStream("deflate-raw")`
 *   is available (without it, the compressed worksheet is buffered and
 *   inflated whole under `maxInputBytes`). Directory and parsed metadata
 *   (shared strings, styles) still occupy memory in proportion to their
 *   sizes, while part order, data descriptors and ZIP64 make no
 *   difference. The file is read whole only when it must be: an encrypted
 *   workbook, or an archive this reader declines (see
 *   `RandomAccessZip.canExtract`), either way under `maxInputBytes`.
 * - `ReadableStream<Uint8Array>` — walked front to back by local header.
 *   Streams when every part the sheet needs comes before it; otherwise
 *   the stream is buffered (under `maxInputBytes`) and read as below.
 * - `Uint8Array` / `ArrayBuffer` — already in memory; the worksheet is
 *   still decompressed and parsed as a stream.
 *
 * Honored {@link ReadOptions} fields:
 * - `sheet` — target sheet (number index or name). Default: first sheet.
 * - `dateSystem` — `"1900"` / `"1904"` / `"auto"`. Default: auto-detect.
 * - `dates` — `"serial"` yields date-formatted numbers as the serial
 *   rather than a `Date`. Default: `"date"`.
 * - `range` — A1-style range filter (e.g. `"B2:D10"`). Rows outside the
 *   row span are skipped; cells outside the column span are nulled out.
 *   Parsing stops once a row past the end-row is observed.
 * - `maxRows` — caps the number of rows yielded. Once the cap is hit the
 *   underlying ZIP/SAX stream is cancelled so no further work is done.
 * - `cellTypes` — adds `types` and `formulaResultTypes` to each row,
 *   holding what `readXlsx` reports as `Cell.type` and
 *   `Cell.formulaResultType` for the same cell.
 * - `maxInputBytes`, `maxDecompressedBytes` — as for the buffered readers.
 *   `maxTotalCells` does not apply: nothing here builds a grid.
 *
 * A row with no cell `readXlsx` would count — a `<row>` of style-only
 * cells, or of none — is not yielded and does not count toward `maxRows`;
 * `index` stays the row's own, so a gap is the signal.
 */
export async function* streamXlsxRows(
  input: Uint8Array | ArrayBuffer | ReadableStream<Uint8Array> | RandomAccessInput,
  options?: StreamXlsxOptions,
): AsyncGenerator<StreamRow, void, undefined> {
  // Checked before any input is touched. A forward stream hands its reader
  // to the worksheet parser, and only that parser's cleanup releases it, so
  // a bad range found after the handoff would leave the caller's stream
  // locked.
  const range = options?.range ? parseRangeFilter(options.range) : undefined

  // Normalize input to Uint8Array for ZIP central directory parsing.
  let data: Uint8Array
  if (input instanceof Uint8Array) {
    data = input
  } else if (input instanceof ArrayBuffer) {
    data = new Uint8Array(input)
  } else if (isRandomAccessInput(input)) {
    const plan = await planRandomAccess(input, options)
    if (plan.mode === "stream") {
      yield* streamResolved(plan.zip.extractStream(plan.meta.wsPath), plan.meta, range, options)
      return
    }
    if (plan.mode === "empty") return
    data = await readWhole(input, options?.maxInputBytes)
  } else {
    // ReadableStream — attempt true streaming (parse ZIP local headers as
    // bytes arrive, pipe the target worksheet straight into the SAX parser
    // without buffering the whole archive). Falls back to buffering only
    // when the archive's structure rules out single-pass streaming.
    const prep = await prepareStreaming(input, options)
    if (prep.mode === "stream") {
      yield* streamResolved(prep.wsStream, prep.meta, range, options, prep.close)
      return
    }
    data = prep.data
  }

  // Password-protected workbooks arrive as an OLE2/CFB envelope (a stream
  // input falls back to a buffer in prepareStreaming, so we always have
  // the full bytes here). Decrypt with a password, else fail fast with a
  // typed `EncryptedFileError`. The decrypted package is a plain ZIP read
  // via the buffered path below (one-pass streaming of encrypted input
  // isn't possible — the whole package must be decrypted first).
  if (isOle2Container(data)) {
    if (options?.password) {
      data = await decryptAgile(data, options.password, options.maxSpinCount)
    } else {
      throw new EncryptedFileError("xlsx")
    }
  }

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

  const resolved = await resolveFromPackage(zip, options)
  if (resolved) yield* streamResolved(zip.extractStream(resolved.wsPath), resolved, range, options)
}

/**
 * What the resolver needs from an archive: `ZipReader` over a buffer,
 * `RandomAccessZip` over a seekable source. Both have the directory in
 * hand, so unlike the local-header walk in `prepareStreaming` they can
 * look any part up by name.
 */
interface PackageReader {
  has(path: string): boolean
  extract(path: string): Promise<Uint8Array>
}

/**
 * Resolve the target worksheet and read everything it depends on, from an
 * archive whose directory is known. Returns null when there is nothing to
 * stream: no such sheet, or a tab that is not a worksheet.
 */
async function resolveFromPackage(
  zip: PackageReader,
  options?: StreamXlsxOptions,
): Promise<ResolvedMeta | null> {
  // 2. Validate content types
  if (!zip.has("[Content_Types].xml")) {
    throw new ParseError("Invalid XLSX: missing [Content_Types].xml")
  }
  const contentTypesXml = decodeUtf8Unchecked(await zip.extract("[Content_Types].xml"))
  parseContentTypes(contentTypesXml)

  // 3. Parse _rels/.rels to find the workbook path
  if (!zip.has("_rels/.rels")) {
    throw new ParseError("Invalid XLSX: missing _rels/.rels")
  }
  const rootRelsXml = decodeUtf8Unchecked(await zip.extract("_rels/.rels"))
  const rootRels = parseRelationships(rootRelsXml)
  const workbookRel = rootRels.find((r) => matchesRelType(r.type, REL_WORKBOOK))
  if (!workbookRel) {
    throw new ParseError("Invalid XLSX: cannot find workbook relationship in _rels/.rels")
  }

  const workbookPath = workbookRel.target.startsWith("/")
    ? workbookRel.target.slice(1)
    : workbookRel.target

  // 4. Parse workbook relationships
  const workbookDir = dirname(workbookPath)
  const workbookRelsPath = workbookDir
    ? `${workbookDir}/_rels/${workbookPath.slice(workbookDir.length + 1)}.rels`
    : `_rels/${workbookPath}.rels`

  let workbookRels: Relationship[] = []
  if (zip.has(workbookRelsPath)) {
    const wbRelsXml = decodeUtf8Unchecked(await zip.extract(workbookRelsPath))
    workbookRels = parseRelationships(wbRelsXml)
  }

  // 5. Parse workbook XML for sheet names and date system
  if (!zip.has(workbookPath)) {
    throw new ParseError(`Invalid XLSX: missing workbook at ${workbookPath}`)
  }
  const workbookXml = decodeUtf8Unchecked(await zip.extract(workbookPath))
  const { sheets: sheetInfos, dateSystem } = parseWorkbookXml(workbookXml, options)

  // 6. Parse shared strings (small, needed for cell resolution)
  let sharedStrings: SharedString[] = []
  const ssRel = workbookRels.find((r) => matchesRelType(r.type, REL_SHARED_STRINGS))
  if (ssRel) {
    const ssPath = resolvePath(workbookDir, ssRel.target)
    if (zip.has(ssPath)) {
      const ssXml = decodeUtf8Unchecked(await zip.extract(ssPath))
      sharedStrings = parseSharedStrings(ssXml)
    }
  }

  // 7. Parse styles (needed for date detection)
  let parsedStyles: ParsedStyles | null = null
  const stylesRel = workbookRels.find((r) => matchesRelType(r.type, REL_STYLES))
  if (stylesRel) {
    const stylesPath = resolvePath(workbookDir, stylesRel.target)
    if (zip.has(stylesPath)) {
      const stylesXml = decodeUtf8Unchecked(await zip.extract(stylesPath))
      parsedStyles = parseStyles(stylesXml)
    }
  }

  // 8. Build rId → worksheet path map
  const sheetRelMap = new Map<string, string>()
  // A tab that is not a worksheet has no rows. Recognising it here is
  // what separates "nothing to stream" from "the part is missing", which
  // is real damage and still throws. See #499.
  const nonWorksheetRIds = new Set<string>()
  for (const rel of workbookRels) {
    if (matchesRelType(rel.type, REL_WORKSHEET)) {
      sheetRelMap.set(rel.id, resolvePath(workbookDir, rel.target))
    } else if (matchesRelType(rel.type, "chartsheet") || matchesRelType(rel.type, "dialogsheet")) {
      nonWorksheetRIds.add(rel.id)
    }
  }

  // 9. Resolve the target sheet
  const targetSheet = resolveTargetSheet(sheetInfos, options?.sheet)
  if (!targetSheet) {
    return null // No matching sheet — yield nothing
  }

  if (nonWorksheetRIds.has(targetSheet.rId)) return null

  const wsPath = sheetRelMap.get(targetSheet.rId)
  if (!wsPath || !zip.has(wsPath)) {
    throw new ParseError(`Invalid XLSX: missing worksheet file for sheet "${targetSheet.name}"`)
  }

  return { wsPath, sharedStrings, parsedStyles, dateSystem }
}

/**
 * Stream the resolved worksheet's rows. `range` and `maxRows` mirror the
 * batch-reader semantics: range filters both rows (skip outside) and
 * cells (mask outside columns), maxRows caps the number of yielded rows.
 * Both stop pulling from the worksheet stream as soon as no more rows can
 * be emitted.
 */
function streamResolved(
  wsStream: ReadableStream<Uint8Array>,
  meta: ResolvedMeta,
  rangeFilter: RangeFilter | undefined,
  options?: StreamXlsxOptions,
  onClose?: () => Promise<void>,
): AsyncGenerator<StreamRow, void, undefined> {
  const maxRowsLimit =
    typeof options?.maxRows === "number" && options.maxRows > 0 ? options.maxRows : 0
  return parseWorksheetRowsStreaming(
    wsStream,
    meta.sharedStrings,
    meta.parsedStyles,
    meta.dateSystem,
    options?.dates,
    {
      range: rangeFilter,
      maxRows: maxRowsLimit > 0 ? maxRowsLimit : undefined,
      cellTypes: options?.cellTypes,
    },
    onClose,
  )
}
