// ── Streaming XLSX Reader ────────────────────────────────────────────
// Yields rows one at a time from an XLSX file via SAX parsing.
// Parses shared strings and styles upfront, then streams
// worksheet rows without buffering the entire sheet in memory.

import type { RichTextRun, ReadOptions, StreamRow } from "../_types"
import type { SharedString } from "./shared-strings"
import type { ParsedStyles } from "./styles"
import { decodePart } from "../_decode"
import { EncryptedFileError, ParseError } from "../errors"
import { MAX_COL_INDEX } from "../limits"
import { isOle2Container } from "../_input"
import { decryptAgile } from "./crypto/agile"
import { ZipStreamReader } from "../zip/stream-reader"
import { openWorkbook, workbookPaths, sheetPaths, parseWorkbookXml } from "./workbook-reader"
import { parseSaxStream, decodeOoxmlEscapes } from "../xml/parser"
import { parseContentTypes } from "./content-types"
import { matchesRelType, parseRelationships, resolvePath } from "./relationships"
import { parseSharedStringsStream } from "./shared-strings"
import { parseStyles } from "./styles"
import { cellCarriesData, parseCellRef } from "./worksheet"
import { CellDecoder } from "./cell-decoder"
import { parseRangeFilter, resolveTargetSheet, type RangeFilter } from "../_stream-rows"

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

// ── Worksheet SAX handlers (shared between sync and streaming paths) ─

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
  row: StreamRow
  maxCol: number
  cellType: string
  cellStyleIndex: number
  cellValueText: string
  /** Whether the current cell has a `<v>`: a `t="str"` formula without one has no cached result. See #649. */
  cellHasValue: boolean
  inlineText: string
  inlineRichTextParts: RichTextRun[]
  currentRunText: string
  /** Implicit column counter for cells without r attribute */
  implicitCol: number
  /** Whether the current cell has a formula: `<f>` text, or a shared-formula `<f/>` with an `si`. */
  cellHasFormula: boolean
  /** Whether rows carry `types` and `formulaResultTypes`. */
  withTypes: boolean
  hasContent: boolean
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
    row: { index: -1, values: [] },
    maxCol: -1,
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
    hasContent: false,
  }
}

// Fill holes only once, directly in the arrays returned to the caller.
// A range masks columns but keeps the original width and column indices.
function padRow(row: StreamRow, col: number): void {
  while (row.values.length <= col) row.values.push(null)
  if (row.types && row.formulaResultTypes) {
    while (row.types.length <= col) {
      row.types.push("empty")
      row.formulaResultTypes.push(undefined)
    }
  }
}

function handleOpenTag(
  tag: string,
  attrs: Record<string, string>,
  s: RowSaxState,
  range: RangeFilter | undefined,
): void {
  const local = tag.includes(":") ? tag.slice(tag.indexOf(":") + 1) : tag

  switch (local) {
    case "sheetData":
      s.inSheetData = true
      break
    case "row":
      if (s.inSheetData) {
        s.inRow = true
        s.currentRowIndex = attrs["r"] ? Number(attrs["r"]) - 1 : s.currentRowIndex + 1
        s.row = { index: s.currentRowIndex, values: [] }
        if (s.withTypes) {
          s.row.types = []
          s.row.formulaResultTypes = []
        }
        s.hasContent = false
        s.maxCol = -1
        s.implicitCol = 0
      }
      break
    case "c":
      if (s.inRow) {
        const col = attrs["r"] ? parseCellRef(attrs["r"]).col : s.implicitCol
        // Check before padding, even for masked cells (#363).
        if (col > MAX_COL_INDEX) {
          throw new ParseError(
            `Cell column ${col} is outside the supported sheet bounds (max ${MAX_COL_INDEX + 1})`,
          )
        }
        s.implicitCol = col + 1
        if (col > s.maxCol) s.maxCol = col
        if (
          range &&
          (s.currentRowIndex < range.startRow ||
            s.currentRowIndex > range.endRow ||
            col < range.startCol ||
            col > range.endCol)
        )
          break
        s.inCell = true
        s.cellType = attrs["t"] ?? ""
        s.cellStyleIndex = attrs["s"] ? Number(attrs["s"]) : -1
        s.cellValueText = ""
        s.cellHasValue = false
        s.inlineText = ""
        s.inlineRichTextParts.length = 0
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
        if (attrs["t"] === "dataTable" || (attrs["t"] === "shared" && Number(attrs["si"]) >= 0))
          s.cellHasFormula = true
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
function handleCloseTag(tag: string, s: RowSaxState, decoder: CellDecoder): StreamRow | null {
  const local = tag.includes(":") ? tag.slice(tag.indexOf(":") + 1) : tag

  switch (local) {
    case "sheetData":
      s.inSheetData = false
      break
    case "row":
      if (s.inRow) {
        s.inRow = false
        return s.row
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
          decoder.styles,
        )
        const col = s.implicitCol - 1
        const row = s.row
        // Preserve the last cell at a duplicate coordinate even if it is blank.
        if (carries || col < row.values.length) {
          padRow(row, col)
          row.values[col] = carries
            ? decoder.decode(
                s.cellType,
                s.cellStyleIndex,
                s.cellValueText,
                s.cellHasValue,
                s.cellHasFormula,
                s.inlineText,
                s.inlineRichTextParts,
              )
            : null
          if (row.types && row.formulaResultTypes) {
            row.types[col] = carries ? decoder.type : "empty"
            row.formulaResultTypes[col] = carries ? decoder.resultType : undefined
          }
          if (carries) s.hasContent = true
        }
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
        s.inlineRichTextParts.push({ text: decodeOoxmlEscapes(s.currentRunText) })
        s.inInlineR = false
      }
      break
  }
  return null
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
): AsyncGenerator<StreamRow, void, undefined> {
  const range = filters.range
  if (range && range.endCol > MAX_COL_INDEX) {
    await stream.cancel().catch(() => {})
    throw new ParseError("Range exceeds the supported sheet width")
  }

  const decoder = new CellDecoder(sharedStrings, styles, dateSystem, dates)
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

  // Wrap the source reader so we can short-circuit chunk pulls (and cancel
  // the underlying ZIP/decompression stream) once a stop condition fires.
  // We hold the source reader exclusively here so that calling
  // `cancel(reason)` propagates without conflicting with locks.
  const sourceReader = stream.getReader()
  const cancelSource = (reason?: unknown): void => {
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
  const parsePromiseRaw = parseSaxStream(cancellable, {
    onOpenTag(tag, attrs) {
      if (aborted) return
      handleOpenTag(tag, attrs, s, range)
    },
    onText(text) {
      if (aborted) return
      handleText(text, s)
    },
    onCloseTag(tag) {
      if (aborted) return
      const row = handleCloseTag(tag, s, decoder)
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
        if (!s.hasContent) return
        padRow(row, Math.max(s.maxCol, range?.endCol ?? -1))
        pendingRows.push(row)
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
  }

  await parsePromise
  // A parse failure used to be swallowed here, so a malformed sheet
  // looked like a short-but-successful read. Cancellation is different:
  // when we stopped the source ourselves for maxRows/range, whatever the
  // parser reports on the way down is expected, not an error.
  if (parseFailed && !stoppedEarly) throw parseError
}

// ── Main streaming reader ───────────────────────────────────────────

/**
 * Create an async iterable that yields rows one at a time.
 * Parses shared strings and styles upfront (they're small),
 * then streams worksheet rows via SAX parsing.
 *
 * Accepts Uint8Array, ArrayBuffer, or ReadableStream<Uint8Array>.
 * For ReadableStream input, the stream is buffered to read the ZIP
 * central directory, then the worksheet entry is stream-decompressed
 * and piped through the SAX parser in chunks.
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
 *
 * A row with no cell `readXlsx` would count — a `<row>` of style-only
 * cells, or of none — is not yielded and does not count toward `maxRows`;
 * `index` stays the row's own, so a gap is the signal.
 */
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
  return /^xl\/(workbook|styles)\.xml$/i.test(name)
}

/**
 * Resolve the target worksheet path + shared strings + styles + date
 * system purely from the collected metadata map. Returns null when a
 * needed part hasn't been seen yet (so the caller must fall back to the
 * random-access reader) or the target sheet doesn't exist.
 */
async function resolveFromParts(
  parts: Map<string, Uint8Array>,
  tables: Map<string, () => ReadableStream<Uint8Array>>,
  options?: ReadOptions & { sheet?: number | string },
): Promise<ResolvedMeta | null> {
  const ct = parts.get("[Content_Types].xml")
  const rootRelsBytes = parts.get("_rels/.rels")
  if (!ct || !rootRelsBytes) return null
  parseContentTypes(decodePart(ct, "[Content_Types].xml"))

  const paths = workbookPaths(decodePart(rootRelsBytes, "_rels/.rels"))
  if (!paths) return null
  const { workbookPath, workbookDir, workbookRelsPath } = paths
  const wbBytes = parts.get(workbookPath)
  if (!wbBytes) return null
  const wbRelsBytes = parts.get(workbookRelsPath)
  const workbookRels = wbRelsBytes
    ? parseRelationships(decodePart(wbRelsBytes, workbookRelsPath))
    : []

  const { sheets: sheetInfos, dateSystem } = parseWorkbookXml(
    decodePart(wbBytes, workbookPath),
    options,
  )
  const targetSheet = resolveTargetSheet(sheetInfos, options?.sheet)
  if (!targetSheet) return null

  const { sheetRelMap } = sheetPaths(workbookDir, workbookRels)
  const wsPath = sheetRelMap.get(targetSheet.rId)
  if (!wsPath) return null

  // Shared strings — if the workbook references them they MUST already be
  // collected (they precede the worksheet); otherwise we can't resolve
  // string cells while streaming, so bail to the buffered path.
  let sharedStrings: SharedString[] = []
  const ssRel = workbookRels.find((r) => matchesRelType(r.type, "sharedStrings"))
  if (ssRel) {
    const ssPath = resolvePath(workbookDir, ssRel.target)
    const open = tables.get(ssPath)
    if (!open) return null
    sharedStrings = await parseSharedStringsStream(open())
  }

  let parsedStyles: ParsedStyles | null = null
  const stylesRel = workbookRels.find((r) => matchesRelType(r.type, "styles"))
  if (stylesRel) {
    const stylesPath = resolvePath(workbookDir, stylesRel.target)
    const stylesBytes = parts.get(stylesPath)
    if (!stylesBytes) return null
    parsedStyles = parseStyles(decodePart(stylesBytes, stylesPath))
  }

  return { wsPath, sharedStrings, parsedStyles, dateSystem }
}

type PrepareResult =
  | {
      mode: "stream"
      zr: ZipStreamReader
      wsStream: ReadableStream<Uint8Array>
      meta: ResolvedMeta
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
  options?: ReadOptions & { sheet?: number | string },
): Promise<PrepareResult> {
  const zr = new ZipStreamReader(input, options?.maxDecompressedBytes)
  const tables = new Map<string, () => ReadableStream<Uint8Array>>()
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
        if (!resolved) {
          resolved = await resolveFromParts(parts, tables, options)
          tables.clear()
        }
        if (!resolved) return { mode: "fallback", data: await zr.drainToBuffer(maxInputBytes) }
        if (entry.name === resolved.wsPath) {
          const wsStream = zr.entryStream(entry)
          return { mode: "stream", zr, wsStream, meta: resolved }
        }
        await zr.skipEntry()
        continue
      }

      if (/^xl\/sharedStrings\.xml$/i.test(entry.name)) {
        tables.set(entry.name, await zr.deferEntry(entry))
      } else if (shouldCollectEntry(entry.name)) {
        parts.set(entry.name, await zr.readEntryBytes(entry))
      } else {
        await zr.skipEntry()
      }
    }
  } catch (err) {
    await zr.close()
    throw err
  }
}

export async function* streamXlsxRows(
  input: Uint8Array | ArrayBuffer | ReadableStream<Uint8Array>,
  options?: StreamXlsxOptions,
): AsyncGenerator<StreamRow, void, undefined> {
  // Normalize input to Uint8Array for ZIP central directory parsing.
  let data: Uint8Array
  if (input instanceof Uint8Array) {
    data = input
  } else if (input instanceof ArrayBuffer) {
    data = new Uint8Array(input)
  } else {
    // ReadableStream — attempt true streaming (parse ZIP local headers as
    // bytes arrive, pipe the target worksheet straight into the SAX parser
    // without buffering the whole archive). Falls back to buffering only
    // when the archive's structure rules out single-pass streaming.
    const prep = await prepareStreaming(input, options)
    if (prep.mode === "stream") {
      try {
        let rangeFilter: RangeFilter | undefined
        if (options?.range) rangeFilter = parseRangeFilter(options.range)
        const maxRowsLimit =
          typeof options?.maxRows === "number" && options.maxRows > 0 ? options.maxRows : 0
        yield* parseWorksheetRowsStreaming(
          prep.wsStream,
          prep.meta.sharedStrings,
          prep.meta.parsedStyles,
          prep.meta.dateSystem,
          options?.dates,
          {
            range: rangeFilter,
            maxRows: maxRowsLimit > 0 ? maxRowsLimit : undefined,
            cellTypes: options?.cellTypes,
          },
        )
        return
      } finally {
        await prep.zr.close()
      }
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

  const {
    zip,
    sheets: sheetInfos,
    dateSystem,
    sharedStrings,
    parsedStyles,
    sheetRelMap,
    nonWorksheetKinds,
  } = await openWorkbook(data, options)

  // 9. Resolve the target sheet
  const targetSheet = resolveTargetSheet(sheetInfos, options?.sheet)
  if (!targetSheet) {
    return // No matching sheet — yield nothing
  }

  if (nonWorksheetKinds.has(targetSheet.rId)) return

  const wsPath = sheetRelMap.get(targetSheet.rId)
  if (!wsPath || !zip.has(wsPath)) {
    throw new ParseError(`Invalid XLSX: missing worksheet file for sheet "${targetSheet.name}"`)
  }

  // 10. Build optional row/cell filters from ReadOptions.
  // `range` and `maxRows` mirror the batch-reader semantics: range filters
  // both rows (skip outside) and cells (mask outside columns), maxRows
  // caps the number of yielded rows. Both stop pulling from the worksheet
  // stream as soon as no more rows can be emitted.
  let rangeFilter: RangeFilter | undefined
  if (options?.range) {
    rangeFilter = parseRangeFilter(options.range)
  }
  const maxRowsLimit =
    typeof options?.maxRows === "number" && options.maxRows > 0 ? options.maxRows : 0

  // 11. Stream worksheet rows
  // Use streaming decompression: pipe ZIP entry through DecompressionStream
  // directly into the SAX parser, yielding rows as they complete.
  const wsStream = zip.extractStream(wsPath)
  yield* parseWorksheetRowsStreaming(
    wsStream,
    sharedStrings,
    parsedStyles,
    dateSystem,
    options?.dates,
    {
      range: rangeFilter,
      maxRows: maxRowsLimit > 0 ? maxRowsLimit : undefined,
      cellTypes: options?.cellTypes,
    },
  )
}
