// ── Streaming ODS Reader ─────────────────────────────────────────────
// Yields rows one at a time from an ODS file via SAX parsing.

import type { CellValue, ReadInput, StreamRow } from "../_types"
import { ParseError, ZipError } from "../errors"
import { assertNotEncrypted, readInputToUint8Array } from "../_input"
import { ZipStreamReader } from "../zip/stream-reader"
import { ZipReader } from "../zip/reader"
import type { XmlElement } from "../xml/parser"
import { decodeOdsCell } from "./cell-decoder"
import { createContentParser, extractTextAndHyperlink } from "./content"
import { MAX_COL_INDEX, MAX_ROW_INDEX } from "../limits"

// ── Helpers ──────────────────────────────────────────────────────────

/**
 * Options for {@link streamOdsRows}.
 *
 * It previously took none at all, so `maxRows` on a huge file meant
 * draining the whole thing and counting yourself.
 */
export interface OdsStreamReadOptions {
  /**
   * Restrict streaming to these sheets, by 0-based index or by name.
   * Rows from other sheets are skipped.
   */
  sheets?: Array<number | string>
  /** Stop after this many rows across all streamed sheets. */
  maxRows?: number
  /** Maximum bytes buffered from a sequential source before content.xml or on fallback. */
  maxInputBytes?: number
  /**
   * Zip-bomb ceiling for any one entry; see `ReadOptions.maxDecompressedBytes`.
   * Default: 2 GiB ({@link MAX_DECOMPRESSED_BYTES}).
   */
  maxDecompressedBytes?: number
}

// ── Row parser via SAX ──────────────────────────────────────────────

/**
 * @deprecated Use {@link StreamRow}. Kept as an alias because it was the
 * element type of a public async generator; the two shapes were
 * identical apart from `sheetIndex` now being optional.
 */
export type OdsStreamRow = StreamRow

const isTable = (child: XmlElement | string): boolean =>
  typeof child !== "string" && child.local === "table"

function rowValues(row: XmlElement): CellValue[] {
  const values: CellValue[] = []
  // Calc can pad every row to the last column. Materialize only the holes
  // that precede an actual value.
  let pendingNulls = 0
  for (const cell of row.children) {
    if (typeof cell === "string") continue
    const covered = cell.local === "covered-table-cell"
    if (!covered && cell.local !== "table-cell") continue
    const repeat = Math.min(
      Number(cell.attrs["table:number-columns-repeated"] ?? "1"),
      MAX_COL_INDEX + 1,
    )
    const value = covered ? null : decodeOdsCell(cell.attrs, extractTextAndHyperlink(cell).text)
    if (value === null) pendingNulls += repeat > 0 ? Math.ceil(repeat) : 0
    else {
      for (; pendingNulls > 0; pendingNulls--) values.push(null)
      for (let i = 0; i < repeat; i++)
        values.push(i && value instanceof Date ? new Date(value) : value)
    }
  }
  return values
}

async function* parseContentRows(
  stream: ReadableStream<Uint8Array>,
  options?: OdsStreamReadOptions,
): AsyncGenerator<StreamRow, void, undefined> {
  // Native inflation and STORE can hand us very different chunk sizes.
  // Limit synchronous work and pending row runs independently of either.
  const fragmentBytes = 8192
  const completedRows: Array<{
    index: number
    sheetIndex: number
    values: CellValue[]
    repeat: number
  }> = []
  const wanted = options?.sheets?.length ? new Set(options.sheets) : undefined
  const maxRows = options?.maxRows ?? 0
  let emitted = 0
  let table: XmlElement | undefined
  let sheetIndex = -1
  let selected = false
  let currentRowIndex = -1

  const parser = createContentParser((row, at, spreadsheet) => {
    if (at !== table) {
      table = at
      // The table being read is the last one the spreadsheet holds so far.
      sheetIndex = spreadsheet.children.filter(isTable).length - 1
      selected =
        !wanted ||
        wanted.has(sheetIndex) ||
        wanted.has(table.attrs["table:name"] ?? `Sheet${sheetIndex + 1}`)
      currentRowIndex = -1
    }
    if (!selected) return

    // Clamp against a hostile huge number-rows-repeated on a row.
    const repeat = Math.min(
      Number(row.attrs["table:number-rows-repeated"] ?? "1"),
      MAX_ROW_INDEX + 1,
    )
    const values = rowValues(row)
    // Keep each repeat as a run. Expand only on consumer demand,
    // including when maxRows stops in the middle of a run.
    if (values.length > 0) {
      completedRows.push({ index: currentRowIndex + 1, sheetIndex, values, repeat })
    }
    currentRowIndex += repeat
  })
  const feed = parser.feed

  const reader = stream.getReader()
  try {
    for (;;) {
      const { value, done } = await reader.read()
      if (done) break
      for (let at = 0; at < value.length; at += fragmentBytes) {
        feed(value.subarray(at, at + fragmentBytes))
        for (const run of completedRows) {
          const hasDates = run.repeat > 1 && run.values.some((v) => v instanceof Date)
          for (let r = 0; r < run.repeat; r++) {
            // Callers can mutate the array before asking for the next row.
            const values =
              r + 1 === run.repeat
                ? run.values
                : hasDates
                  ? run.values.map((v) => (v instanceof Date ? new Date(v) : v))
                  : run.values.slice()
            yield { index: run.index + r, sheetIndex: run.sheetIndex, values }
            if (maxRows > 0 && ++emitted >= maxRows) return
          }
        }
        completedRows.length = 0
      }
    }
    feed()
    parser.finish()
  } finally {
    await reader.cancel().catch(() => {})
    reader.releaseLock()
  }
}

// ── Main streaming reader ───────────────────────────────────────────

/**
 * Create an async iterable that yields rows one at a time from an ODS file.
 * Unzips and parses content.xml with SAX, yielding rows as they are parsed.
 * Consume to completion to verify the checksum and detect errors in the tail.
 */
export async function* streamOdsRows(
  input: ReadInput,
  options?: OdsStreamReadOptions,
): AsyncGenerator<StreamRow, void, undefined> {
  let data: Uint8Array
  if (input instanceof ReadableStream) {
    const reader = new ZipStreamReader(input, options?.maxDecompressedBytes, options?.maxInputBytes)
    try {
      // A regular ODS archive starts with mimetype. Once content.xml is
      // reachable we no longer need the prefix or any following images.
      let hasMimeType = false
      for (;;) {
        const part = await reader.nextEntry()
        if (!part?.streamable) break
        if (part.name === "content.xml") {
          if (!hasMimeType) break
          const content = reader.entryStream(part)
          yield* parseContentRows(content, options)
          return
        }
        if (part.name === "mimetype") hasMimeType = true
        await reader.skipEntry()
      }
      data = await reader.drainToBuffer()
    } finally {
      await reader.close()
    }
  } else {
    data = await readInputToUint8Array(input, options?.maxInputBytes)
  }

  // Detect password-protected ODF workbooks (OLE2/CFB envelope) up
  // front so streamers fail fast with a typed `EncryptedFileError`
  // instead of a generic ZIP ParseError. Decryption is tracked in #156.
  assertNotEncrypted(data, "ods")

  // 1. Open ZIP archive
  let zip: ZipReader
  try {
    zip = new ZipReader(data, options?.maxDecompressedBytes)
  } catch (err) {
    if (err instanceof ZipError) throw err
    throw new ParseError("Failed to open ODS file: not a valid ZIP archive", undefined, {
      cause: err,
    })
  }

  // 2. Validate mimetype
  if (!zip.has("mimetype")) {
    throw new ParseError("Invalid ODS: missing 'mimetype' entry.")
  }

  // 3. Parse content.xml
  if (!zip.has("content.xml")) {
    throw new ParseError("Invalid ODS: missing content.xml")
  }
  yield* parseContentRows(zip.extractStream("content.xml", { verifyCrc: true }), options)
}
