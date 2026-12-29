// ── Streaming ODS Reader ─────────────────────────────────────────────
// Yields rows one at a time from an ODS file via SAX parsing.

import type { CellValue, ReadInput, StreamRow } from "../_types"
import { ParseError, XmlError, ZipError } from "../errors"
import { assertNotEncrypted, readInputToUint8Array } from "../_input"
import { ZipStreamReader } from "../zip/stream-reader"
import { ZipReader } from "../zip/reader"
import { createSaxDecoder, type SaxHandlers } from "../xml/parser"
import { clampRepeat, decodeOdsCell } from "./cell-decoder"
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
  const tags: string[] = []

  let inBody = false
  let spreadsheetDepth = 0
  let skippedTableDepth = 0
  let inTable = false
  let inRow = false
  let inCell = false
  let inP = false
  let cellDepth = 0

  let sheetIndex = -1
  let currentRowIndex = -1
  let cellRepeat = 1
  let rowRepeat = 1
  let currentCells: CellValue[] = []
  let pendingNulls = 0
  let cellText = ""
  /**
   * How many `<text:p>` this cell has opened.
   *
   * The batch reader builds a cell's text as
   * `paragraphs.map(collectText).join("\n")`, so consecutive paragraphs
   * are separated by a newline. Streaming has no array to join — the
   * text accumulates as it arrives — so the separator has to be written
   * when the *second* and later paragraphs open. A count rather than a
   * "is cellText empty" test, because an empty paragraph is still a
   * line: `join("\n")` over `["a", "", "b"]` is `"a\n\nb"`.
   */
  let cellParagraphs = 0
  let cellAttrs: Record<string, string> = {}

  const handlers: SaxHandlers = {
    onOpenTag(tag, attrs) {
      tags.push(tag)
      if (skippedTableDepth) return
      const local = tag.includes(":") ? tag.slice(tag.indexOf(":") + 1) : tag

      switch (local) {
        case "body":
          inBody = true
          break
        case "spreadsheet":
          if (inBody) spreadsheetDepth = tags.length
          break
        case "table":
          // An embedded chart can have its own data table. Only direct
          // children of office:spreadsheet count toward sheet indices.
          if (!spreadsheetDepth || tags.length !== spreadsheetDepth + 1) {
            skippedTableDepth = tags.length
          } else {
            sheetIndex++
            inTable =
              !wanted ||
              wanted.has(sheetIndex) ||
              wanted.has(attrs["table:name"] ?? `Sheet${sheetIndex + 1}`)
            if (!inTable) skippedTableDepth = tags.length
            currentRowIndex = -1
          }
          break
        case "table-row":
          if (inTable) {
            inRow = true
            // Clamp against a hostile huge number-rows-repeated on a row.
            rowRepeat = Math.min(
              Number(attrs["table:number-rows-repeated"] ?? "1"),
              MAX_ROW_INDEX + 1,
            )
            currentCells = []
            pendingNulls = 0
          }
          break
        case "table-cell":
          if (inRow) {
            inCell = true
            cellRepeat = Math.min(
              Number(attrs["table:number-columns-repeated"] ?? "1"),
              MAX_COL_INDEX + 1,
            )
            cellText = ""
            cellParagraphs = 0
            cellAttrs = attrs
            cellDepth = tags.length
          }
          break
        case "covered-table-cell":
          if (inRow) {
            const repeat = Math.min(
              Number(attrs["table:number-columns-repeated"] ?? "1"),
              MAX_COL_INDEX + 1,
            )
            pendingNulls += repeat > 0 ? Math.ceil(repeat) : 0
          }
          break
        case "p":
          // Only direct paragraphs belong to the cell. Drawings and
          // annotations can contain their own paragraphs.
          if (inCell && tags.length === cellDepth + 1) {
            // A cell's paragraphs are its lines. The batch reader joins
            // them with "\n"; here the newline goes in as each paragraph
            // after the first opens. Without it a two-paragraph cell —
            // which is how SheetJS and LibreOffice spell a line break,
            // where hucre spells it `<text:line-break/>` — came back with
            // the lines run together. See #464.
            if (cellParagraphs > 0) cellText += "\n"
            cellParagraphs++
            inP = true
          }
          break
        // Text content special elements — mirror collectText() in reader.ts so
        // the streaming and batch readers return the same string for a cell.
        case "s":
          if (inP && inCell) {
            cellText += " ".repeat(clampRepeat(attrs["text:c"]))
          }
          break
        case "line-break":
          if (inP && inCell) cellText += "\n"
          break
        case "tab":
          if (inP && inCell) cellText += "\t"
          break
      }
    },

    onText(text) {
      if (!skippedTableDepth && inP && inCell) {
        cellText += text
      }
    },

    onCloseTag(tag) {
      const expected = tags.pop()
      if (tag !== expected) throw new XmlError(`Unexpected closing tag </${tag}>`)
      if (skippedTableDepth) {
        if (tags.length < skippedTableDepth) skippedTableDepth = 0
        return
      }

      const local = tag.includes(":") ? tag.slice(tag.indexOf(":") + 1) : tag

      switch (local) {
        case "p":
          if (tags.length === cellDepth) inP = false
          break
        case "table-cell":
          if (inCell) {
            const value = decodeOdsCell(cellAttrs, cellText)
            // Calc can pad every row to the last column. Materialize
            // only the holes that precede an actual value.
            if (value === null) pendingNulls += cellRepeat > 0 ? Math.ceil(cellRepeat) : 0
            else {
              for (let i = 0; i < pendingNulls; i++) currentCells.push(null)
              pendingNulls = 0
              for (let i = 0; i < cellRepeat; i++)
                currentCells.push(i && value instanceof Date ? new Date(value) : value)
            }
            inCell = false
          }
          break
        case "table-row":
          if (inRow) {
            // Keep each repeat as a run. Expand only on consumer demand,
            // including when maxRows stops in the middle of a run.
            if (currentCells.length > 0) {
              completedRows.push({
                index: currentRowIndex + 1,
                sheetIndex,
                values: currentCells,
                repeat: rowRepeat,
              })
            }
            currentRowIndex += rowRepeat
            inRow = false
          }
          break
        case "table":
          inTable = false
          break
        case "spreadsheet":
          spreadsheetDepth = 0
          break
        case "body":
          inBody = false
          break
      }
    },
  }

  const feed = createSaxDecoder(handlers, true)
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
    if (tags.length)
      throw new XmlError(`Unexpected end of document: unclosed element <${tags[tags.length - 1]}>`)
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
