import { InvalidArgumentError } from "../errors"
import type { CellValue, CsvReadOptions } from "../_types"
import { rowsToObjects } from "../_objects"
import { unescapeFormula } from "./formula"
import { inferType } from "../_infer"
import { decodeCsvInput, type CsvInput } from "./encoding"

// ── Public API ───────────────────────────────────────────────────────

/**
 * Detect and strip BOM (Byte Order Mark) from a string.
 * Handles UTF-8 (EF BB BF), UTF-16 LE (FF FE), UTF-16 BE (FE FF).
 */
export function stripBom(input: string): string {
  const first = input.charCodeAt(0)
  return first === 0xfeff || first === 0xfffe ? input.slice(1) : input
}

/**
 * Auto-detect the delimiter from the first few lines of CSV input.
 * Tests comma, semicolon, tab, and pipe. Picks the one with the most
 * consistent non-zero count across lines.
 */
export function detectDelimiter(input: string): string {
  const candidates = [",", ";", "\t", "|"]
  // Grab up to 10 lines (ignoring quoted fields for speed — good enough for detection)
  const sampleLines = getSampleLines(input, 10)

  let bestDelimiter = ","
  let bestScore = -1

  for (const delim of candidates) {
    const counts = sampleLines.map((line) => countUnquoted(line, delim))
    // Consistency = how many lines have the same count as the first non-zero
    const mode = counts.find((c) => c > 0)
    if (!mode) continue
    const consistent = counts.filter((c) => c === mode).length
    // Score: prefer higher consistency, then higher count
    const score = consistent * 1000 + mode

    if (score > bestScore) {
      bestScore = score
      bestDelimiter = delim
    }
  }

  return bestDelimiter
}

/**
 * Parse a CSV string into a 2D array of cell values.
 */
export function parseCsv(input: CsvInput, options?: CsvReadOptions): CellValue[][] {
  const opts = options ?? {}
  const { header, skipHeaderRow, maxRows, typeInference, preserveLeadingZeros } = opts

  // Bytes are decoded here, honouring the byte-order mark; a string is
  // whatever the caller already decoded. See ./encoding.ts.
  let text = decodeCsvInput(input, opts.encoding)

  if (opts.skipBom !== false) {
    text = stripBom(text)
  }

  if (text.length === 0) return []

  const delimiter = opts.delimiter ?? detectDelimiter(text)
  const quote = opts.quote ?? '"'
  const escape = opts.escape ?? '"'

  let rows: string[][] = []
  let firstFieldQuoted: boolean[] = []
  if (opts.fastMode) {
    rows = parseFast(text, delimiter)
  } else {
    for (let at = 0; at < text.length;) {
      const row: string[] = []
      const end = scanRecord(text, at, delimiter, quote, escape, row)
      firstFieldQuoted.push(end < 0)
      at = end < 0 ? ~end : end
      rows.push(row)
    }
  }

  // Skipped by record, not by newline: a quoted field in the preamble can
  // span lines, and streamCsvRows counts records.
  const skipLines = opts.skipLines
  if (skipLines && skipLines > 0) {
    rows = rows.slice(skipLines)
    firstFieldQuoted = firstFieldQuoted.slice(skipLines)
    if (rows.length === 0) return []
  }

  // Filter comments — only physically-unquoted leading comment chars count,
  // so a quoted field like "#not a comment" is preserved.
  const commentChar = opts.comment
  let filtered: CellValue[][] = commentChar
    ? rows.filter((row, idx) => firstFieldQuoted[idx] || !row[0]?.startsWith(commentChar))
    : rows

  // Skip empty rows
  if (opts.skipEmptyRows) {
    filtered = filtered.filter(
      (row) => row.length > 0 && !row.every((cell) => cell === null || cell === ""),
    )
  }

  // Undo the writer's formula escape before anything else looks at the
  // values, so type inference and header names see what was written rather
  // than `'` + the value (#408).
  if (opts.unescapeFormulae) {
    filtered = filtered.map((row) =>
      row.map((v) => (typeof v === "string" ? unescapeFormula(v) : v)),
    )
  }

  // `header: true` only marks the first row — it still comes back, and only
  // names columns for transformValue. `skipHeaderRow` is the opt-in that
  // consumes it, honoured by streamCsvRows and, until #408, ignored here.
  // The row is captured before it goes, because transformValue names its
  // columns from it either way, and it drops before maxRows so that limit
  // counts data rows in both readers.
  // `transformHeader` used to be honoured by parseCsvObjects alone, where
  // it renames the object keys — even though CsvReadOptions says every one
  // of its options "means the same thing in all three" readers. Here and in
  // streamCsvRows it rewrites the header row itself, which then names the
  // columns `transformValue` sees. See #439 §V.
  const transformHeader = opts.transformHeader
  if (header && transformHeader && filtered.length > 0) {
    filtered[0] = filtered[0]!.map((value, index) => transformHeader(String(value ?? ""), index))
  }

  const headerRow = header && filtered.length > 0 ? filtered[0]! : null
  if (header && skipHeaderRow && filtered.length > 0) {
    filtered = filtered.slice(1)
  }

  // Limit to maxRows data rows
  if (maxRows !== undefined && maxRows >= 0 && filtered.length > maxRows) {
    filtered = filtered.slice(0, maxRows)
  }

  // Type inference
  if (typeInference) {
    filtered = filtered.map((row) => row.map((v) => inferType(v, preserveLeadingZeros !== false)))
  }

  // transformValue callback — applied after type inference
  const transformValue = opts.transformValue
  if (transformValue) {
    // When we don't have headers we pass column index as the header name;
    // `headerRow` above is the first row when `header` is set.
    filtered = filtered.map((row, rowIdx) =>
      row.map((val, colIdx) => {
        const header = headerRow ? String(headerRow[colIdx] ?? colIdx) : String(colIdx)
        return transformValue(val, header, rowIdx, colIdx)
      }),
    )
  }

  // onRow callback — called for each row after all processing
  const onRow = opts.onRow
  if (onRow) {
    for (let i = 0; i < filtered.length; i++) {
      onRow(filtered[i]!, i)
    }
  }

  return filtered
}

/**
 * Result shape for {@link parseCsvObjects}, mirroring `XlsxObjectsResult`
 * and `OdsObjectsResult`.
 *
 * Named rather than inline so callers can annotate a variable, a function
 * return, or a Promise with it — the anonymous shape could not be spelled
 * at all (#365).
 */
export interface CsvObjectsResult<T extends Record<string, CellValue> = Record<string, CellValue>> {
  data: T[]
  headers: string[]
}

/**
 * Parse CSV with a header row, returning an array of objects
 * and the detected headers.
 */
export function parseCsvObjects<T extends Record<string, CellValue> = Record<string, CellValue>>(
  input: CsvInput,
  options?: CsvReadOptions & { header: true },
): CsvObjectsResult<T> {
  // Pass through without transformValue/transformHeader to parseCsv — we handle them here
  const { transformHeader, transformValue, ...restOptions } = options ?? {}
  const rows = parseCsv(input, {
    ...restOptions,
    header: false,
    transformValue: undefined,
    transformHeader: undefined,
  })

  // `skipEmptyRows` is a `parseCsv` option applied above, so the row set
  // handed over here is already filtered — projecting it must not filter
  // a second time.
  return rowsToObjects<T>(rows, {
    headerRow: 0,
    skipEmptyRows: false,
    transformHeader,
    transformValue,
  })
}

// ── Fast parser (no quote handling) ──────────────────────────────────

function parseFast(input: string, delimiter: string): string[][] {
  const lines = input.split(/\r\n|\r|\n/)

  // Drop trailing empty line from trailing newline
  if (lines.at(-1) === "") lines.pop()
  return lines.map((line) => line.split(delimiter))
}

// ── Core parser (RFC 4180) ───────────────────────────────────────────

/**
 * Read the record starting at `start` into `row`, for parseCsv and
 * streamCsvRows. Returns where the next one starts, as `~end` when the first
 * field was quoted. An empty `quote` turns quoting off.
 */
export function scanRecord(
  text: string,
  start: number,
  delimiter: string,
  quote: string,
  escape: string,
  row: string[],
): number {
  const length = text.length
  if (!delimiter) throw new InvalidArgumentError("CSV delimiter cannot be empty")
  const first = delimiter.charCodeAt(0)
  let field = ""
  let firstQuoted = false
  let i = start

  while (i < length) {
    const code = text.charCodeAt(i)
    if (text.startsWith(delimiter, i)) {
      row.push(field)
      field = ""
      i += delimiter.length
    } else if (code === 13 || code === 10) {
      i += code === 13 && text.charCodeAt(i + 1) === 10 ? 2 : 1
      break
    } else if (field === "" && text[i] === quote) {
      if (row.length === 0) firstQuoted = true
      i++
      for (;;) {
        const end = text.indexOf(quote, i)
        if (end < 0) {
          field += text.slice(i)
          i = length
          break
        }
        if (end > i && text[end - 1] === escape) {
          field += text.slice(i, end - 1) + quote
          i = end + 1
        } else if (escape === quote && text[end + 1] === quote) {
          field += text.slice(i, end + 1)
          i = end + 2
        } else {
          field += text.slice(i, end)
          i = end + 1
          break
        }
      }
    } else {
      let end = i + 1
      for (; end < length; end++) {
        const c = text.charCodeAt(end)
        if (c === 13 || c === 10 || (c === first && text.startsWith(delimiter, end))) break
      }
      field += text.slice(i, end)
      i = end
    }
  }

  row.push(field)
  return firstQuoted ? ~i : i
}

// ── Helpers ──────────────────────────────────────────────────────────

/**
 * Get up to `n` sample lines from input, splitting on unquoted newlines.
 * Used for delimiter detection.
 */
function getSampleLines(input: string, n: number): string[] {
  const lines: string[] = []
  let current = ""
  let inQuoted = false
  for (let i = 0; i < input.length && lines.length < n; i++) {
    const ch = input[i]!
    if (ch === '"') {
      if (inQuoted && input[i + 1] === '"') i++
      else inQuoted = !inQuoted
    } else if (!inQuoted && (ch === "\n" || ch === "\r")) {
      if (current.length > 0) {
        lines.push(current)
        current = ""
      }
      if (ch === "\r" && i + 1 < input.length && input[i + 1] === "\n") {
        i++
      }
      continue
    }
    current += ch
  }
  if (current.length > 0) {
    lines.push(current)
  }
  return lines
}

/**
 * Count occurrences of `delimiter` outside of quoted fields in a single line.
 */
function countUnquoted(line: string, delimiter: string): number {
  let count = 0
  let inQuoted = false
  for (let i = 0; i < line.length; i++) {
    const ch = line[i]!
    if (ch === '"') inQuoted = !inQuoted
    else if (!inQuoted && ch === delimiter) count++
  }
  return count
}
