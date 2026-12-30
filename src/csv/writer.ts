import type { CellValue, CsvWriteOptions } from "../_types"
import { collectHeaders } from "../_objects"
import { CsvRowFormatter } from "./row-formatter"

/** Format a single field with the same rules as a complete CSV row. */
export function formatCsvValue(value: CellValue, options?: CsvWriteOptions): string {
  return new CsvRowFormatter(options).formatAndQuote(value)
}

/** Hold the encoded lines only. Object input need not become a second grid. */
function encodeRows(
  count: number,
  rowAt: (i: number) => CellValue[],
  options?: CsvWriteOptions,
  headers?: string[],
): string {
  const formatter = new CsvRowFormatter(options)
  const lines: string[] = []
  if (headers) lines.push(formatter.formatHeader(headers))
  for (let i = 0; i < count; i++) lines.push(formatter.formatRow(rowAt(i)))
  return (formatter.bom ? "\uFEFF" : "") + lines.join(formatter.lineSeparator)
}

/** Write a 2D array of cell values to a CSV string. */
export function writeCsv(rows: CellValue[][], options?: CsvWriteOptions): string {
  return encodeRows(
    rows.length,
    (i) => rows[i]!,
    options,
    Array.isArray(options?.headers) ? options.headers : undefined,
  )
}

/** Write an array of objects to a CSV string. */
export function writeCsvObjects(
  data: Array<Record<string, CellValue>>,
  options?: CsvWriteOptions,
): string {
  const keys =
    options?.columns ?? (Array.isArray(options?.headers) ? options.headers : collectHeaders(data))
  return encodeRows(
    data.length,
    (i) => keys.map((key) => data[i]![key] ?? null),
    options,
    options?.headers === false ? undefined : keys,
  )
}
