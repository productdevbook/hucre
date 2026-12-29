import type { CellValue, CsvWriteOptions } from "../_types"
import { escapeFormula } from "./formula"
import { formatDate as formatExcelDate } from "../_date"

/**
 * Turns row values into a CSV line. All writers share one of these so
 * their output stays character-identical.
 */
export class CsvRowFormatter {
  readonly delimiter: string
  readonly lineSeparator: string
  readonly bom: boolean
  private quote: string
  private quoteStyle: "all" | "required" | "none"
  private dateFormat: string | undefined
  private nullValue: string
  private escapeFormulae: boolean
  private comment: string | undefined

  constructor(options?: CsvWriteOptions) {
    this.delimiter = options?.delimiter ?? ","
    this.lineSeparator = options?.lineSeparator ?? "\r\n"
    this.quote = options?.quote ?? '"'
    this.quoteStyle = options?.quoteStyle ?? "required"
    this.bom = options?.bom ?? false
    this.dateFormat = options?.dateFormat
    this.nullValue = options?.nullValue ?? ""
    // Both of these were honoured by writeCsv alone until #408, so the
    // same options produced different bytes depending on which writer you
    // reached for — and one of the two was the injection escape.
    this.escapeFormulae = options?.escapeFormulae ?? false
    // "" would make startsWith() true for every value, so treat it as unset.
    this.comment = options?.comment || undefined
  }

  /** Format one row of values into a delimited line. */
  formatRow(values: CellValue[]): string {
    return values.map((v) => this.formatAndQuote(v)).join(this.delimiter)
  }

  /** Format a header line — plain strings, quoted by the same rules. */
  formatHeader(headers: string[]): string {
    return this.formatRow(headers)
  }

  formatAndQuote(value: CellValue): string {
    if (value == null) value = this.nullValue

    if (typeof value === "boolean") {
      return this.quoteField(value ? "true" : "false")
    }

    if (typeof value === "number") {
      return this.quoteField(formatNumber(value))
    }

    if (value instanceof Date) {
      return this.quoteField(formatDate(value, this.dateFormat))
    }

    const str = String(value)
    return this.quoteField(this.escapeFormulae ? escapeFormula(str) : str)
  }

  private quoteField(value: string): string {
    if (this.quoteStyle === "none") {
      return value
    }

    const needsQuoting =
      this.quoteStyle === "all" ||
      value.includes(this.delimiter) ||
      value.includes(this.quote) ||
      value.includes("\n") ||
      value.includes("\r") ||
      // A leading comment character is quoted so a reader configured with
      // `comment` keeps the row rather than dropping the line (#408).
      (this.comment !== undefined && value.startsWith(this.comment))

    if (!needsQuoting) {
      return value
    }

    const escaped = value.replaceAll(this.quote, this.quote + this.quote)
    return this.quote + escaped + this.quote
  }
}

/**
 * Render a number for CSV.
 *
 * Excel shows a value written in exponent notation as `1E-07`, so the
 * plain decimal form is preferred where there is one — but only when it
 * is *the same number*. The expansion used to be unconditional, and
 * `toFixed(20)` caps at twenty decimal places:
 *
 *   Number.EPSILON  →  "0.00000000000000022204"   (five digits kept)
 *   Number.MIN_VALUE →  "0.0"                      (all of them lost)
 *
 * So the smallest values a caller could put in a cell came back as zero.
 * A prettier rendering is not worth a different number. See #474.
 */
function formatNumber(n: number): string {
  if (!Number.isFinite(n)) return String(n)

  // Large integers: `1e+21` reads as text in some importers.
  if (Number.isInteger(n) && Math.abs(n) >= 1e15) {
    const plain = n.toFixed(0)
    if (Number(plain) === n) return plain
  }

  // Small magnitudes, where JS switches to exponent notation at 1e-7.
  if (Math.abs(n) > 0 && Math.abs(n) < 1e-6) {
    const plain = n.toFixed(20).replace(/0+$/, "").replace(/\.$/, ".0")
    if (Number(plain) === n) return plain
  }

  return String(n)
}

/**
 * Render a `Date` for CSV output.
 *
 * Delegates to the library's own {@link formatExcelDate}, so a format
 * string means the same thing here as it does in a `numFmt`, in
 * `formatValue`, and in the public `formatDate` export. This file used to
 * carry a private substitute that accepted a different vocabulary
 * (`YYYY MM DD HH mm ss`), read *local* time components while the
 * no-format path read UTC, and substituted with a non-global `.replace()`
 * so a repeated token stayed literal. See #439.
 */
function formatDate(d: Date, format?: string): string {
  // See #364 — an unparseable Date threw a raw RangeError mid-write.
  if (Number.isNaN(d.getTime())) return ""
  if (!format) return d.toISOString()
  return formatExcelDate(d, format)
}
