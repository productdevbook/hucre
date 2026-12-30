import type { CellValue, CsvWriteOptions } from "../_types"
import { escapeFormula } from "./formula"
import { formatDate as formatExcelDate } from "../_date"
import { isoDate } from "../_iso"

export class CsvRowFormatter {
  readonly delimiter: string
  readonly lineSeparator: string
  readonly bom: boolean
  readonly formatAndQuote: (value: CellValue) => string

  constructor(options?: CsvWriteOptions) {
    const delimiter = options?.delimiter ?? ","
    this.delimiter = delimiter
    this.lineSeparator = options?.lineSeparator ?? "\r\n"
    const quote = options?.quote ?? '"'
    const style = options?.quoteStyle ?? "required"
    this.bom = options?.bom ?? false
    const dateFormat = options?.dateFormat
    const nullValue = options?.nullValue ?? ""
    const escapeFormulae = options?.escapeFormulae
    const comment = options?.comment

    function quoteField(value: string): string {
      if (style === "none") return value
      if (
        style === "all" ||
        value.includes(delimiter) ||
        value.includes(quote) ||
        value.includes("\n") ||
        value.includes("\r") ||
        // Quote comment prefixes so the reader keeps the row (#408).
        (comment && value.startsWith(comment))
      ) {
        return quote + value.replaceAll(quote, quote + quote) + quote
      }
      return value
    }

    this.formatAndQuote = (value) => {
      if (value == null) value = nullValue
      if (typeof value === "number") return quoteField(formatNumber(value))
      if (typeof value === "boolean") return quoteField(String(value))
      if (value instanceof Date) {
        if (Number.isNaN(value.getTime())) return quoteField("")
        // Use the same UTC tokens as Excel number formats (#439).
        return quoteField(dateFormat ? formatExcelDate(value, dateFormat) : isoDate(value))
      }
      const str = String(value)
      return quoteField(escapeFormulae ? escapeFormula(str) : str)
    }
  }

  formatRow(values: CellValue[]): string {
    return values.map(this.formatAndQuote).join(this.delimiter)
  }

  formatHeader(headers: string[]): string {
    return this.formatRow(headers)
  }
}

// Decimal expansion can round tiny values to zero, so check the round trip (#474).
function formatNumber(n: number): string {
  const magnitude = Math.abs(n)
  if (Number.isInteger(n) && magnitude >= 1e15) return n.toFixed(0)
  if (magnitude > 0 && magnitude < 1e-6) {
    const plain = n.toFixed(20).replace(/0+$/, "").replace(/\.$/, ".0")
    if (Number(plain) === n) return plain
  }

  return String(n)
}
