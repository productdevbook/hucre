import type { CellType, CellValue, ReadOptions, RichTextRun } from "../_types"
import { dateToSerial, parseUtcDefaultDateTime, serialToDate } from "../_date"
import { decodeOoxmlEscapes } from "../xml/parser"
import type { StringTableEntry } from "./shared-strings"
import { isDateStyle, type ParsedStyles } from "./styles"

/**
 * One decoder per worksheet. Both adapters consume the result immediately,
 * so the common path needs no intermediate Cell or result allocation.
 * Only the workbook adapter retains rich text and reports invalid indices.
 */
export class CellDecoder {
  type: CellType = "empty"
  richText: RichTextRun[] | undefined
  resultType: "error" | undefined
  readonly styles: ParsedStyles | null
  private readonly strings: StringTableEntry[]
  private readonly use1904: boolean
  private readonly serial: boolean
  // Format detection scans custom format codes. Cache only existing XF
  // indices, so a malformed style number cannot extend the array.
  private readonly dateStyles: boolean[] = []

  constructor(
    strings: StringTableEntry[],
    styles: ParsedStyles | null,
    system: "1900" | "1904",
    dates: ReadOptions["dates"],
  ) {
    this.strings = strings
    this.styles = styles
    this.use1904 = system === "1904"
    this.serial = dates === "serial"
  }

  decode(
    type: string,
    style: number,
    text: string,
    hasValue: boolean,
    hasFormula: boolean,
    inline: string,
    runs: RichTextRun[] | undefined,
  ): CellValue {
    this.richText = undefined
    this.resultType = undefined
    // A shared formula follower has empty formula text but can still have
    // a cached result. Its type is determined by the presence of the formula.
    switch (type) {
      case "s": {
        // Number("") would silently select the first shared string (#647).
        const entry = text === "" ? undefined : this.strings[Number(text)]
        // A formula pointing at the SST needs a text cache, even when
        // the entry has runs. Passing runs on as cell formatting would
        // make the writer emit a rich string and discard the formula.
        this.type = hasFormula ? "formula" : "string"
        if (typeof entry === "string") return entry
        if (hasFormula) return entry?.text ?? null
        if (!entry) {
          this.type = "empty"
          return null
        }
        if (entry.richText?.length) {
          this.richText = entry.richText
          this.type = "richText"
        }
        return entry.text
      }
      case "inlineStr":
        if (runs?.length) {
          this.richText = runs
          this.type = "richText"
          return runs.map((run) => run.text).join("")
        }
        this.type = "string"
        return decodeOoxmlEscapes(inline)
      case "str":
        // An empty <v/> caches ""; a missing <v> caches nothing (#649).
        this.type = hasFormula ? "formula" : "string"
        return hasFormula && !hasValue ? null : decodeOoxmlEscapes(text)
      case "b":
        this.type = hasFormula ? "formula" : "boolean"
        // A checkbox can be false with no value. A formula cannot (#644).
        return hasFormula && text === "" ? null : text === "1" || text.toLowerCase() === "true"
      case "e":
        this.type = hasFormula ? "formula" : "error"
        // Distinguish an error result from text such as "#DIV/0!" (#599).
        if (hasFormula) {
          if (text === "") return null
          this.resultType = "error"
        }
        return text
      case "d": {
        const date = parseIsoCellDate(text)
        if (!date) {
          // A bare time has no day to anchor it. Preserve it as text.
          this.type = hasFormula ? "formula" : text === "" ? "empty" : "string"
          return text === "" ? null : text
        }
        // ISO dates are instants. Only serial conversion needs the epoch.
        this.type = hasFormula ? "formula" : this.serial ? "number" : "date"
        return this.serial ? dateToSerial(date, this.use1904) : date
      }
      default: {
        if (text === "") {
          this.type = hasFormula ? "formula" : "empty"
          return null
        }
        const num = Number(text)
        if (Number.isNaN(num)) {
          this.type = hasFormula ? "formula" : "string"
          return text
        }
        // Keep the original serial when requested. A Date loses fractional
        // milliseconds and maps serial 60 and 59 to the same day (#600).
        if (
          !this.serial &&
          style >= 0 &&
          this.styles?.cellXfs[style] &&
          (this.dateStyles[style] ??= isDateStyle(this.styles, style))
        ) {
          this.type = hasFormula ? "formula" : "date"
          return serialToDate(num, this.use1904)
        }
        this.type = hasFormula ? "formula" : "number"
        return num
      }
    }
  }
}

/**
 * Parse the value of a `t="d"` cell — an ISO 8601 date or date-time.
 *
 * Deliberately strict. `new Date(text)` accepts a great deal that is not
 * ISO 8601 and answers `Invalid Date` for the rest, so a loose parse here
 * would turn arbitrary cell text into dates. The shapes accepted are the
 * ones ECMA-376 §18.18.11 describes and that producers actually write:
 * `YYYY-MM-DD`, optionally with a time, optionally with a zone.
 *
 * An unqualified time is read as UTC, for the same reason the ODS and
 * docProps readers do it: every format hucre reads records an absolute
 * moment, and local time would make the same file mean different things
 * on different machines. See #415, #474.
 */
function parseIsoCellDate(text: string): Date | undefined {
  const trimmed = text.trim()
  if (
    !/^\d{4}-\d{2}-\d{2}([T ]\d{2}:\d{2}(:\d{2}(\.\d+)?)?(Z|[+-]\d{2}:?\d{2})?)?$/.test(trimmed)
  ) {
    return undefined
  }
  return parseUtcDefaultDateTime(trimmed.replace(" ", "T"))
}
