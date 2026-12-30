import type { CellValue } from "../_types"
import { parseUtcDefaultDateTime, serialToDate } from "../_date"
import { MAX_REPEAT_COUNT } from "../limits"

/**
 * Bound a repeat count taken from the file so it can drive
 * `String.repeat` safely. Non-numeric and non-positive values collapse
 * to 1, matching the ODF default for an omitted `text:c`.
 */
export function clampRepeat(raw: string | undefined): number {
  const value = Number(raw ?? "1")
  if (!Number.isFinite(value) || value < 1) return 1
  return Math.min(Math.trunc(value), MAX_REPEAT_COUNT)
}

// ── Date Parsing ────────────────────────────────────────────────────

/**
 * Parse an ODF date (`xsd:date` / `xsd:dateTime`), whose zone designator is
 * optional.
 *
 * `new Date(text)` cannot be used directly: ECMAScript reads an unqualified
 * date-*time* as local but a date-*only* string as UTC. The writer builds
 * `office:date-value` out of UTC components, so the reader used to shift
 * every value by the machine's offset — and because the shifted value was
 * written back out the same way, the error accumulated with each save.
 * Silent on a UTC machine, one day off after four round trips in Tokyo.
 * See #415.
 *
 * An explicit offset (`...+02:00`, `...Z`) is what the file says and is
 * honoured; only an unqualified time is taken to mean UTC.
 */
export function parseOdsDateTime(text: string): Date | undefined {
  // Convert extended XML years to the signed six digits Date expects.
  if (text[4] !== "-") {
    const year = /^(-?)(\d{4,6})-/.exec(text)
    if (year) text = (year[1] || "+") + year[2].padStart(6, "0") + text.slice(year[0].length - 1)
  }
  return parseUtcDefaultDateTime(text)
}

const DURATION = /^(-)?P(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+(?:\.\d+)?)S)?)?$/

/** A duration as XLSX holds it: the `Date` of that many days of serial. */
function parseOdsDuration(text: string): Date | undefined {
  // Years and months have no fixed length, so they are left as text.
  const match = text.length <= 40 && !/[PT]$/.test(text) && DURATION.exec(text)
  if (!match) return undefined
  const [, sign, days = 0, hours = 0, minutes = 0, seconds = 0] = match
  const serial =
    Number(days) + (Number(hours) * 3600 + Number(minutes) * 60 + Number(seconds)) / 86400
  const date = serialToDate(sign ? -serial : serial)
  return Number.isNaN(date.getTime()) ? undefined : date
}

/** Resolve an ODF cell from the same attributes and paragraph text in both readers. */
export function decodeOdsCell(attrs: Record<string, string>, text: string): CellValue {
  switch (attrs["office:value-type"] ?? attrs["calcext:value-type"]) {
    case "string":
      return text || attrs["office:string-value"] || ""
    case "float":
    case "currency":
    case "percentage": {
      const value = attrs["office:value"]
      return value === undefined ? null : Number(value)
    }
    case "boolean": {
      const value = attrs["office:boolean-value"]
      if (value === "true") return true
      if (value === "false") return false
      return null
    }
    case "date": {
      const value = attrs["office:date-value"]
      return value ? (parseOdsDateTime(value) ?? null) : null
    }
    case "time": {
      const value = attrs["office:time-value"]
      return value ? (parseOdsDuration(value) ?? value) : null
    }
    default:
      return text || null
  }
}
