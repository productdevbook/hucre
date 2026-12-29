// ── Excel Date Utilities ─────────────────────────────────────────────
//
// Excel stores dates as serial numbers (days since an epoch).
// Two date systems exist:
//   1900 system (Windows default): Day 1 = Jan 1, 1900
//   1904 system (Mac default):     Day 0 = Jan 1, 1904
//
// The 1900 system has a deliberate Lotus 1-2-3 compatibility bug:
// serial 60 = "Feb 29, 1900" which doesn't exist (1900 is NOT a leap year).
// All conversions use UTC to avoid timezone issues.
// ─────────────────────────────────────────────────────────────────────

/**
 * Excel epoch for 1900 date system.
 * We use Dec 31, 1899 UTC so that serial 1 = Jan 1, 1900:
 *   EPOCH + 1 * MS_PER_DAY = Jan 1, 1900.
 * For serials > 60 the code subtracts 1 from the serial before
 * converting, which correctly skips over the phantom Feb 29 (serial 60).
 */
const EPOCH_1900 = Date.UTC(1899, 11, 31) // Dec 31, 1899

/** Excel epoch for 1904 date system: Day 0 = Jan 1, 1904 */
const EPOCH_1904 = Date.UTC(1904, 0, 1)

const MS_PER_DAY = 86_400_000

/** The serial number of the phantom Lotus 1-2-3 Feb 29, 1900 */
const LOTUS_BUG_SERIAL = 60

/**
 * Convert an Excel serial number to a JavaScript Date.
 * All conversions use UTC to avoid timezone issues.
 *
 * @param serial - Excel date serial number (can include fractional time)
 * @param is1904 - Whether to use the 1904 date system (default: false = 1900)
 * @returns JavaScript Date in UTC
 */
export function serialToDate(serial: number, is1904?: boolean): Date {
  if (is1904) {
    // 1904 system: no Lotus bug, serial 0 = Jan 1, 1904
    const ms = EPOCH_1904 + Math.round(serial * MS_PER_DAY)
    return new Date(ms)
  }

  // 1900 system with Lotus bug handling:
  // - Serial 0 = "Jan 0, 1900" (Excel quirk — we map to Dec 30, 1899)
  // - Serials 1-59 map directly (serial 1 = Jan 1, 1900)
  // - Serial 60 = phantom "Feb 29, 1900"
  // - Serials > 60: subtract 1 to account for the phantom day

  // Serial 60 is the phantom 29 February 1900, a date with no instant to
  // map to. It collapses onto 28 February — the same Date serial 59 gives —
  // so a workbook that really contains 60 shifts by a day on rewrite.
  // Documented in docs/PARITY.md rather than papered over: any other
  // mapping would put a real date on a serial Excel does not agree exists.
  if (serial === LOTUS_BUG_SERIAL) {
    // Return "Feb 29, 1900" even though it doesn't exist historically.
    // Excel treats this as a real date, so we must too.
    // JavaScript's Date.UTC(1900, 1, 29) auto-corrects to Mar 1, so we
    // construct Feb 28 + 1 day manually to get a Date whose UTC components
    // show Feb 29 (which JS *will* normalize to Mar 1).
    // Since there is no real Feb 29, 1900, we map it to the same timestamp
    // as Mar 1 — callers should be aware serial 60 is an Excel artifact.
    // We use Feb 28 for the returned Date since that's the last valid
    // date before the phantom day.
    return new Date(Date.UTC(1900, 1, 28))
  }

  let adjustedSerial = serial
  if (serial > LOTUS_BUG_SERIAL) {
    adjustedSerial = serial - 1
  }

  const ms = EPOCH_1900 + Math.round(adjustedSerial * MS_PER_DAY)
  return new Date(ms)
}

/**
 * Convert a JavaScript Date to an Excel serial number.
 *
 * The **instant** is converted, against a UTC epoch — not the wall-clock
 * date the machine would show. `new Date(2024, 0, 15)` is local midnight,
 * which in UTC+3 is 21:00 on the 14th, and comes out as 45305.875 rather
 * than 45306. That is not a bug to route around: hucre reads UTC
 * components on every date path, which is what keeps the readers, the
 * writers and `formatValue` consistent with each other.
 *
 * Build the instant you mean — `Date.UTC(2024, 0, 15)` — when you mean a
 * calendar day.
 *
 * @param date - JavaScript Date; its instant is converted
 * @param is1904 - Whether to use the 1904 date system (default: false = 1900)
 * @returns Excel serial number (with fractional time portion)
 */
export function dateToSerial(date: Date, is1904?: boolean): number {
  const timeMs = date.getTime()

  if (is1904) {
    return (timeMs - EPOCH_1904) / MS_PER_DAY
  }

  // 1900 system: compute raw serial from epoch
  let serial = (timeMs - EPOCH_1900) / MS_PER_DAY

  // Dates on or after Mar 1, 1900 (serial 61 without bug) must be bumped
  // by 1 to skip over the phantom Feb 29 (serial 60).
  // Mar 1, 1900 = serial 61 in Excel. Without the bug it would be 60.
  // So the threshold is: raw serial >= 60 (which represents Mar 1, 1900 or later).
  if (serial >= LOTUS_BUG_SERIAL) {
    serial += 1
  }

  // Round to avoid floating-point drift. Excel has ~1ms precision.
  // We round to 10 decimal places to preserve sub-second time info while
  // eliminating IEEE 754 noise.
  return Math.round(serial * 1e10) / 1e10
}

/**
 * Excel built-in number format IDs that represent date/time formats.
 * Per ECMA-376 Part 1, 18.8.30 (numFmt).
 */
const DATE_FORMAT_IDS = new Set([
  14, // m/d/yyyy or regional equivalent
  15, // d-mmm-yy
  16, // d-mmm
  17, // mmm-yy
  18, // h:mm AM/PM
  19, // h:mm:ss AM/PM
  20, // h:mm
  21, // h:mm:ss
  22, // m/d/yyyy h:mm
  // CJK date formats
  27,
  28,
  29,
  30,
  31,
  32,
  33,
  34,
  35,
  36,
  // More regional dates/times
  45, // mm:ss
  46, // [h]:mm:ss
  47, // mm:ss.0
  // Thai/Chinese/Korean extended formats
  50,
  51,
  52,
  53,
  54,
  55,
  56,
  57,
  58,
])

/**
 * Whether a built-in `numFmtId` names a date or time format.
 *
 * The set covers ECMA-376 §18.8.30's date and time built-ins, including
 * the CJK block (27-36) and the Thai/Chinese/Korean extended block
 * (50-58). Those two blocks carry no `formatCode` in the file, so a
 * reader that misses them has no second chance: the cell falls through
 * to "not a date" and the serial number is handed back raw.
 *
 * The XLS and XLSB readers each used to keep a 12-entry table of their
 * own, missing both blocks — see #439.
 */
export function isBuiltinDateFormatId(id: number): boolean {
  return DATE_FORMAT_IDS.has(id)
}

/**
 * Check if an Excel number format string represents a date/time format.
 * Used to distinguish dates from plain numbers when reading cells.
 *
 * The challenge: "m" and "mm" can mean months OR minutes depending on context.
 * After "h" or "hh" (with optional separator), "m"/"mm" means minutes.
 *
 * @param numFmt - Excel number format string or built-in format ID
 * @returns true if the format represents a date or time
 */
export function isDateFormat(numFmt: string): boolean {
  if (!numFmt) {
    return false
  }

  // Check if it's a built-in format ID (numeric string)
  const numericId = Number(numFmt)
  if (!Number.isNaN(numericId) && Number.isInteger(numericId) && DATE_FORMAT_IDS.has(numericId)) {
    return true
  }

  // Normalize: strip locale prefix [$-xxx], color directives [Red], etc.
  let cleaned = numFmt.replace(/\[[$\-\w]*\]/g, "")

  // Literals become a space, not nothing: h"h"mm must not collapse into hmm
  cleaned = cleaned.replace(/\\./g, " ")
  cleaned = cleaned.replace(/"[^"]*"/g, " ")
  // Excel reads the m runs on both sides of a literal as one month token
  const joined = numFmt
    .replace(/\[[$\-\w]*\]/g, "")
    .replace(/\\.|"[^"]*"/g, "")
    .replace(/[*_]./g, "")
    .toLowerCase()

  // Strip fill/repeat characters (*x, _x)
  cleaned = cleaned.replace(/[*_]./g, "")

  // "General", "@" (text), pure number formats
  if (/^(General|@)$/i.test(cleaned.trim())) {
    return false
  }

  // Lowercase for matching
  const lower = cleaned.toLowerCase()

  // Check for time tokens first (these are unambiguous)
  if (/[hs]/.test(lower)) {
    // Has hours or seconds — it's a time format
    // But make sure it's not just a literal "s" in something like "$#,##0"
    // Check for actual time pattern tokens
    if (/\bh{1,2}\b|(?:^|[^a-z])h{1,2}(?:[^a-z]|$)/i.test(lower)) {
      return true
    }
    if (/\bs{1,2}\b|(?:^|[^a-z])s{1,2}(?:[^a-z]|$)/i.test(lower)) {
      return true
    }
  }

  // Check for AM/PM
  if (/am\/pm|a\/p/i.test(lower)) {
    return true
  }

  // Check for elapsed time format [h], [m], [s]
  if (/\[h+\]|\[m+\]|\[s+\]/i.test(numFmt)) {
    return true
  }

  // Check for year tokens (unambiguous date indicator)
  if (/y{1,4}/.test(lower)) {
    return true
  }

  // Check for day tokens (unambiguous date indicator)
  if (/d{1,4}/.test(lower)) {
    return true
  }

  // "m" or "mm" alone (without "d", "y", "h", "s") is ambiguous.
  // Excel treats standalone "m" as a month format only when paired with
  // day or year tokens. If we reach here, there are no y/d/h/s tokens,
  // so a lone "m" or "mm" is NOT a date format.
  // However, "mmm" (abbreviated month name) or "mmmm" (full month name)
  // are always date formats.
  if (/m{3,}/.test(lower) || /m{3,}/.test(joined)) {
    return true
  }

  return false
}

/** Month names for formatDate */
const MONTH_NAMES = [
  "January",
  "February",
  "March",
  "April",
  "May",
  "June",
  "July",
  "August",
  "September",
  "October",
  "November",
  "December",
]

const MONTH_ABBR = [
  "Jan",
  "Feb",
  "Mar",
  "Apr",
  "May",
  "Jun",
  "Jul",
  "Aug",
  "Sep",
  "Oct",
  "Nov",
  "Dec",
]

const DAY_NAMES = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]

const DAY_ABBR = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"]

/**
 * Format a Date according to an Excel number format string.
 * Uses UTC components of the date.
 *
 * Handles: yyyy, yy, mmmm, mmm, mm, m, dddd, ddd, dd, d,
 *          hh, h, mm (minutes when after h), ss, s, AM/PM, 0 (fractional seconds)
 *
 * @param input - JavaScript Date (UTC components are used)
 * @param format - Excel number format string
 * @returns Formatted date string
 */
export function formatDate(input: Date, format: string, serial?: number): string {
  // Tokenize the format string to correctly distinguish month vs minute "m"/"mm".
  // We parse left to right, tracking whether the last date/time token was "h"/"hh".
  const { tokens, literals } = tokenize(format)

  // Excel rounds a time to the precision the format shows, whole seconds
  // unless there is a fractional-seconds token: 59.6 seconds shows as
  // "00:01:00" under "hh:mm:ss", and 23:59:59.6 rolls over to the next day.
  // Truncating instead gave "23:59:59" for 0.99999999, and the elapsed
  // totals below, floored separately, could disagree with the rounded clock
  // ("[mm]:ss" of 59.99999996 seconds came out "00:00").
  const fractionDigits = tokens.reduce(
    (n, token, t) => (!literals.has(t) && /^\.0+$/.test(token) ? Math.max(n, token.length - 1) : n),
    0,
  )
  const unit = 1000 / 10 ** Math.min(fractionDigits, 3)
  const date = new Date(Math.round(input.getTime() / unit) * unit)

  const year = date.getUTCFullYear()
  const month = date.getUTCMonth() // 0-based
  const day = date.getUTCDate()
  const dayOfWeek = date.getUTCDay()
  let hours = date.getUTCHours()
  const minutes = date.getUTCMinutes()
  const seconds = date.getUTCSeconds()
  const ms = date.getUTCMilliseconds()

  // Check for AM/PM mode
  const hasAmPm = /am\/pm|a\/p/i.test(format)
  let ampm = ""
  let displayHours = hours

  if (hasAmPm) {
    ampm = hours >= 12 ? "PM" : "AM"
    displayHours = hours % 12
    if (displayHours === 0) displayHours = 12
  }

  // Elapsed-time totals (can exceed the usual ranges). Only meaningful when a
  // serial value is provided. Negative serials clamp to 0 for elapsed display.
  // They are rounded the same way as the clock fields.
  const totalSerial = serial !== undefined && serial > 0 ? serial : 0
  const totalMs = Math.round((totalSerial * 86_400_000) / unit) * unit
  const totalHours = Math.floor(totalMs / 3_600_000)
  const totalMinutes = Math.floor(totalMs / 60_000)
  const totalSeconds = Math.floor(totalMs / 1_000)

  // Determine, for each "m"/"mm" token, whether it should render minutes.
  // Excel: "m" is minutes when adjacent to an h/hh token (before, ignoring
  // separators) OR an s/ss token (after, ignoring separators).
  const isMinute: boolean[] = Array.from({ length: tokens.length }, () => false)
  for (let t = 0; t < tokens.length; t++) {
    if (literals.has(t)) continue
    const lt = tokens[t].toLowerCase()
    if (lt !== "m" && lt !== "mm") continue
    // Look backwards for an hour token (including elapsed [h])
    let backHour = false
    for (let k = t - 1; k >= 0; k--) {
      if (literals.has(k)) continue
      const lk = tokens[k].toLowerCase()
      if (lk === "h" || lk === "hh" || /^\[h+\]$/.test(lk)) {
        backHour = true
        break
      }
      if (/^[ymdhs]+$/.test(lk) || /^\[[ms]+\]$/.test(lk) || lk === "am/pm" || lk === "a/p") break
      // separators / literals: keep scanning
    }
    // Look forwards for a seconds token
    let fwdSecond = false
    for (let k = t + 1; k < tokens.length; k++) {
      if (literals.has(k)) continue
      const lk = tokens[k].toLowerCase()
      if (lk === "s" || lk === "ss") {
        fwdSecond = true
        break
      }
      if (/^[ymdh]+$/.test(lk) || lk === "am/pm" || lk === "a/p") break
      // separators / literals: keep scanning
    }
    isMinute[t] = backHour || fwdSecond
  }

  let result = ""

  for (let t = 0; t < tokens.length; t++) {
    const token = tokens[t]
    const lower = token.toLowerCase()

    if (literals.has(t)) {
      result += token
      continue
    }

    // Elapsed-time tokens [h]/[hh]/[m]/[s] etc.
    if (token.startsWith("[") && token.endsWith("]")) {
      const inner = lower.slice(1, -1)
      if (/^h+$/.test(inner)) {
        result += String(totalHours).padStart(inner.length, "0")
      } else if (/^m+$/.test(inner)) {
        result += String(totalMinutes).padStart(inner.length, "0")
      } else if (/^s+$/.test(inner)) {
        result += String(totalSeconds).padStart(inner.length, "0")
      }
      continue
    }

    switch (lower) {
      case "yyyy":
        result += String(year)
        break
      case "yy":
        result += String(year % 100).padStart(2, "0")
        break
      case "mmmm":
        result += MONTH_NAMES[month]
        break
      case "mmm":
        result += MONTH_ABBR[month]
        break
      case "mm":
        if (isMinute[t]) {
          result += String(minutes).padStart(2, "0")
        } else {
          result += String(month + 1).padStart(2, "0")
        }
        break
      case "m":
        if (isMinute[t]) {
          result += String(minutes)
        } else {
          result += String(month + 1)
        }
        break
      case "dddd":
        result += DAY_NAMES[dayOfWeek]
        break
      case "ddd":
        result += DAY_ABBR[dayOfWeek]
        break
      case "dd":
        result += String(day).padStart(2, "0")
        break
      case "d":
        result += String(day)
        break
      case "hh":
        result += String(displayHours).padStart(2, "0")
        break
      case "h":
        result += String(displayHours)
        break
      case "ss":
        result += String(seconds).padStart(2, "0")
        break
      case "s":
        result += String(seconds)
        break
      case ".0":
      case ".00":
      case ".000":
        {
          const decimals = lower.length - 1 // number of 0s
          const frac = String(ms).padStart(3, "0").slice(0, decimals)
          result += "." + frac
        }
        break
      case "am/pm":
        result += ampm
        break
      case "a/p":
        result += ampm.charAt(0)
        break
      default:
        // Literal text (separators, spaces, etc.)
        result += token
        break
    }
  }

  return result
}

/**
 * Tokenize an Excel date format string into format tokens and literal text.
 * Recognizes: yyyy, yy, mmmm, mmm, mm, m, dddd, ddd, dd, d,
 *             hh, h, ss, s, .0/.00/.000, AM/PM, A/P
 * Quoted strings and backslash-escaped chars are treated as literals.
 */
function tokenize(format: string): { tokens: string[]; literals: Set<number> } {
  const tokens: string[] = []
  const literals = new Set<number>()
  let i = 0

  while (i < format.length) {
    // Skip locale prefixes like [$-409]
    if (format[i] === "[" && format[i + 1] === "$") {
      const end = format.indexOf("]", i)
      if (end !== -1) {
        i = end + 1
        continue
      }
    }

    // Elapsed-time directives like [h], [hh], [mm], [ss]
    if (format[i] === "[") {
      const end = format.indexOf("]", i)
      if (end !== -1) {
        const inner = format.slice(i + 1, end)
        if (/^h+$/i.test(inner) || /^m+$/i.test(inner) || /^s+$/i.test(inner)) {
          tokens.push(format.slice(i, end + 1))
          i = end + 1
          continue
        }
        // Other directives (color, locale) — skip
        i = end + 1
        continue
      }
    }

    // Quoted literal string
    if (format[i] === '"') {
      let literal = ""
      i++ // skip opening quote
      while (i < format.length && format[i] !== '"') {
        literal += format[i]
        i++
      }
      i++ // skip closing quote
      literals.add(tokens.length)
      tokens.push(literal)
      continue
    }

    // Backslash-escaped character
    if (format[i] === "\\") {
      i++
      if (i < format.length) {
        literals.add(tokens.length)
        tokens.push(format[i])
        i++
      }
      continue
    }

    // AM/PM or A/P
    if (/^am\/pm/i.test(format.slice(i))) {
      tokens.push(format.slice(i, i + 5))
      i += 5
      continue
    }
    if (/^a\/p/i.test(format.slice(i))) {
      tokens.push(format.slice(i, i + 3))
      i += 3
      continue
    }

    // Fractional seconds: .0, .00, .000
    if (format[i] === "." && i + 1 < format.length && format[i + 1] === "0") {
      let tok = "."
      let j = i + 1
      while (j < format.length && format[j] === "0") {
        tok += "0"
        j++
      }
      tokens.push(tok)
      i = j
      continue
    }

    // Date/time tokens: sequences of the same letter
    const ch = format[i].toLowerCase()
    if ("ymdhsn".includes(ch)) {
      let tok = ""
      const matchCh = ch
      while (i < format.length && format[i].toLowerCase() === matchCh) {
        tok += format[i]
        i++
      }
      tokens.push(tok)
      continue
    }

    // Everything else is literal (separators, spaces, etc.)
    tokens.push(format[i])
    i++
  }

  return { tokens, literals }
}

/**
 * Strict ISO 8601 shape accepted by type inference: a bare date, or a date
 * with a time and an optional zone. Deliberately narrower than
 * {@link parseDate} — inference runs over every string cell in a file, so it
 * must not claim `"3/4/2021"` (ambiguous) or `"2021"` (a year, or a number).
 */
const ISO_DATE_RE = /^\d{4}-\d{2}-\d{2}(?:T\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|[+-]\d{2}:?\d{2})?)?$/

/**
 * Revive an ISO 8601 string as a `Date`, or return null if it is not one.
 *
 * Shared by the CSV and JSON readers so `typeInference` means the same thing
 * in both — they used to disagree, because only CSV had a notion of dates at
 * all and JSON handed ISO strings back as strings (#409).
 *
 * @param value - Candidate string (trimmed by the caller or here)
 * @returns Date, or null when the string is not a valid ISO 8601 instant
 */
export function reviveIsoDate(value: string): Date | null {
  const trimmed = value.trim()
  if (!ISO_DATE_RE.test(trimmed)) return null
  // A time without a zone is UTC, as for every other date hucre reads.
  return parseUtcDefaultDateTime(trimmed) ?? null
}

/**
 * Parse an ISO-8601-shaped date-time, reading an unqualified time as UTC.
 *
 * `new Date("2024-01-15T10:30:00")` is **local** time under ECMA-262, so
 * the same file read in Istanbul and in Tokyo produces instants six hours
 * apart. Every format hucre reads records an absolute moment, so a bare
 * time is taken to mean UTC — an explicit `Z` or `+02:00` is what the
 * file says and is honoured untouched.
 *
 * Third home for this fix: ODS cell values (#415), ODS streaming, and now
 * `docProps/core.xml`, where a non-compliant producer that omits the zone
 * designator W3CDTF requires used to shift `created` / `modified` by the
 * reader's offset. See #474.
 */
export function parseUtcDefaultDateTime(text: string): Date | undefined {
  const trimmed = text.trim()
  const timeAt = trimmed.indexOf("T")
  const zoned = timeAt >= 0 && /(?:Z|[+-]\d{2}:?\d{2})$/.test(trimmed.slice(timeAt + 1))
  const date = new Date(timeAt >= 0 && !zoned ? `${trimmed}Z` : trimmed)
  return Number.isNaN(date.getTime()) ? undefined : date
}

/**
 * Parse a date string into a Date (UTC).
 * Supports ISO 8601 and common US/EU formats.
 *
 * @param value - Date string to parse
 * @returns Date in UTC, or null if unparseable
 */
export function parseDate(value: string): Date | null {
  if (!value || !value.trim()) {
    return null
  }

  const trimmed = value.trim()

  // ISO 8601: "2021-01-15", "2021-01-15T14:30:00Z", "2021-01-15T14:30:00+05:00"
  const isoMatch = trimmed.match(
    /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?([Zz]|[+-]\d{2}:?\d{2})?)?$/,
  )
  if (isoMatch) {
    const y = Number(isoMatch[1])
    const m = Number(isoMatch[2]) - 1
    const d = Number(isoMatch[3])
    const h = Number(isoMatch[4] || 0)
    const min = Number(isoMatch[5] || 0)
    const s = Number(isoMatch[6] || 0)
    let msec = 0
    if (isoMatch[7]) {
      msec = Number(isoMatch[7].padEnd(3, "0").slice(0, 3))
    }

    // If there's a timezone offset, parse it
    const tz = isoMatch[8]
    if (tz && tz.toUpperCase() !== "Z") {
      const tzMatch = tz.match(/^([+-])(\d{2}):?(\d{2})$/)
      if (tzMatch) {
        const sign = tzMatch[1] === "+" ? 1 : -1
        const tzH = Number(tzMatch[2])
        const tzM = Number(tzMatch[3])
        const offsetMs = sign * (tzH * 60 + tzM) * 60_000
        const utcMs = Date.UTC(y, m, d, h, min, s, msec) - offsetMs
        return new Date(utcMs)
      }
    }

    return new Date(Date.UTC(y, m, d, h, min, s, msec))
  }

  // US format: "MM/DD/YYYY" or "M/D/YYYY"
  const usMatch = trimmed.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/)
  if (usMatch) {
    const m = Number(usMatch[1]) - 1
    const d = Number(usMatch[2])
    const y = Number(usMatch[3])
    if (m >= 0 && m <= 11 && d >= 1 && d <= 31) {
      return new Date(Date.UTC(y, m, d))
    }
  }

  // EU format: "DD.MM.YYYY"
  const euMatch = trimmed.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})$/)
  if (euMatch) {
    const d = Number(euMatch[1])
    const m = Number(euMatch[2]) - 1
    const y = Number(euMatch[3])
    if (m >= 0 && m <= 11 && d >= 1 && d <= 31) {
      return new Date(Date.UTC(y, m, d))
    }
  }

  // Dash format: "DD-MM-YYYY" or "YYYY-MM-DD" (already handled by ISO above for 4-digit year first)
  const dashMatch = trimmed.match(/^(\d{1,2})-(\d{1,2})-(\d{4})$/)
  if (dashMatch) {
    const d = Number(dashMatch[1])
    const m = Number(dashMatch[2]) - 1
    const y = Number(dashMatch[3])
    if (m >= 0 && m <= 11 && d >= 1 && d <= 31) {
      return new Date(Date.UTC(y, m, d))
    }
  }

  return null
}

/**
 * Get the time portion of a serial number as components.
 * The fractional part of an Excel serial represents time within the day.
 *
 * @param serial - Excel serial number (only the fractional part is used)
 * @returns Time components
 */
export function serialToTime(serial: number): {
  hours: number
  minutes: number
  seconds: number
  milliseconds: number
} {
  // Extract fractional part
  const frac = Math.abs(serial) % 1

  // Total milliseconds in the day
  const totalMs = Math.round(frac * MS_PER_DAY)

  const hours = Math.floor(totalMs / 3_600_000)
  const minutes = Math.floor((totalMs % 3_600_000) / 60_000)
  const seconds = Math.floor((totalMs % 60_000) / 1_000)
  const milliseconds = totalMs % 1_000

  return { hours, minutes, seconds, milliseconds }
}

/**
 * Convert time components to an Excel serial fraction.
 *
 * @param hours - Hours (0-23)
 * @param minutes - Minutes (0-59)
 * @param seconds - Seconds (0-59), default 0
 * @param milliseconds - Milliseconds (0-999), default 0
 * @returns Fractional serial number (0 to <1)
 */
export function timeToSerial(
  hours: number,
  minutes: number,
  seconds: number = 0,
  milliseconds: number = 0,
): number {
  const totalMs = hours * 3_600_000 + minutes * 60_000 + seconds * 1_000 + milliseconds
  return totalMs / MS_PER_DAY
}
