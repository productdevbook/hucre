// ODF automatic styles: cell and text formats, data styles, and the column,
// row and table properties.

import type {
  BorderLineStyle,
  BorderSide,
  CellProtection,
  CellStyle,
  Color,
  FontStyle,
} from "../_types"
import {
  dropIllegalXmlChars,
  xmlElement,
  xmlSelfClose,
  xmlEscape as escapeXmlText,
} from "../xml/writer"

/**
 * Escape text content for an ODF document.
 *
 * The whole of this file — and the two streaming ODS writers, which
 * import this — goes through here rather than calling `xmlEscape`
 * directly, so that the carriage-return spelling is decided once.
 *
 * ODF has no `_xHHHH_` convention. Sharing the XLSX escaper meant a
 * string with a CR in it was written as `_x000D_` and read back with the
 * escape still in it — and LibreOffice showed the same seven characters,
 * because to anything that is not Excel that is all they are. The same
 * goes for control characters XML cannot carry: they are dropped.
 */
export function odsEscape(text: string): string {
  return escapeXmlText(text, "charRef")
}

// ── Number Format Translation ───────────────────────────────────────
//
// Translate an Excel-style format code (e.g. "0.00%", "yyyy-mm-dd",
// "[HH]:MM") into an ODS data-style element from the
// `urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0` namespace.
//
// ODS data styles are wrappers — the actual presentation lives in
// child `<number:number>`, `<number:year>`, `<number:hours>` etc
// elements that describe each token of the formatted output. A cell
// references a data style by name through `style:data-style-name` on
// its `<style:style>` element.

type OdsNumFmtKind = "number" | "percentage" | "currency" | "date" | "time" | "text"

interface OdsNumFmtDef {
  /** Element local name (no namespace prefix) */
  kind: OdsNumFmtKind
  /** Children of the data-style element, in document order */
  children: string[]
  /** Extra attributes on the data-style root (e.g. `number:truncate-on-overflow`) */
  attrs?: Record<string, string>
}

function isDateFormat(code: string): boolean {
  // Strip locale / colour tags / bracketed duration tokens so they don't
  // interfere — `[HH]`, `[red]`, `[$$-409]` are not date markers.
  const stripped = code.replace(/\[[^\]]*\]/g, "")
  if (/[yY]/.test(stripped) || /[dD]/.test(stripped)) return true

  // `mmm` and `mmmm` are the month-name formats and are always dates —
  // the same rule `isDateFormat` in `src/_date.ts` ends with, which every
  // reader uses to tell a date cell from a number. This copy did not have
  // it, so `mmm` reached the plain-number branch, found no `#` or `0` to
  // work with, and became literal text: a cell formatted `mmm` displayed
  // the letters "mmm" rather than "Mar".
  //
  // A lone `m` or `mm` stays out, in both. After an `h` it is minutes,
  // and there is nothing in the code itself to settle it.
  return /m{3,}/i.test(stripped)
}

function isTimeFormat(code: string): boolean {
  // Bracketed [h], [m], [s] always mean elapsed-time, otherwise the bare
  // letters h or s mark a clock-style time. Excel uses `m` for both month
  // and minute; we let the date check above win when only `m` is present.
  if (/\[[hHmMsS]+\]/.test(code)) return true
  if (/[hHsS]/.test(code)) return true
  return false
}

function isPercentageFormat(code: string): boolean {
  // Strip quoted literals so a literal "%" inside a string doesn't trigger
  // The second replace strips every backslash-escaped character, `\%`
  // included, so a surviving `%` is never escaped and needs no lookbehind
  // (Safari < 16.4 throws a SyntaxError on one at module load, #591).
  return /%/.test(code.replace(/"[^"]*"/g, "").replace(/\\./g, ""))
}

function detectCurrencySymbol(code: string): string | undefined {
  // [$<symbol>-<locale>] form, e.g. [$$-409], [$€-2], [$£-809]
  const bracketed = code.match(/\[\$([^-\]]*)(?:-[^\]]*)?\]/)
  if (bracketed && bracketed[1]) return bracketed[1]
  // "$" or "€" etc. as a quoted literal
  const quoted = code.match(/"([^"]+)"/)
  if (quoted && /[$€£¥₺₽₹]/.test(quoted[1])) return quoted[1]
  // Bare $ or another symbol, outside any bracketed section. Excel's
  // built-in date and time formats carry a locale tag like [$-F800], and
  // scanning the whole code found the `$` inside it — so the long-date
  // format became a currency style and every date token was lost. See
  // #390.
  const outsideBrackets = code.replace(/\[[^\]]*\]/g, "")
  const bare = outsideBrackets.match(/[$€£¥₺₽₹]/)
  if (bare) return bare[0]
  return undefined
}

/**
 * How many digits a number format always shows, and how many at most.
 *
 * `0` is a digit that is always shown, `#` one shown only if there is
 * something to show — so `#.##` displays 1234.5 as "1234.5" and `0.00`
 * as "1234.50". ODF carries both counts: `number:decimal-places` is the
 * maximum and `number:min-decimal-places` the minimum, with
 * `number:min-integer-digits` doing the same job left of the point.
 *
 * #535 recorded the distinction as one ODS could not carry. It can; the
 * writer was simply emitting one count and a hardcoded `1`.
 */
function digitCounts(code: string): {
  minInteger: number
  minDecimals: number
  maxDecimals: number
} {
  // Only the first section — Excel's `positive;negative;zero` are
  // separate styles, and the caller has already split them.
  // Bracketed sections and quoted text are not digits: the locale id in
  // `[$€-407] #,##0.00` would otherwise be read as a one-digit number.
  const section = (code.split(";")[0] ?? "").replace(/\[[^\]]*\]|"[^"]*"/g, "")
  const digits = section.match(/[0#?]+(?:,[0#?]+)*(?:\.[0#?]+)?/)?.[0] ?? ""
  const [integerPart = "", decimalPart = ""] = digits.split(".")

  return {
    // `?` is a digit-or-space placeholder; it holds a position, so it
    // counts as shown for this purpose.
    minInteger: (integerPart.match(/[0?]/g) ?? []).length,
    minDecimals: (decimalPart.match(/[0?]/g) ?? []).length,
    maxDecimals: decimalPart.length,
  }
}

function hasGrouping(code: string): boolean {
  // A comma between digit placeholders with three after it is the
  // thousands separator. Matching only `#,##0` and `0,000` missed
  // `#,###` — a wholly optional grouped integer — which then lost its
  // separator entirely and came back as `0`.
  //
  // The three placeholders matter: a trailing `0,,` is Excel's
  // scale-by-millions, not grouping, and has nothing after the commas.
  return /[0#?],[0#?]{3}/.test(code)
}

/**
 * A scientific format, and the widths ODF needs to describe it.
 *
 * Excel spells it `0.00E+00`: digits, then `E` with a sign, then the
 * exponent's own digits. ODF has `<number:scientific-number>` for this,
 * and without it the exponent is simply lost — the code fell through to
 * the plain-number branch, which reads the decimals and nothing else, so
 * `0.00E+00` became `0.00` and the file displayed a plain decimal in
 * LibreOffice as well.
 *
 * Quoted literals are stripped first: `"EUR "#,##0.00` has an `E` in it
 * and is not scientific.
 */
function parseScientificFormat(code: string):
  | {
      decimals: number
      integerDigits: number
      exponentDigits: number
      /** `E+` forces a sign on a positive exponent; `E-` does not. */
      forcedSign: boolean
      /** 3 for engineering notation (`##0.0E+0`), 1 otherwise. */
      interval: number
    }
  | undefined {
  const unquoted = code.replace(/"[^"]*"/g, "").replace(/\\./g, "")
  const match = unquoted.match(/^([#0]*)(?:\.([0#]+))?[Ee]([+-])([0#]+)$/)
  if (!match) return undefined

  // `min-integer-digits` counts the mandatory digits — the `0`s. `##0.0E+0`
  // asks for engineering notation, where the integer part steps in threes;
  // ODF expresses that with `number:exponent-interval`, which this does not
  // write, so such a code comes back as `0.0E+0`.
  const integerRun = match[1] ?? ""
  const integerDigits = (integerRun.match(/0/g) ?? []).length
  return {
    integerDigits: Math.max(integerDigits, 1),
    decimals: match[2]?.length ?? 0,
    exponentDigits: match[4]!.length,
    forcedSign: match[3] === "+",
    // `##0` asks for the integer part to stay between 1 and 999, which
    // is engineering notation: the exponent steps in threes. ODF says
    // that with `number:exponent-interval`, and the run's length is the
    // step. Anything else is a step of one.
    interval: integerRun.length > 1 ? integerRun.length : 1,
  }
}

/** Build a `<number:number>` child for numeric / percentage / currency styles */
function buildNumberChild(code: string, grouping: boolean): string {
  const { minInteger, minDecimals, maxDecimals } = digitCounts(code)
  const attrs: Record<string, string> = {
    "number:decimal-places": String(maxDecimals),
    "number:min-decimal-places": String(minDecimals),
    "number:min-integer-digits": String(minInteger),
  }
  if (grouping) attrs["number:grouping"] = "true"
  return xmlSelfClose("number:number", attrs)
}

/** Translate a date-format code into a sequence of `<number:*>` children */
function buildDateChildren(code: string): string[] {
  const out: string[] = []
  // Tokenise: longest matches first. Bracketed elapsed tokens like `[hh]`
  // collapse onto the same hour/minute/second elements but with style:long
  // when two letters are present.
  const tokenRegex =
    /\[[hH]{1,2}\]|\[[mM]{1,2}\]|\[[sS]{1,2}\]|yyyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|AM\/PM|am\/pm|"[^"]*"|\\.|./g

  // Heuristic: an `m` token is treated as minute when the previous non-literal
  // token is hours, otherwise as month.
  let lastWasHours = false
  let nextIsSeconds = false
  const tokens: string[] = []
  let match: RegExpExecArray | null
  while ((match = tokenRegex.exec(code)) !== null) {
    tokens.push(match[0])
  }

  for (let i = 0; i < tokens.length; i++) {
    const tok = tokens[i]
    const lower = tok.toLowerCase()
    nextIsSeconds = false
    for (let j = i + 1; j < tokens.length; j++) {
      const t = tokens[j].toLowerCase()
      if (t === "s" || t === "ss") {
        nextIsSeconds = true
        break
      }
      if (
        t === "h" ||
        t === "hh" ||
        t === "m" ||
        t === "mm" ||
        t === "d" ||
        t === "dd" ||
        t === "yyyy" ||
        t === "yy"
      )
        break
    }

    // Bracketed elapsed tokens: `[h]`, `[hh]`, `[m]`, `[mm]`, `[s]`, `[ss]`.
    if (/^\[[hH]{1,2}\]$/.test(tok)) {
      const long = tok.length === 4 // `[hh]` -> 4 chars
      const attrs: Record<string, string> = {}
      if (long) attrs["number:style"] = "long"
      out.push(xmlSelfClose("number:hours", attrs))
      lastWasHours = true
      continue
    }
    if (/^\[[mM]{1,2}\]$/.test(tok)) {
      const long = tok.length === 4
      const attrs: Record<string, string> = {}
      if (long) attrs["number:style"] = "long"
      out.push(xmlSelfClose("number:minutes", attrs))
      lastWasHours = false
      continue
    }
    if (/^\[[sS]{1,2}\]$/.test(tok)) {
      const long = tok.length === 4
      const attrs: Record<string, string> = {}
      if (long) attrs["number:style"] = "long"
      out.push(xmlSelfClose("number:seconds", attrs))
      lastWasHours = false
      continue
    }

    if (lower === "yyyy") {
      out.push(xmlSelfClose("number:year", { "number:style": "long" }))
      lastWasHours = false
    } else if (lower === "yy") {
      out.push(xmlSelfClose("number:year"))
      lastWasHours = false
    } else if (lower === "mmmm") {
      out.push(xmlSelfClose("number:month", { "number:textual": "true", "number:style": "long" }))
      lastWasHours = false
    } else if (lower === "mmm") {
      out.push(xmlSelfClose("number:month", { "number:textual": "true" }))
      lastWasHours = false
    } else if (lower === "mm" || lower === "m") {
      // minute when between hours and seconds, else month
      const isMinute = lastWasHours || nextIsSeconds
      if (isMinute) {
        const attrs: Record<string, string> = {}
        if (lower === "mm") attrs["number:style"] = "long"
        out.push(xmlSelfClose("number:minutes", attrs))
      } else {
        const attrs: Record<string, string> = {}
        if (lower === "mm") attrs["number:style"] = "long"
        out.push(xmlSelfClose("number:month", attrs))
        lastWasHours = false
      }
    } else if (lower === "dddd") {
      out.push(xmlSelfClose("number:day-of-week", { "number:style": "long" }))
      lastWasHours = false
    } else if (lower === "ddd") {
      out.push(xmlSelfClose("number:day-of-week"))
      lastWasHours = false
    } else if (lower === "dd") {
      out.push(xmlSelfClose("number:day", { "number:style": "long" }))
      lastWasHours = false
    } else if (lower === "d") {
      out.push(xmlSelfClose("number:day"))
      lastWasHours = false
    } else if (lower === "hh") {
      out.push(xmlSelfClose("number:hours", { "number:style": "long" }))
      lastWasHours = true
    } else if (lower === "h") {
      out.push(xmlSelfClose("number:hours"))
      lastWasHours = true
    } else if (lower === "ss" || lower === "s") {
      // Excel spells fractional seconds by writing the places after the
      // token — `ss.0`, `ss.00`. ODF puts the count on the element. The
      // tokeniser hands `.` and each `0` over separately, so they are
      // consumed here; left alone they fell through to the literal-text
      // branch and `hh:mm:ss.0` came back as `hh:mm:ss."0"`, a format
      // that displays the digit rather than the fraction.
      const attrs: Record<string, string> = {}
      if (lower === "ss") attrs["number:style"] = "long"

      if (tokens[i + 1] === ".") {
        let j = i + 2
        while (tokens[j] === "0") j++
        const places = j - (i + 2)
        if (places > 0) {
          attrs["number:decimal-places"] = String(places)
          i = j - 1
        }
      }

      out.push(xmlSelfClose("number:seconds", attrs))
      lastWasHours = false
    } else if (lower === "am/pm") {
      out.push(xmlSelfClose("number:am-pm"))
      lastWasHours = false
    } else if (tok.startsWith('"') && tok.endsWith('"')) {
      out.push(xmlElement("number:text", undefined, odsEscape(tok.slice(1, -1))))
    } else if (tok.startsWith("\\") && tok.length === 2) {
      out.push(xmlElement("number:text", undefined, odsEscape(tok.slice(1))))
    } else {
      // Literal separator (`-`, `/`, `:`, `.`, ` `, etc.)
      out.push(xmlElement("number:text", undefined, odsEscape(tok)))
    }
  }

  return out
}

/**
 * Split an Excel format code into its `positive;negative;zero;text`
 * sections. A `;` inside a quoted literal or a bracketed tag is part of the
 * section, not a separator.
 */
function splitFormatSections(code: string): string[] {
  const sections: string[] = []
  let current = ""
  let quoted = false
  let bracketed = false

  for (let i = 0; i < code.length; i++) {
    const ch = code[i]!
    if (ch === "\\" && i + 1 < code.length) {
      current += ch + code[++i]
      continue
    }
    if (quoted) {
      current += ch
      if (ch === '"') quoted = false
      continue
    }
    if (ch === '"') quoted = true
    else if (ch === "[") bracketed = true
    else if (ch === "]") bracketed = false
    else if (ch === ";" && !bracketed) {
      sections.push(current)
      current = ""
      continue
    }
    current += ch
  }
  sections.push(current)
  return sections
}

/** Strip Excel's non-printing directives from a run of literal text. */
function unquoteLiteral(text: string): string {
  return (
    text
      // `_x` reserves the width of `x`; `*x` repeats `x` to fill the cell —
      // both are spacing hints with no ODF equivalent and no text of their own.
      .replace(/[_*]./g, "")
      .replace(/\\(.)/g, "$1")
      .replace(/"/g, "")
  )
}

/**
 * The literal text around the `#`/`0` core of a numeric section — the `-`
 * of `-#,##0.00`, the parentheses of `(#,##0.00)`, a trailing unit. Without
 * it a negative section renders unsigned, which matters because ODF reaches
 * that section through a `<style:map>` rather than by negating.
 */
function numberLiterals(code: string): { prefix: string; suffix: string } {
  const first = code.search(/[#0?]/)
  if (first < 0) return { prefix: unquoteLiteral(code), suffix: "" }
  let last = first
  for (let i = code.length - 1; i > first; i--) {
    if (/[#0?]/.test(code[i]!)) {
      last = i
      break
    }
  }
  return {
    prefix: unquoteLiteral(code.slice(0, first)),
    suffix: unquoteLiteral(code.slice(last + 1)),
  }
}

/**
 * Convert one section of an Excel-style `numFmt` code into an ODS
 * data-style definition. Returns `undefined` for sections the writer cannot
 * translate — those are silently dropped rather than emitting an invalid
 * style.
 */
function translateNumFmt(code: string): OdsNumFmtDef | undefined {
  if (!code) return undefined

  const trimmed = code.trim()
  // `General` is the *absence* of a format, and so is the empty string.
  if (trimmed === "General" || trimmed === "") return undefined

  // `@` is not. It says "show this as text", and ODF spells that
  // `<number:text-style>` with a `<number:text-content/>` placeholder —
  // LibreOffice writes one into every document it saves. #535 recorded
  // this as a loss ODS could not carry, which was wrong; the report in
  // #547 found the spelling by crossing the grammar with a LibreOffice
  // file.
  if (trimmed === "@") {
    return { kind: "text", children: [xmlSelfClose("number:text-content")] }
  }

  // Excel's built-in date and time codes carry a locale prefix —
  // `[$-409]mmm-yy`, `[$-F800]dddd, mmmm dd, yyyy`. It is a hint about
  // which locale's month and day names to use, not content, and ODF
  // expresses that through the style's language attributes rather than
  // inline. Left in place it was serialized character by character as
  // <number:text>, so the code round-tripped as `"["$"-"4""0""9""]"mmm-yy`.
  // A currency symbol written as `[$€-407]` keeps its symbol, because
  // detectCurrencySymbol reads that form before we get here. See #390.
  //
  // A colour tag (`[Red]`) is dropped for the same reason — and dropping it
  // is what keeps `[White]0.00` from being mistaken for a time format by
  // the bare `h` in "White".
  const section = trimmed
    .replace(/\[\$-[^\]]*\]/g, "")
    .replace(/\[(?:black|blue|cyan|green|magenta|red|white|yellow|color\s*\d+)\]/gi, "")

  // Before the currency and date checks: an exponent's `E` is neither,
  // but the plain-number branch at the bottom would swallow it silently.
  const scientific = parseScientificFormat(section)
  if (scientific) {
    return {
      kind: "number",
      children: [
        xmlSelfClose("number:scientific-number", {
          "number:decimal-places": String(scientific.decimals),
          "number:min-integer-digits": String(scientific.integerDigits),
          "number:min-exponent-digits": String(scientific.exponentDigits),
          ...(scientific.forcedSign ? { "number:forced-exponent-sign": "true" } : {}),
          ...(scientific.interval > 1
            ? { "number:exponent-interval": String(scientific.interval) }
            : {}),
        }),
      ],
    }
  }

  if (isPercentageFormat(section)) {
    const grouping = hasGrouping(section)
    const children = [
      buildNumberChild(section, grouping),
      xmlElement("number:text", undefined, "%"),
    ]
    return { kind: "percentage", children }
  }

  const currency = detectCurrencySymbol(section)
  if (currency) {
    const grouping = hasGrouping(section)
    const symbol = xmlElement("number:currency-symbol", undefined, odsEscape(currency))
    const number = buildNumberChild(section, grouping)
    // Detect symbol position: leading vs trailing
    const beforeNum = /^[^0#]*(\$|\[\$|"[$€£¥₺₽₹])/.test(section)
    const children = beforeNum ? [symbol, number] : [number, symbol]
    return { kind: "currency", children, attrs: { "number:automatic-order": "true" } }
  }

  // Quoted literals are text, not tokens. In `#,##0" days"` the `d` and
  // `y` are letters in a word; in `"Sales"#,##0` the `s` is. Read as
  // tokens they made the whole code a date or time format, and
  // `buildDateChildren` then emitted every `#` and `0` as
  // `<number:text>` — so `"Sales"#,##0` came back as
  // `"Sales""#","#""#""0"`, a format with no placeholder left in it.
  //
  // `isPercentageFormat` above already strips them, and the colour tags
  // stripped further up are the same problem found earlier: `[White]`
  // was being read as a time format for the `h` in "White".
  const tokens = section.replace(/"[^"]*"/g, "").replace(/\\./g, "")

  const time = isTimeFormat(tokens)
  const date = isDateFormat(tokens)
  // Bracketed-hour durations like `[HH]:MM` are pure time; check time first.
  const isElapsed = /\[[hHmMsS]+\]/.test(tokens)
  if (isElapsed || (time && !date)) {
    const def: OdsNumFmtDef = {
      kind: "time",
      children: buildDateChildren(section),
    }
    // `[H]`, `[M]`, `[S]` request a duration presentation that doesn't wrap
    // at 24h — ODS marks this with `number:truncate-on-overflow="false"`.
    if (isElapsed) def.attrs = { "number:truncate-on-overflow": "false" }
    return def
  }
  if (date) {
    return { kind: "date", children: buildDateChildren(section) }
  }

  // Plain number
  const { prefix, suffix } = numberLiterals(section)
  const children: string[] = []
  if (prefix) children.push(xmlElement("number:text", undefined, odsEscape(prefix)))
  // A section with no `#`/`0` at all is pure literal text — Excel's third
  // section is often `"-"` for zero — and gets no <number:number> child.
  if (/[#0?]/.test(section)) {
    children.push(buildNumberChild(section, hasGrouping(section)))
  } else if (children.length === 0) {
    return undefined
  }
  if (suffix) children.push(xmlElement("number:text", undefined, odsEscape(suffix)))
  return { kind: "number", children }
}

/** Whether a format shows a time of day, a duration, or something else. */
export function timeKind(numFmt: string | undefined): "clock" | "elapsed" | "other" | undefined {
  if (!numFmt || numFmt === "General") return undefined
  const def = translateNumFmt(splitFormatSections(numFmt)[0]!)
  if (def?.kind !== "time") return "other"
  return def.attrs ? "elapsed" : "clock"
}

// ── Style Generation ────────────────────────────────────────────────

/** Excel's line styles in the spelling Calc writes and reads back. */
const BORDER_LINES: Record<BorderLineStyle, string> = {
  hair: "0.06pt solid",
  thin: "0.74pt solid",
  medium: "1.76pt solid",
  thick: "2.49pt solid",
  double: "1.76pt double-thin",
  dotted: "0.74pt dotted",
  dashed: "0.74pt dashed",
  mediumDashed: "1.76pt dashed",
  dashDot: "0.74pt dash-dot",
  mediumDashDot: "1.76pt dash-dot",
  slantDashDot: "1.76pt dash-dot",
  dashDotDot: "0.74pt dash-dot-dot",
  mediumDashDotDot: "1.76pt dash-dot-dot",
}

export function odsColor(color: Color | undefined): string | undefined {
  // OOXML colours may carry an alpha byte, which ODF has no place for.
  return color?.rgb ? `#${color.rgb.slice(-6)}` : undefined
}

/**
 * The `<style:text-properties>` attributes a font maps onto. Shared by cell
 * styles and by the `text`-family styles rich-text runs reference, so a run
 * and a whole-cell font of the same description serialize identically.
 */
function fontTextProps(font: FontStyle | undefined): Record<string, string> {
  const props: Record<string, string> = {}
  if (!font) return props
  if (font.name) {
    const quoted = /^[A-Za-z][\w-]*$/.test(font.name) ? font.name : `'${font.name}'`
    props["fo:font-family"] = dropIllegalXmlChars(quoted)
  }
  if (font.bold) props["fo:font-weight"] = "bold"
  if (font.italic) props["fo:font-style"] = "italic"
  if (font.size) props["fo:font-size"] = `${font.size}pt`
  if (font.underline) {
    props["style:text-underline-style"] = "solid"
    if (String(font.underline).startsWith("double")) props["style:text-underline-type"] = "double"
    props["style:text-underline-width"] = "auto"
    props["style:text-underline-color"] = "font-color"
  }
  if (font.strikethrough) props["style:text-line-through-style"] = "solid"
  if (font.vertAlign) {
    props["style:text-position"] = font.vertAlign === "superscript" ? "super 58%" : "sub 58%"
  }
  const color = odsColor(font.color)
  if (color) props["fo:color"] = color
  return props
}

const TEXT_ALIGN: Partial<Record<string, string>> = {
  left: "start",
  fill: "start",
  right: "end",
  center: "center",
  centerContinuous: "center",
  justify: "justify",
  distributed: "justify",
}

/** One Excel indent level as Calc measures it: 10px. */
export const INDENT_POINTS = 7.5

/** What differs from a cell that states nothing: locked and showing its formula. */
function cellProtect({ locked = true, hidden = false }: CellProtection): string {
  if (!hidden) return locked ? "protected" : "none"
  return locked ? "protected formula-hidden" : "formula-hidden"
}

/** The property elements of a cell style, empty when nothing shows. */
function cellStyleChildren(style: CellStyle): string[] {
  const cell: Record<string, string> = {}
  const background = style.fill?.type === "pattern" && odsColor(style.fill.fgColor)
  if (background) cell["fo:background-color"] = background

  const { border, alignment, protection } = style
  if (protection) cell["style:cell-protect"] = cellProtect(protection)
  if (alignment?.shrinkToFit) cell["style:shrink-to-fit"] = "true"
  const rotation = alignment?.textRotation
  // 255 is Excel's stacked text; above 90 it turns clockwise.
  if (rotation === 255) cell["style:direction"] = "ttb"
  else if (rotation && rotation > 0 && rotation <= 180) {
    cell["style:rotation-angle"] = String(rotation <= 90 ? rotation : 450 - rotation)
  }
  const line = (side: BorderSide) =>
    `${BORDER_LINES[side.style]} ${odsColor(side.color) ?? "#000000"}`
  for (const name of ["top", "right", "bottom", "left"] as const) {
    const side = border?.[name]
    if (!side) continue
    cell[`fo:border-${name}`] = line(side)
    // A double line states its inner width, gap and outer width.
    if (side.style === "double") cell[`style:border-line-width-${name}`] = "0.51pt 0.74pt 0.51pt"
  }
  if (border?.diagonal) {
    if (border.diagonalUp) cell["style:diagonal-bl-tr"] = line(border.diagonal)
    if (border.diagonalDown) cell["style:diagonal-tl-br"] = line(border.diagonal)
  }

  if (alignment?.wrapText) cell["fo:wrap-option"] = "wrap"
  const vertical = alignment?.vertical
  if (vertical === "top" || vertical === "bottom") cell["style:vertical-align"] = vertical
  else if (vertical === "center") cell["style:vertical-align"] = "middle"
  const align = TEXT_ALIGN[alignment?.horizontal ?? ""]
  if (align) cell["style:text-align-source"] = "fix"
  if (alignment?.horizontal === "fill") cell["style:repeat-content"] = "true"

  // The order is the grammar's, not a preference: table-cell, paragraph,
  // then text properties.
  const children: string[] = []
  if (Object.keys(cell).length > 0) {
    children.push(xmlSelfClose("style:table-cell-properties", cell))
  }
  const paragraph: Record<string, string> = {}
  if (align) paragraph["fo:text-align"] = align
  const indent = alignment?.indent
  if (indent && indent > 0) paragraph["fo:margin-left"] = `${indent * INDENT_POINTS}pt`
  const order = alignment?.readingOrder
  if (order === "ltr" || order === "rtl")
    paragraph["style:writing-mode"] = order === "ltr" ? "lr-tb" : "rl-tb"
  if (Object.keys(paragraph).length > 0) {
    children.push(xmlSelfClose("style:paragraph-properties", paragraph))
  }
  const text = fontTextProps(style.font)
  if (Object.keys(text).length > 0) {
    children.push(xmlSelfClose("style:text-properties", text))
  }
  return children
}

// ── Style Collector ────────────────────────────────────────────────

export interface StyleCollector {
  /** Lower-cased defined names, which formulas must not read as cells. */
  definedNames?: ReadonlySet<string>
  /** Map from style key → style name (e.g. "ce1") */
  styleMap: Map<string, string>
  /** Map from style name → XML element string */
  styleElements: Map<string, string>
  /** Counter for generating unique cell-style names */
  counter: number
  /** Map from numFmt code → data-style name (e.g. "N100") */
  dataStyleMap: Map<string, string>
  /** Map from data-style name → XML element string */
  dataStyleElements: Map<string, string>
  /** Counter for generating unique data-style names */
  dataStyleCounter: number
  /** Map from font key → text-style name (e.g. "T1"), for rich-text runs */
  textStyleMap: Map<string, string>
  /** Map from text-style name → XML element string */
  textStyleElements: Map<string, string>
  /** Counter for generating unique text-style names */
  textStyleCounter: number
}

export function createStyleCollector(): StyleCollector {
  return {
    styleMap: new Map(),
    styleElements: new Map(),
    counter: 1,
    dataStyleMap: new Map(),
    dataStyleElements: new Map(),
    dataStyleCounter: 100,
    textStyleMap: new Map(),
    textStyleElements: new Map(),
    textStyleCounter: 1,
  }
}

/**
 * A `text`-family style for one rich-text run. Runs reference it from
 * `<text:span text:style-name="T1">`; a run with nothing to say about its
 * font gets no style and is written as bare text.
 */
export function getOrCreateTextStyleName(collector: StyleCollector, font: FontStyle): string {
  const props = fontTextProps(font)
  if (Object.keys(props).length === 0) return ""

  const key = JSON.stringify(font)
  const existing = collector.textStyleMap.get(key)
  if (existing) return existing

  const name = `T${collector.textStyleCounter++}`
  collector.textStyleMap.set(key, name)
  collector.textStyleElements.set(
    name,
    xmlElement(
      "style:style",
      { "style:name": name, "style:family": "text" },
      xmlSelfClose("style:text-properties", props),
    ),
  )
  return name
}

/** Emit one `<number:*-style>` element and return the name it was given. */
function emitDataStyle(
  collector: StyleCollector,
  def: OdsNumFmtDef,
  extraChildren: string[] = [],
  isVolatile = false,
): string {
  const name = `N${collector.dataStyleCounter++}`
  const attrs: Record<string, string> = { "style:name": name }
  // A style only reachable through another style's <style:map> is marked
  // volatile so consumers keep it even though no cell references it.
  if (isVolatile) attrs["style:volatile"] = "true"
  if (def.attrs) Object.assign(attrs, def.attrs)

  collector.dataStyleElements.set(
    name,
    xmlElement(`number:${def.kind}-style`, attrs, [...def.children, ...extraChildren]),
  )
  return name
}

function getOrCreateDataStyleName(collector: StyleCollector, numFmt: string): string | undefined {
  const existing = collector.dataStyleMap.get(numFmt)
  if (existing) return existing

  const sections = splitFormatSections(numFmt)
  const positive = translateNumFmt(sections[0]!)
  if (!positive) return undefined

  // Excel packs up to four sections into one code — positive;negative;zero;text
  // — while ODF gives each its own data style and links them from one
  // "main" style with <style:map>. Keeping only the first section threw the
  // rest away. See #405.
  //
  // The negative section is the main style and the others hang off it, which
  // is the shape LibreOffice writes: a style reached through a map renders
  // the value as-is, so the negative section has to carry its own minus.
  // The fourth (text) section has no ODF counterpart and is dropped.
  const negative = sections.length > 1 ? translateNumFmt(sections[1]!) : undefined
  const zero = sections.length > 2 ? translateNumFmt(sections[2]!) : undefined

  let name: string
  if (!negative) {
    name = emitDataStyle(collector, positive)
  } else {
    const maps = [
      xmlSelfClose("style:map", {
        "style:condition": "value()>0",
        "style:apply-style-name": emitDataStyle(collector, positive, [], true),
      }),
    ]
    if (zero) {
      maps.push(
        xmlSelfClose("style:map", {
          "style:condition": "value()=0",
          "style:apply-style-name": emitDataStyle(collector, zero, [], true),
        }),
      )
    }
    name = emitDataStyle(collector, negative, maps)
  }

  collector.dataStyleMap.set(numFmt, name)
  return name
}

export function getOrCreateStyleName(collector: StyleCollector, style: CellStyle): string {
  const { font, fill, border, alignment, protection, numFmt } = style
  const key = JSON.stringify([font, fill, border, alignment, protection, numFmt])

  const existing = collector.styleMap.get(key)
  if (existing !== undefined) return existing

  const dataStyleName = numFmt ? getOrCreateDataStyleName(collector, numFmt) : undefined
  const children = cellStyleChildren(style)

  // A format that translates to nothing (e.g. "General") and nothing else
  // to show would be an empty `<style:style>`.
  let name = ""
  if (dataStyleName || children.length > 0) {
    name = `ce${collector.counter++}`
    const attrs: Record<string, string> = { "style:name": name, "style:family": "table-cell" }
    if (dataStyleName) attrs["style:data-style-name"] = dataStyleName
    collector.styleElements.set(name, xmlElement("style:style", attrs, children))
  }
  collector.styleMap.set(key, name)
  return name
}

/** A column, row or table style, made once per distinct property set. */
export function layoutStyleName(
  styles: Map<string, string>,
  family: "table-column" | "table-row" | "table",
  properties: Record<string, string>,
  masterPage?: string,
): string {
  const prefix = family === "table" ? "ta" : family === "table-row" ? "ro" : "co"
  const props = xmlSelfClose(`style:${family}-properties`, properties)
  const key = masterPage ? `${masterPage} ${props}` : props
  let element = styles.get(key)
  if (element === undefined) {
    const attrs = {
      "style:name": `${prefix}${styles.size + 1}`,
      "style:family": family,
      "style:master-page-name": masterPage,
    }
    element = xmlElement("style:style", attrs, props)
    styles.set(key, element)
  }
  return /style:name="([^"]+)"/.exec(element)![1]!
}
