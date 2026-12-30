import { XmlError } from "../errors"

// ── Public Types ──────────────────────────────────────────────────

export interface XmlElement {
  tag: string
  /** Local name without namespace prefix */
  local: string
  /** Namespace prefix (e.g. "x" from "x:row") */
  prefix: string
  attrs: Record<string, string>
  children: XmlNode[]
  text?: string
}

export type XmlNode = XmlElement | string

/** SAX-style callbacks */
export interface SaxHandlers {
  onOpenTag?: (tag: string, attrs: Record<string, string>) => void
  onCloseTag?: (tag: string) => void
  /**
   * Text content. {@link parseSaxStream} may split a *very* long run
   * (larger than {@link SAX_TEXT_FLUSH_CHARS}) across several calls rather
   * than holding it all in one buffer, so handlers should accumulate text
   * until the enclosing element closes instead of assigning it. Splits
   * never land inside an entity reference or a surrogate pair.
   */
  onText?: (text: string) => void
  onCData?: (text: string) => void
}

// ── Constants ─────────────────────────────────────────────────────

const ENTITY_MAP: Record<string, string> = {
  amp: "&",
  lt: "<",
  gt: ">",
  quot: '"',
  apos: "'",
}

// ── End-of-line normalization ─────────────────────────────────────

/**
 * Normalize literal line endings, as XML 1.0 §2.11 requires.
 *
 * A processor must turn a literal CRLF, and a literal lone CR, into a
 * single LF *before* the application sees the content. hucre's writer has
 * always known this — it escapes CR as `&#13;` precisely so a deliberate
 * one survives — and the parser did not, so the two disagreed.
 *
 * Excel writes a multi-line cell with a literal CRLF inside `<t>`, so
 * `readXlsx` returned `"line one\r\nline two"` where the same authored
 * workbook saved as XLSB (which stores a bare LF) gave
 * `"line one\nline two"`. One cell, two containers, two strings. See
 * #493.
 *
 * This runs on the raw source text, before entity decoding, which is the
 * order the spec gives and the reason it is a separate pass: `&#13;` is a
 * *character reference*, not a literal line ending, and must come through
 * as CR untouched.
 */
function normalizeEol(text: string): string {
  if (text.indexOf("\r") === -1) return text
  return text.replace(/\r\n?/g, "\n")
}

// ── Entity Decoding ───────────────────────────────────────────────

function decodeEntities(text: string): string {
  if (text.indexOf("&") === -1) return text

  return text.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[a-zA-Z]+);/g, (match, ref: string) => {
    if (ref.charCodeAt(0) === 35 /* # */) {
      // Numeric entity
      const code =
        ref.charCodeAt(1) === 120 /* x */ || ref.charCodeAt(1) === 88 /* X */
          ? parseInt(ref.slice(2), 16)
          : parseInt(ref.slice(1), 10)
      if (Number.isNaN(code)) return match
      // A numeric reference outside the Unicode range (> 0x10FFFF) would make
      // String.fromCodePoint throw a raw RangeError, escaping the library's
      // error contract on hostile input. Leave such references unexpanded.
      if (code < 0 || code > 0x10ffff) return match
      return String.fromCodePoint(code)
    }
    return ENTITY_MAP[ref] ?? match
  })
}

/**
 * Decode OOXML `_xHHHH_` escape sequences used by Excel in shared strings.
 * Example: `_x000D_` → `\r`, `_x000A_` → `\n`
 */
export function decodeOoxmlEscapes(text: string): string {
  if (text.indexOf("_x") === -1) return text

  return text.replace(/_x([0-9A-Fa-f]{4})_/g, (_match, hex: string) => {
    return String.fromCharCode(parseInt(hex, 16))
  })
}

// ── Attribute Parsing ─────────────────────────────────────────────

function parseAttrs(raw: string, i: number, len: number, plain: boolean): Record<string, string> {
  const attrs: Record<string, string> = {}

  while (i < len) {
    // Skip whitespace
    while (i < len && isWhitespace(raw.charCodeAt(i))) i++
    if (i >= len) break

    // Read attribute name
    const nameStart = i
    while (i < len && raw.charCodeAt(i) !== 61 /* = */ && !isWhitespace(raw.charCodeAt(i))) i++
    const name = raw.slice(nameStart, i)
    if (!name) break

    // Skip whitespace around =
    while (i < len && isWhitespace(raw.charCodeAt(i))) i++
    if (i >= len || raw.charCodeAt(i) !== 61 /* = */) {
      // Boolean attribute (no value) — store with empty string
      attrs[name] = ""
      continue
    }
    i++ // skip =
    while (i < len && isWhitespace(raw.charCodeAt(i))) i++

    if (i >= len) break

    // An unquoted value is not valid XML, but is read up to whitespace.
    const quote = raw.charCodeAt(i)
    const quoted = quote === 34 /* " */ || quote === 39 /* ' */
    if (quoted) i++
    const valStart = i
    while (i < len && !(quoted ? raw.charCodeAt(i) === quote : isWhitespace(raw.charCodeAt(i)))) i++
    const value = raw.slice(valStart, i)
    attrs[name] = plain ? value : decodeEntities(normalizeEol(value))
    if (quoted) i++
  }

  return attrs
}

// ── Tag Name Splitting ────────────────────────────────────────────

function splitTagName(tag: string): { local: string; prefix: string } {
  const colon = tag.indexOf(":")
  if (colon === -1) return { local: tag, prefix: "" }
  return { prefix: tag.slice(0, colon), local: tag.slice(colon + 1) }
}

// ── Character Helpers ─────────────────────────────────────────────

function isWhitespace(code: number): boolean {
  return code === 32 || code === 9 || code === 10 || code === 13
}

// ── SAX Parser ────────────────────────────────────────────────────

/**
 * SAX-style streaming XML parser. Calls handlers as elements are encountered.
 * No DOM construction — minimal memory footprint.
 */
export function parseSax(xml: string, handlers: SaxHandlers): void {
  // Strip UTF-8 BOM (U+FEFF) if present at the start of the input
  const input = xml.charCodeAt(0) === 0xfeff ? xml.slice(1) : xml
  processSaxBuffer(input, handlers, true, true, true)
}

// ── Streaming SAX Parser ─────────────────────────────────────────

/** Feed UTF-8 fragments one at a time, then call with no argument at EOF.
 * Pull-based row consumers drain their output before feeding the next fragment.
 */
export function createSaxDecoder(
  handlers: SaxHandlers,
  strict: boolean,
): (chunk?: Uint8Array) => void {
  const decoder = new TextDecoder("utf-8")
  let buf = ""
  let bomStripped = false
  let inText = false
  return (chunk) => {
    const final = chunk === undefined
    const piece = decoder.decode(chunk, { stream: !final })
    buf += piece
    if (!bomStripped && buf.length) {
      if (buf.charCodeAt(0) === 0xfeff) buf = buf.slice(1)
      bomStripped = true
    }
    // Rescanning a held text run for every chunk costs its length each time.
    if (inText && !final && buf.length <= SAX_TEXT_FLUSH_CHARS && !piece.includes("<")) return
    buf = processSaxBuffer(buf, handlers, final, strict)
    inText = buf !== "" && buf.charCodeAt(0) !== 60 /* < */
  }
}

/**
 * SAX parser that consumes a ReadableStream<Uint8Array> in chunks.
 * Calls handlers incrementally as XML constructs are completed.
 * Handles chunk boundaries that split tags or text content.
 */
export async function parseSaxStream(
  stream: ReadableStream<Uint8Array>,
  handlers: SaxHandlers,
  options?: { strict?: boolean },
): Promise<void> {
  const feed = createSaxDecoder(handlers, options?.strict ?? false)
  const reader = stream.getReader()
  // Handlers are expected to throw (the XLSX row parser aborts that way),
  // and so is the source stream. Either way the reader has to be released,
  // or the ZIP / decompression stream underneath it stays locked for the
  // life of the process.
  try {
    for (;;) {
      const { done, value } = await reader.read()
      if (done) break
      feed(value)
    }
    feed()
  } finally {
    // A tee'd branch's cancel() settles only once its sibling cancels or ends.
    reader.cancel().catch(() => {})
    try {
      reader.releaseLock()
    } catch {
      // ignore
    }
  }
}

/**
 * How much text may pile up at the end of a chunk before the streaming
 * parser flushes it instead of carrying it into the next chunk.
 *
 * The carried remainder is re-copied on every chunk, so a single text run
 * that spans the whole document costs O(n²): measured, one 32 MiB run took
 * 25 s against 0.4 s for 4 MiB. Flushing bounds the remainder and makes it
 * linear.
 *
 * 256 KiB is well past any legitimate single text node in a spreadsheet
 * part (an Excel cell tops out at 32,767 characters), so ordinary
 * documents still see exactly one `onText` call per run and nothing about
 * their parse changes.
 */
export const SAX_TEXT_FLUSH_CHARS: number = 256 * 1024

/** Longest run treated as a possibly-incomplete entity reference (`&#x1F600;` is 9). */
const MAX_ENTITY_CHARS = 64

/**
 * Largest index in `[from, to)` at which a text run can be cut without
 * corrupting it: never inside an entity reference, never between the two
 * halves of a surrogate pair. Returns `from` when no safe cut exists.
 */
function safeTextSplit(buf: string, from: number, to: number): number {
  let cut = to
  // An unterminated '&' near the end may be the start of an entity that
  // continues in the next chunk — hold it back. Beyond MAX_ENTITY_CHARS it
  // cannot be one, and backing off forever would restore the O(n²) we're
  // fixing.
  const amp = buf.lastIndexOf("&", cut - 1)
  if (amp >= from && to - amp <= MAX_ENTITY_CHARS && buf.indexOf(";", amp) === -1) {
    cut = amp
  }
  const last = cut > from ? buf.charCodeAt(cut - 1) : 0
  if (last >= 0xd800 && last <= 0xdbff)
    cut-- // don't orphan a high surrogate
  // A CRLF must not be cut in half either. `normalizeEol` runs per piece
  // and rewrites a lone CR to LF, so a cut between the CR and its LF
  // turns one line ending into two — a spurious blank line in a cell,
  // on the streaming driver only, and only in a text run long enough to
  // be flushed. Holding the CR back costs one character.
  else if (last === 13 /* \r */) cut--
  return cut > from ? cut : from
}

/**
 * What to do with a construct the buffer ends in the middle of.
 *
 * Mid-stream it is simply incomplete: hand it back and wait for the next
 * chunk. At the end of the input there is no next chunk, so it is the
 * same malformed document `parseSax` refuses — but only a caller that
 * asked for `strict` is told so.
 *
 * The split exists because the two callers want different things. The
 * row streamers have never had an error contract for a truncated
 * document; they drop the unfinished construct and let the caller notice
 * the missing rows, and changing that would change what
 * `streamXlsxRows` does for everyone. The worksheet reader cannot afford
 * it: since #503 it parses a part over the string ceiling with the same
 * handlers as the buffered parse, so if it stayed lenient a truncated
 * 589 MB worksheet would return a short `Sheet` with no error while the
 * identical part under the ceiling threw. Two drivers over one handler
 * set have to agree about failure as well as about success.
 */
function endOfInput(
  reject: boolean,
  buf: string,
  i: number,
  message: string,
  whole: boolean,
): string {
  if (reject) {
    // Only the synchronous driver has all preceding lines available.
    if (whole) {
      let line = 1
      let start = 0
      for (let j = 0; j < i; j++) {
        if (buf.charCodeAt(j) === 10) {
          line++
          start = j + 1
        }
      }
      message += ` at line ${line}, column ${i - start + 1}`
    }
    throw new XmlError(message)
  }
  return buf.slice(i)
}

/**
 * Process as much XML as possible from the buffer.
 * Returns the unprocessed remainder (incomplete tag/text at chunk boundary).
 * When `final` is true, all remaining content must be processable.
 */
function processSaxBuffer(
  buf: string,
  handlers: SaxHandlers,
  final: boolean,
  strict: boolean,
  whole = false,
): string {
  let i = 0
  const len = buf.length
  // Most spreadsheet XML has no reference and no CR, so ask once, not per value.
  const plain = !/[&\r]/.test(buf)

  while (i < len) {
    if (buf.charCodeAt(i) === 60 /* < */) {
      const next = i + 1 < len ? buf.charCodeAt(i + 1) : -1

      if (next === -1 && !final) {
        // Incomplete: just '<' at end of chunk
        return buf.slice(i)
      }

      if (next === 33 /* ! */) {
        // Comment or CDATA
        if (buf.slice(i, i + 4) === "<!--") {
          const end = buf.indexOf("-->", i + 4)
          if (end === -1) {
            return endOfInput(final && strict, buf, i, "Unterminated comment", whole)
          }
          i = end + 3
          continue
        }
        if (buf.slice(i, i + 9) === "<![CDATA[") {
          const end = buf.indexOf("]]>", i + 9)
          if (end === -1) {
            return endOfInput(final && strict, buf, i, "Unterminated CDATA section", whole)
          }
          const text = buf.slice(i + 9, end)
          handlers.onCData?.(text)
          handlers.onText?.(text)
          i = end + 3
          continue
        }
        // Could be incomplete CDATA/comment marker
        if (!final && len - i < 9) {
          return buf.slice(i)
        }
        // DOCTYPE or other declaration — skip
        const end = buf.indexOf(">", i + 2)
        if (end === -1) {
          return endOfInput(final && strict, buf, i, "Unterminated declaration", whole)
        }
        i = end + 1
        continue
      }

      if (next === 63 /* ? */) {
        // Processing instruction: <?...?>
        const end = buf.indexOf("?>", i + 2)
        if (end === -1) {
          return endOfInput(final && strict, buf, i, "Unterminated processing instruction", whole)
        }
        i = end + 2
        continue
      }

      if (next === 47 /* / */) {
        // Closing tag: </tagName>
        const end = buf.indexOf(">", i + 2)
        if (end === -1) {
          return endOfInput(final && strict, buf, i, "Unterminated closing tag", whole)
        }
        const tag = buf.slice(i + 2, end).trim()
        handlers.onCloseTag?.(tag)
        i = end + 1
        continue
      }

      // Opening tag — find end, handling > inside attribute values
      let j = i + 1
      let inQuote = 0
      while (j < len) {
        const c = buf.charCodeAt(j)
        if (inQuote) {
          if (c === inQuote) inQuote = 0
        } else if (c === 34 /* " */ || c === 39 /* ' */) {
          inQuote = c
        } else if (c === 62 /* > */) {
          break
        }
        j++
      }
      if (j >= len) {
        // Tag not complete in this chunk
        return endOfInput(final && strict, buf, i, "Unterminated opening tag", whole)
      }

      const selfClosing = buf.charCodeAt(j - 1) === 47 /* / */
      // Scan the name and attributes in place. A worksheet has several
      // tags per cell, so avoid allocating tag body and attribute substrings.
      const end = selfClosing ? j - 1 : j
      let nameEnd = i + 1
      while (nameEnd < end && !isWhitespace(buf.charCodeAt(nameEnd))) nameEnd++
      const tag = buf.slice(i + 1, nameEnd)
      const attrs = nameEnd < end ? parseAttrs(buf, nameEnd + 1, end, plain) : {}

      handlers.onOpenTag?.(tag, attrs)
      if (selfClosing) {
        handlers.onCloseTag?.(tag)
      }

      i = j + 1
      continue
    }

    // Text content — read until '<' or end of buffer
    const textStart = i
    while (i < len && buf.charCodeAt(i) !== 60 /* < */) i++

    if (i >= len && !final) {
      // Text might continue in the next chunk — hold it. A run longer than
      // SAX_TEXT_FLUSH_CHARS would be re-copied on every chunk from here on
      // (quadratic), so flush what is safe to emit and keep only the tail.
      if (len - textStart > SAX_TEXT_FLUSH_CHARS) {
        const cut = safeTextSplit(buf, textStart, len)
        if (cut > textStart) {
          handlers.onText?.(decodeEntities(normalizeEol(buf.slice(textStart, cut))))
          return buf.slice(cut)
        }
      }
      return buf.slice(textStart)
    }

    const rawText = buf.slice(textStart, i)
    if (rawText) {
      handlers.onText?.(plain ? rawText : decodeEntities(normalizeEol(rawText)))
    }
  }

  return ""
}

// ── DOM-style Parser ──────────────────────────────────────────────

/**
 * Parse an XML string into a tree of XmlElement nodes.
 * Uses parseSax internally for a single-pass parse.
 */
export function parseXml(xml: string): XmlElement {
  return parseDocument(xml)
}

/** Visit each complete child of the document element without retaining siblings.
 * Callbacks can run before a later XML error, so publish results only on success.
 */
export function visitXmlChildren(xml: string, visit: (child: XmlElement) => void): void {
  parseDocument(xml, visit)
}

function parseDocument(xml: string, visit?: (child: XmlElement) => void): XmlElement {
  const builder = documentBuilder(visit)
  parseSax(xml, builder.handlers)
  return builder.finish()
}

/** Like visitXmlChildren, with strict EOF checks across arbitrary byte boundaries. */
export async function visitXmlChildrenStream(
  stream: ReadableStream<Uint8Array>,
  visit: (child: XmlElement) => void,
): Promise<void> {
  const builder = documentBuilder(visit)
  await parseSaxStream(stream, builder.handlers, { strict: true })
  builder.finish()
}

/** A tree builder that drops each closed element `consume` takes, so it is never retained. */
export function createTreeBuilder(consume: (el: XmlElement, ancestors: XmlElement[]) => boolean): {
  handlers: SaxHandlers
  finish: () => XmlElement
} {
  return documentBuilder(undefined, consume)
}

function documentBuilder(
  visit?: (child: XmlElement) => void,
  consume?: (el: XmlElement, ancestors: XmlElement[]) => boolean,
) {
  const root: XmlElement = {
    tag: "",
    local: "",
    prefix: "",
    attrs: {},
    children: [],
  }

  const stack: XmlElement[] = [root]

  let documentElement: XmlElement | undefined
  const handlers: SaxHandlers = {
    onOpenTag(tag, attrs) {
      const { local, prefix } = splitTagName(tag)
      const el: XmlElement = { tag, local, prefix, attrs, children: [] }
      const parent = stack[stack.length - 1]
      if (parent === root) documentElement ??= el
      if (!visit || parent !== documentElement) parent.children.push(el)
      stack.push(el)
    },
    onCloseTag(tag) {
      if (stack.length <= 1) {
        throw new XmlError("Unexpected closing tag: no matching open tag")
      }
      const el = stack[stack.length - 1]
      // A mismatched close tag (</b> closing <a>) means the document is
      // malformed; mis-nesting silently would corrupt the parsed tree.
      if (el.tag !== tag) {
        throw new XmlError(`Mismatched closing tag: expected </${el.tag}> but found </${tag}>`)
      }
      stack.pop()
      if (visit && stack[stack.length - 1] === documentElement) visit(el)
      if (consume?.(el, stack)) stack[stack.length - 1].children.pop()
    },
    onText(text) {
      const parent = stack[stack.length - 1]
      if (!visit || parent !== documentElement) {
        parent.children.push(text)
        if (parent !== root) parent.text = (parent.text ?? "") + text
      }
    },
  }

  return { handlers, finish }

  function finish(): XmlElement {
    // Any unclosed elements left on the stack mean the document was truncated
    // mid-element; parsing "successfully" with silently missing data is worse
    // than a clear error.
    if (stack.length > 1) {
      const unclosed = stack[stack.length - 1].tag
      throw new XmlError(`Unexpected end of document: unclosed element <${unclosed}>`)
    }

    // The root wrapper should have exactly one real child (the document element)
    if (root.children.length === 0) {
      throw new XmlError("Empty document: no root element found")
    }

    if (documentElement) return documentElement
    throw new XmlError("No root element found in document")
  }
}
