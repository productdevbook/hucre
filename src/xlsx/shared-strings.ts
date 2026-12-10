// ── Shared Strings Parser ─────────────────────────────────────────────
// Parses xl/sharedStrings.xml — the Shared String Table (SST).

import type { XmlElement } from "../xml/parser"
import type { RichTextRun, FontStyle } from "../_types"
import { parseXml, decodeOoxmlEscapes } from "../xml/parser"

export interface SharedString {
  text: string
  richText?: RichTextRun[]
}

/**
 * Parse xl/sharedStrings.xml into an array of SharedString entries.
 * Each `<si>` element is one entry in the table.
 */
export function parseSharedStrings(xml: string): SharedString[] {
  const doc = parseXml(xml)
  const strings: SharedString[] = []

  for (const child of doc.children) {
    if (typeof child === "string") continue
    const local = child.local || child.tag

    if (local === "si") {
      strings.push(parseSiElement(child))
    }
  }

  return strings
}

/** Parse a single <si> (String Item) element */
function parseSiElement(si: XmlElement): SharedString {
  // Check if this is a simple string (<t>) or rich text (<r> elements)
  const rElements: XmlElement[] = []
  let simpleText: string | null = null

  for (const child of si.children) {
    if (typeof child === "string") continue
    const local = child.local || child.tag

    if (local === "t") {
      simpleText = extractText(child)
    } else if (local === "r") {
      rElements.push(child)
    }
  }

  // Simple string case
  if (rElements.length === 0) {
    return { text: decodeOoxmlEscapes(simpleText ?? "") }
  }

  // Rich text case — multiple <r> elements
  const richText: RichTextRun[] = []
  const textParts: string[] = []

  for (const r of rElements) {
    let runText = ""
    let font: FontStyle | undefined

    for (const rChild of r.children) {
      if (typeof rChild === "string") continue
      const rLocal = rChild.local || rChild.tag

      if (rLocal === "t") {
        runText = extractText(rChild)
      } else if (rLocal === "rPr") {
        font = parseRunProperties(rChild)
      }
    }

    const decodedText = decodeOoxmlEscapes(runText)
    textParts.push(decodedText)
    richText.push(font ? { text: decodedText, font } : { text: decodedText })
  }

  return {
    text: textParts.join(""),
    richText,
  }
}

/** Extract text content from a <t> element, respecting xml:space="preserve" */
function extractText(tElement: XmlElement): string {
  return tElement.text ?? ""
}

/** Parse <rPr> (Run Properties) into a FontStyle */
function parseRunProperties(rPr: XmlElement): FontStyle {
  const font: FontStyle = {}

  for (const child of rPr.children) {
    if (typeof child === "string") continue
    applyRunFontProp(font, child.local || child.tag, child.attrs)
  }

  return font
}

/** Apply a run property using the same rules for shared strings and comments. */
export function applyRunFontProp(
  font: FontStyle,
  local: string,
  attrs: Record<string, string>,
): void {
  const val = attrs["val"]

  switch (local) {
    case "b":
      font.bold = val !== "0" && val !== "false"
      break
    case "i":
      font.italic = val !== "0" && val !== "false"
      break
    case "u":
      // ST_UnderlineValues "none" is an explicit off, like b/i/strike val="0".
      font.underline =
        val === "double" || val === "singleAccounting" || val === "doubleAccounting"
          ? val
          : val !== "none"
      break
    case "strike":
      font.strikethrough = val !== "0" && val !== "false"
      break
    case "sz":
      if (val) font.size = Number(val)
      break
    case "rFont":
      if (val) font.name = val
      break
    case "color": {
      const { rgb, theme, tint, indexed } = attrs
      font.color = {}
      // Strip the alpha channel positionally, matching styles.ts and
      // the inline-string path in worksheet.ts. A `replace(/^FF/, "")`
      // here mangled anything that merely started with FF: the 6-digit
      // "FF0000" became "0000", and a non-opaque "80FF0000" kept its
      // alpha, violating Color.rgb's "hex RGB without '#'". The same
      // run parsed differently depending on whether it lived in
      // sharedStrings.xml or an inline <is>.
      if (rgb) font.color.rgb = rgb.length === 8 ? rgb.slice(2) : rgb
      if (theme) font.color.theme = Number(theme)
      if (tint) font.color.tint = Number(tint)
      if (indexed) font.color.indexed = Number(indexed)
      break
    }
    case "vertAlign":
      if (val === "superscript" || val === "subscript") font.vertAlign = val
      break
    case "family":
      if (val) font.family = Number(val)
      break
    case "charset":
      if (val) font.charset = Number(val)
      break
    case "scheme":
      if (val === "major" || val === "minor" || val === "none") font.scheme = val
      break
  }
}
