import { parseFont } from "./font-reader"
export { applyFontProp } from "./font-reader"
// ── Shared Strings Parser ─────────────────────────────────────────────
// Parses xl/sharedStrings.xml — the Shared String Table (SST).

import type { XmlElement } from "../xml/parser"
import type { RichTextRun, FontStyle } from "../_types"
import { visitXmlChildren, visitXmlChildrenStream, decodeOoxmlEscapes } from "../xml/parser"

export interface SharedString {
  text: string
  richText?: RichTextRun[]
}

// Plain entries need no per-string object in the workbook index.
export type StringTableEntry = string | SharedString

/**
 * Parse xl/sharedStrings.xml into an array of SharedString entries.
 * Each `<si>` element is one entry in the table.
 */
export function parseSharedStrings(xml: string): SharedString[] {
  const strings: SharedString[] = []
  // A large SST can contain millions of nodes. Retain only the indexed
  // values needed for random access, never the entire XML tree.
  visitXmlChildren(xml, (child) => {
    if (child.local !== "si") return
    const entry = parseSiElement(child)
    strings.push(typeof entry === "string" ? { text: entry } : entry)
  })
  return strings
}

/** Build only the index, without decoding the whole SST to one string. */
export async function parseSharedStringsStream(
  stream: ReadableStream<Uint8Array>,
): Promise<StringTableEntry[]> {
  const strings: StringTableEntry[] = []
  await visitXmlChildrenStream(stream, (child) => {
    if (child.local === "si") strings.push(parseSiElement(child))
  })
  return strings
}

/** Parse a single <si> (String Item) element */
function parseSiElement(si: XmlElement): StringTableEntry {
  // Check if this is a simple string (<t>) or rich text (<r> elements)
  const rElements: XmlElement[] = []
  let simpleText: string | null = null

  for (const child of si.children) {
    if (typeof child === "string") continue
    const local = child.local

    if (local === "t") {
      simpleText = extractText(child)
    } else if (local === "r") {
      rElements.push(child)
    }
  }

  // Simple string case
  if (rElements.length === 0) {
    return decodeOoxmlEscapes(simpleText ?? "")
  }

  // Rich text case — multiple <r> elements
  const richText: RichTextRun[] = []
  const textParts: string[] = []

  for (const r of rElements) {
    let runText = ""
    let font: FontStyle | undefined

    for (const rChild of r.children) {
      if (typeof rChild === "string") continue
      const rLocal = rChild.local

      if (rLocal === "t") {
        runText = extractText(rChild)
      } else if (rLocal === "rPr") {
        font = parseFont(rChild)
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
