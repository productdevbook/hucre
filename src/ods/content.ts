// content.xml parsed a row at a time, for the buffered and the streaming reader:
// each `table:table-row` is handed over as it closes and then dropped, so the
// tree that remains holds everything but the rows.

import type { Hyperlink } from "../_types"
import { createSaxDecoder, createTreeBuilder, type XmlElement } from "../xml/parser"
import { clampRepeat } from "./cell-decoder"
import type { Attrs, ParsedStyles } from "./style-reader"

// Calc wraps print headers and outline groups.
const ROW_CONTAINERS = new Set(["table-header-rows", "table-rows", "table-row-group"])

export type OnRow = (
  row: XmlElement,
  table: XmlElement,
  spreadsheet: XmlElement,
  document: XmlElement,
  /** The row is one that every printed page repeats. */
  header: boolean,
) => void

export interface ContentParser {
  /** Feed the next bytes of content.xml; call without any at its end. */
  feed: (chunk?: Uint8Array) => void
  /** The document element, without the rows. Throws when the XML was cut short. */
  finish: () => XmlElement
}

/** The sheets of a spreadsheet still being parsed, looking only at the children added since the last call. */
export function createTableList(): (spreadsheet: XmlElement) => XmlElement[] {
  const tables: XmlElement[] = []
  let at = 0
  return ({ children }) => {
    for (; at < children.length; at++) {
      const child = children[at]!
      if (typeof child !== "string" && child.local === "table") tables.push(child)
    }
    return tables
  }
}

export function createContentParser(onRow: OnRow): ContentParser {
  const builder = createTreeBuilder((el, ancestors) => {
    if (el.local !== "table-row") return false
    let at = ancestors.length - 1
    while (ROW_CONTAINERS.has(ancestors[at]!.local)) at--
    // A table anywhere else, such as a chart's inside a cell, is not a sheet.
    const [body, spreadsheet, table] = ancestors.slice(Math.max(0, at - 2), at + 1)
    if (
      body?.local !== "body" ||
      spreadsheet?.local !== "spreadsheet" ||
      table?.local !== "table"
    ) {
      return false
    }
    // `ancestors` starts at the wrapper root, so the document element is next.
    let header = false
    for (let i = at + 1; i < ancestors.length; i++) {
      header ||= ancestors[i]!.local === "table-header-rows"
    }
    onRow(el, table, spreadsheet, ancestors[1]!, header)
    return true
  })
  return { feed: createSaxDecoder(builder.handlers, true), finish: builder.finish }
}

export interface CellText {
  text: string
  hyperlink?: Hyperlink
  /** Collected only when a caller asks for rich text */
  segments?: Segment[]
}

export type Segment = [text: string, font: Attrs | undefined]

// Collect paragraphs and the first link in one traversal. The full value
// includes text outside the link, while display contains only the anchor.
export function extractTextAndHyperlink(cell: XmlElement, span?: ParsedStyles["span"]): CellText {
  const result: CellText = { text: "" }
  if (span) result.segments = []
  let paragraphs = 0
  for (const p of cell.children) {
    // Drawings and annotations hold paragraphs of their own, deeper down.
    if (typeof p === "string" || p.local !== "p") continue
    if (paragraphs++) {
      result.text += "\n"
      result.segments?.push(["\n", undefined])
    }
    result.text += collectText(p, result, span)
  }
  // Text with no font of its own is not rich.
  if (!result.segments?.some(([, font]) => font)) delete result.segments
  return result
}

function collectText(
  el: XmlElement,
  result: CellText,
  span?: ParsedStyles["span"],
  font?: Attrs,
): string {
  let text = ""
  for (const child of el.children) {
    const before = text.length
    if (typeof child === "string") {
      text += child
    } else {
      const local = child.local
      if (local === "s") {
        // <text:s/> or <text:s text:c="N"/> — space characters
        // Free-form integer from the file — uncapped it reaches a raw
        // RangeError, or allocates a gigabyte for one cell. See #363.
        const count = clampRepeat(child.attrs["text:c"])
        text += " ".repeat(count)
      } else if (local === "line-break") {
        // <text:line-break/> — newline
        text += "\n"
      } else if (local === "tab") {
        // <text:tab/> — tab character
        text += "\t"
      } else {
        const target = local === "a" && child.attrs["xlink:href"]
        if (target && !result.hyperlink) {
          const link = (result.hyperlink = { target, display: "" })
          link.display = collectText(child, result, span, font)
          text += link.display
        } else {
          const inner = local === "span" ? span?.(font, child.attrs["text:style-name"]) : undefined
          text += collectText(child, result, span, inner ?? font)
        }
        continue
      }
    }
    if (text.length > before) result.segments?.push([text.slice(before), font])
  }
  return text
}
