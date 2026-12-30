// content.xml parsed a row at a time, for the buffered and the streaming reader:
// each `table:table-row` is handed over as it closes and then dropped, so the
// tree that remains holds everything but the rows.

import type { Hyperlink } from "../_types"
import { createSaxDecoder, createTreeBuilder, type XmlElement } from "../xml/parser"
import { clampRepeat } from "./cell-decoder"
import type { Attrs, ParsedStyles } from "./style-reader"

// Calc wraps print headers and outline groups.
const ROW_CONTAINERS = new Set(["table-header-rows", "table-rows", "table-row-group"])

/** A row group around the current row, linked outwards. */
export interface RowGroup {
  parent: RowGroup | undefined
  depth: number
  collapsed: boolean
}

interface Context {
  header: boolean
  group: RowGroup | undefined
  /** The row is in the rows of a sheet, not of a table inside a cell. */
  sheet: boolean
  table: XmlElement | undefined
  spreadsheet: XmlElement | undefined
}

export type OnRow = (
  row: XmlElement,
  table: XmlElement,
  spreadsheet: XmlElement,
  document: XmlElement,
  /** The row is one that every printed page repeats. */
  header: boolean,
  group: RowGroup | undefined,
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
  // One context per parent of rows, so that a row costs the same however
  // deeply a file nests its groups.
  const contexts = new WeakMap<XmlElement, Context>()
  const contextOf = (ancestors: XmlElement[]): Context => {
    let at = ancestors.length - 1
    let context = contexts.get(ancestors[at]!)
    const pending: number[] = []
    while (!context && ROW_CONTAINERS.has(ancestors[at]!.local)) {
      pending.push(at)
      context = contexts.get(ancestors[--at]!)
    }
    if (!context) {
      // A table anywhere else, such as a chart's inside a cell, is not a sheet.
      const [body, spreadsheet, table] = ancestors.slice(Math.max(0, at - 2), at + 1)
      const sheet =
        body?.local === "body" && spreadsheet?.local === "spreadsheet" && table?.local === "table"
      context = { header: false, group: undefined, sheet, table, spreadsheet }
      contexts.set(ancestors[at]!, context)
    }
    for (let i = pending.length - 1; i >= 0; i--) {
      const el = ancestors[pending[i]!]!
      const parent: RowGroup | undefined = context.group
      context = {
        ...context,
        header: context.header || el.local === "table-header-rows",
        group:
          el.local === "table-row-group"
            ? {
                parent,
                depth: (parent?.depth ?? 0) + 1,
                collapsed: el.attrs["table:display"] === "false",
              }
            : parent,
      }
      contexts.set(el, context)
    }
    return context
  }

  const builder = createTreeBuilder((el, ancestors) => {
    if (el.local !== "table-row") return false
    const { sheet, table, spreadsheet, header, group } = contextOf(ancestors)
    if (!sheet) return false
    // `ancestors` starts at the wrapper root, so the document element is next.
    onRow(el, table!, spreadsheet!, ancestors[1]!, header, group)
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

// A stack rather than recursion: a file nests spans as deeply as it likes.
function collectText(paragraph: XmlElement, result: CellText, span?: ParsedStyles["span"]): string {
  // Almost every paragraph is one string.
  const [only] = paragraph.children
  if (paragraph.children.length === 1 && typeof only === "string") {
    result.segments?.push([only, undefined])
    return only
  }
  let text = ""
  let font: Attrs | undefined
  let linkStart = -1
  const push = (piece: string) => {
    text += piece
    if (piece) result.segments?.push([piece, font])
  }
  interface Frame {
    children: XmlElement["children"]
    at: number
    font: Attrs | undefined
    link?: Hyperlink
  }
  const stack: Frame[] = [{ children: paragraph.children, at: 0, font }]
  while (stack.length) {
    const frame = stack[stack.length - 1]!
    const child = frame.children[frame.at++]
    font = frame.font
    if (child === undefined) {
      if (frame.link) frame.link.display = text.slice(linkStart)
      stack.pop()
    } else if (typeof child === "string") {
      push(child)
    } else if (child.local === "s") {
      // Free-form integer from the file — uncapped it reaches a raw
      // RangeError, or allocates a gigabyte for one cell. See #363.
      push(" ".repeat(clampRepeat(child.attrs["text:c"])))
    } else if (child.local === "line-break") {
      push("\n")
    } else if (child.local === "tab") {
      push("\t")
    } else {
      const next: Frame = { children: child.children, at: 0, font }
      const target = child.local === "a" && child.attrs["xlink:href"]
      if (target && !result.hyperlink) {
        next.link = result.hyperlink = { target, display: "" }
        linkStart = text.length
      } else if (child.local === "span") {
        next.font = span?.(font, child.attrs["text:style-name"]) ?? font
      }
      stack.push(next)
    }
  }
  return text
}
