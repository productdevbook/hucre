// ── Comments Reader ──────────────────────────────────────────────────
// Parses xl/commentsN.xml into a map of cell references to CellComment.

import type { CellComment } from "../_types"
import { parseXml } from "../xml/parser"
import { childElements, findChild } from "../xml/tree"
import { parseSiElement } from "./shared-strings"

/** Parse `xl/comments{N}.xml` into a map keyed by cell reference. */
export function parseComments(xml: string): Map<string, CellComment> {
  const comments = new Map<string, CellComment>()
  const root = parseXml(xml)
  const authors = childElements(findChild(root, "authors") ?? root)
    .filter((child) => child.local === "author")
    .map((author) => author.text ?? "")
  const list = findChild(root, "commentList")
  for (const el of list ? childElements(list) : []) {
    if (el.local !== "comment" || !el.attrs.ref) continue
    const body = findChild(el, "text")
    const entry = body ? parseSiElement(body) : ""
    const comment: CellComment = { text: typeof entry === "string" ? entry : entry.text }
    if (typeof entry !== "string" && entry.richText?.some((run) => run.font))
      comment.richText = entry.richText
    const author = el.attrs.authorId ? authors[Number(el.attrs.authorId)] : undefined
    if (author) comment.author = author
    comments.set(el.attrs.ref, comment)
  }
  return comments
}
