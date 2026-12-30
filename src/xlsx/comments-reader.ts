// ── Comments Reader ──────────────────────────────────────────────────
// Parses xl/commentsN.xml into a map of cell references to CellComment.

import type { CellComment } from "../_types"
import { createTreeBuilder, decodeOoxmlEscapes, parseSax } from "../xml/parser"
import { findChild } from "../xml/tree"
import { parseSiElement } from "./shared-strings"

/** Parse `xl/comments{N}.xml` into a map keyed by cell reference. */
export function parseComments(xml: string): Map<string, CellComment> {
  const comments = new Map<string, CellComment>()
  const authors: string[] = []
  const authorIds: [CellComment, number][] = []
  const builder = createTreeBuilder((el, ancestors) => {
    const parent = ancestors.at(-1)!.local
    if (el.local === "author" && parent === "authors") {
      authors.push(decodeOoxmlEscapes(el.text ?? ""))
      return true
    }
    if (el.local !== "comment" || parent !== "commentList") return false
    if (!el.attrs.ref) return true
    const body = findChild(el, "text")
    const entry = body ? parseSiElement(body) : ""
    const comment: CellComment = { text: typeof entry === "string" ? entry : entry.text }
    if (typeof entry !== "string" && entry.richText?.some((run) => run.font))
      comment.richText = entry.richText
    if (el.attrs.authorId) authorIds.push([comment, Number(el.attrs.authorId)])
    comments.set(el.attrs.ref, comment)
    return true
  })
  parseSax(xml, builder.handlers)
  builder.finish()
  for (const [comment, id] of authorIds) if (authors[id]) comment.author = authors[id]
  return comments
}
