// ── Comments Reader ──────────────────────────────────────────────────
// Parses xl/commentsN.xml into a map of cell references to CellComment.

import type { CellComment, FontStyle, RichTextRun } from "../_types"
import { decodeOoxmlEscapes, parseSax } from "../xml/parser"
import { applyRunFontProp } from "./shared-strings"

/**
 * Parse xl/commentsN.xml and return a map of cell reference (e.g. "A1")
 * to CellComment objects.
 */
export function parseComments(xml: string): Map<string, CellComment> {
  const comments = new Map<string, CellComment>()
  const authors: string[] = []

  // SAX parsing state
  let inAuthors = false
  let inCommentList = false
  let inText = false
  let inR = false
  let inRPr = false
  let inRPh = false
  let inT = false

  let authorText: string | undefined
  let currentRef = ""
  let currentAuthorId = -1
  let currentRunText = ""
  let currentRunFont: FontStyle | undefined
  let runCount = 0
  let runs: RichTextRun[] = []

  function resetComment(): void {
    inText = inR = inRPr = inRPh = inT = false
    currentRef = currentRunText = ""
    currentAuthorId = -1
    currentRunFont = undefined
    runCount = 0
    runs = []
  }

  function appendRun(): void {
    const text = decodeOoxmlEscapes(currentRunText)
    const font = currentRunFont
    runs.push(font && Object.keys(font).length > 0 ? { text, font } : { text })
    currentRunText = ""
    currentRunFont = undefined
  }

  parseSax(xml, {
    onOpenTag(tag, attrs) {
      const local = tag.slice(tag.indexOf(":") + 1)

      if (local === "comment" && inCommentList) {
        resetComment()
        currentRef = attrs["ref"] ?? ""
        currentAuthorId = Number(attrs["authorId"] || -1)
        return
      }
      if (inRPh) return
      if (inRPr && currentRunFont) {
        applyRunFontProp(currentRunFont, local, attrs)
        return
      }

      switch (local) {
        case "authors":
          inAuthors = true
          break
        case "author":
          if (inAuthors) authorText = ""
          break
        case "commentList":
          inCommentList = true
          break
        case "text":
          if (currentRef) inText = true
          break
        case "r":
          if (inText) {
            inR = true
            currentRunText = ""
            currentRunFont = undefined
          }
          break
        case "rPr":
          if (inR) {
            inRPr = true
            currentRunFont = {}
          }
          break
        case "rPh":
          if (inText) inRPh = true
          break
        case "t":
          if (inText) inT = true
          break
      }
    },

    onText(text) {
      if (inRPh) return
      if (authorText !== undefined) {
        authorText += text
      } else if (inT) {
        currentRunText += text
      }
    },

    onCloseTag(tag) {
      const local = tag.slice(tag.indexOf(":") + 1)

      // Close the comment even if a malformed phonetic run never closed.
      if (local === "comment") {
        if (currentRef) {
          const comment: CellComment = { text: runs.map((run) => run.text).join("") }
          if (runCount > 1 || runs.some((run) => run.font !== undefined)) {
            comment.richText = runs
          }
          const author = authors[currentAuthorId]
          if (author) comment.author = author
          comments.set(currentRef, comment)
        }
        resetComment()
        return
      }
      if (inRPh) {
        if (local === "rPh") inRPh = false
        return
      }
      if (inRPr) {
        if (local === "rPr") inRPr = false
        return
      }

      switch (local) {
        case "authors":
          inAuthors = false
          break
        case "author":
          if (authorText !== undefined) {
            authors.push(decodeOoxmlEscapes(authorText))
            authorText = undefined
          }
          break
        case "commentList":
          inCommentList = false
          break
        case "text":
          inText = false
          break
        case "r":
          if (inR) {
            appendRun()
            runCount++
            inR = inT = false
          }
          break
        case "t":
          // Keep direct text in place if a producer mixes <t> and <r>.
          if (inT && !inR && currentRunText) appendRun()
          inT = false
          break
      }
    },
  })

  return comments
}
