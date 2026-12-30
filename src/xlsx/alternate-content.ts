import type { SaxHandlers } from "../xml/parser"

// ECMA-376 Part 3. Only worksheet AlternateContent selection is handled.
// A Choice requires every listed namespace, irrespective of prefix spelling.
// https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.alternatecontentchoice
export function worksheetBranches(handlers: SaxHandlers): SaxHandlers {
  // Retain namespace declarations only for their element's lifetime.
  // Normal rows and cells need no extra per-tag allocations.
  let depth = 0
  let skip = 0
  const scopes: { depth: number; attrs: Record<string, string> }[] = []
  const branches: { depth: number; selected: boolean }[] = []

  function namespace(prefix: string) {
    const key = prefix ? "xmlns:" + prefix : "xmlns"
    for (let i = scopes.length - 1; i >= 0; i--) {
      const uri = scopes[i]!.attrs[key]
      if (uri !== undefined) return uri
    }
    return undefined
  }

  function understood(prefix: string) {
    const uri = namespace(prefix)
    return (
      prefix !== "" &&
      (uri === "http://schemas.openxmlformats.org/spreadsheetml/2006/main" ||
        uri === "http://purl.oclc.org/ooxml/spreadsheetml/main")
    )
  }

  return {
    onOpenTag(tag, attrs) {
      depth++
      if (skip) return
      for (const key in attrs) {
        if (key === "xmlns" || key.startsWith("xmlns:")) {
          scopes.push({ depth, attrs })
          break
        }
      }
      const branch = branches.length ? branches[branches.length - 1] : undefined
      if (branch?.depth === depth - 1 || (tag.length >= 16 && tag.endsWith("AlternateContent"))) {
        const colon = tag.indexOf(":")
        if (
          namespace(colon < 0 ? "" : tag.slice(0, colon)) ===
          "http://schemas.openxmlformats.org/markup-compatibility/2006"
        ) {
          const local = tag.slice(colon + 1)
          if (local === "AlternateContent") branches.push({ depth, selected: false })
          else if (branch && (local === "Choice" || local === "Fallback")) {
            if (
              branch.selected ||
              (local === "Choice" && !attrs.Requires?.trim().split(/\s+/).every(understood))
            )
              skip = depth
            else branch.selected = true
          }
          return
        }
      }
      handlers.onOpenTag?.(tag, attrs)
    },
    onText(text) {
      if (!skip) handlers.onText?.(text)
    },
    onCloseTag(tag) {
      const branch = branches.length ? branches[branches.length - 1] : undefined
      if (!skip && (!branch || depth > branch.depth + 1)) handlers.onCloseTag?.(tag)
      if (skip === depth) skip = 0
      if (branch?.depth === depth) branches.pop()
      if (scopes.length && scopes[scopes.length - 1]!.depth === depth) scopes.pop()
      depth--
    },
  }
}
