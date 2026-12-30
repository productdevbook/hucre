// Outline groups, which the model states as a level on each row or column and
// ODF as nested group elements.

/** As many manual breaks as Excel takes on a sheet, in each direction. */
export const MAX_BREAKS = 1026

/** Every row or column of a repeated element starts a page, as Calc reads it. */
export function addBreaks(breaks: number[], start: number, end: number): void {
  for (let at = Math.max(start, 1); at < end && breaks.length < MAX_BREAKS; at++) {
    breaks.push(at - 1)
  }
}

/** Excel's deepest level. */
export const MAX_OUTLINE = 7

/**
 * The tags to put before each index, asked for in rising order. `levels` holds
 * the grouped indices only; `collapsed` says whether a summary index closes
 * its group, and ODF puts that on the group itself.
 */
export function outlineTags(
  levels: Map<number, number>,
  tag: "table:table-row-group" | "table:table-column-group",
  collapsed: (summary: number) => boolean,
  summaryAfter = true,
): (index: number) => string {
  const shut = new Set<string>()
  const open: number[] = []
  let previous = -2
  const close = (depth: number) => {
    while (open.length > depth) {
      const level = open.length
      const start = open.pop()!
      if (collapsed(summaryAfter ? previous + 1 : start - 1)) shut.add(`${start}:${level}`)
    }
  }
  for (const index of [...levels.keys()].sort((a, b) => a - b)) {
    if (index !== previous + 1) close(0)
    const level = levels.get(index)!
    close(level)
    while (open.length < level) open.push(index)
    previous = index
  }
  close(0)

  let depth = 0
  return (index) => {
    const level = levels.get(index) ?? 0
    let out = ""
    for (; depth > level; depth--) out += `</${tag}>`
    while (depth < level) {
      depth++
      out += shut.has(`${index}:${depth}`) ? `<${tag} table:display="false">` : `<${tag}>`
    }
    return out
  }
}

export const outlineLevel = (level: number | undefined): number =>
  level && level > 0 ? Math.min(Math.floor(level), MAX_OUTLINE) : 0

/** Repeated rows or columns are wrapped as a whole, so no group starts among them. */
export function flattenSpan(levels: Map<number, number>, span: [number, number] | undefined): void {
  if (!span) return
  const level = levels.get(span[0])
  for (let i = span[0] + 1; i <= span[1]; i++) {
    if (level) levels.set(i, level)
    else if (!levels.delete(i) && !levels.size) break
  }
}
