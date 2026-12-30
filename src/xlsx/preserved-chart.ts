// Edits that fit into a chart's original XML, so its formatting survives.
import type { Chart, Sheet } from "../_types"
import { parseRange } from "../cell-utils"
import type { XmlElement } from "../xml/parser"
import { allElements, childElements, findChild, findDescendant } from "../xml/tree"

const slots = [
  ["valuesRef", ["val", "yVal"]],
  ["categoriesRef", ["cat", "xVal"]],
  ["bubbleSizeRef", ["bubbleSize"]],
] as const

interface Reference {
  holder: XmlElement
  formula: XmlElement
}

function seriesElements(chart: XmlElement): XmlElement[] {
  const plot = findDescendant(chart, "plotArea")
  return (plot ? childElements(plot) : []).flatMap((type) =>
    childElements(type).filter((el) => el.local === "ser"),
  )
}

function slotOf(series: XmlElement, names: readonly string[]): Reference | undefined {
  const slot = childElements(series).find((el) => names.includes(el.local))
  const holder = slot && childElements(slot)[0]
  const formula = holder && findChild(holder, "f")
  return formula && { holder, formula }
}

/** Every formula of the part that no series field holds, in document order. */
function otherReferences(xml: XmlElement, chart: Chart): Reference[] {
  const modeled = new Set<XmlElement>()
  for (const [i, series] of seriesElements(xml).entries())
    for (const [key, names] of slots) {
      const found = slotOf(series, names)
      if (found && found.formula.text === chart.series?.[i]?.[key]) modeled.add(found.formula)
    }
  return (allElements(xml) as XmlElement[]).flatMap((holder) =>
    childElements(holder)
      .filter((formula) => formula.local === "f" && !modeled.has(formula))
      .map((formula) => ({ holder, formula })),
  )
}

export function otherFormulas(xml: XmlElement, chart: Chart): string[] {
  return otherReferences(xml, chart).map(({ formula }) => formula.text ?? "")
}

/** A digest of what the cells a formula names hold; `undefined` when it is not one plain range. */
export function cellsAt(sheets: readonly Sheet[], formula: string): string | undefined {
  const match = /^(?:'((?:[^']|'')+)'|([^'!,()]+))!(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)$/i.exec(
    formula,
  )
  if (!match) return undefined
  const name = (match[1]?.replaceAll("''", "'") ?? match[2]).toLowerCase()
  const sheet = sheets.find((s) => s.name.toLowerCase() === name)
  if (!sheet) return undefined
  const { startRow, endRow, startCol, endCol } = parseRange(match[3].replaceAll("$", ""))
  if ((endRow - startRow + 1) * (endCol - startCol + 1) > 1_048_576) return undefined
  // A 53-bit digest: a chart may show a hundred columns of a large sheet.
  let a = 0xdeadbeef
  let b = 0x41c6ce57
  function add(value: unknown): void {
    const text = JSON.stringify(value ?? null) + ","
    for (let i = 0; i < text.length; i++) {
      const code = text.charCodeAt(i)
      a = Math.imul(a ^ code, 2654435761)
      b = Math.imul(b ^ code, 1597334677)
    }
  }
  for (let r = startRow; r <= endRow; r++)
    for (let c = startCol; c <= endCol; c++) {
      const cell = sheet.cells?.get(`${r},${c}`)
      add(sheet.rows[r]?.[c])
      add(cell?.value)
      add(cell?.formulaResult)
    }
  a = Math.imul(a ^ (a >>> 16), 2246822507) ^ Math.imul(b ^ (b >>> 13), 3266489909)
  b = Math.imul(b ^ (b >>> 16), 2246822507) ^ Math.imul(a ^ (a >>> 13), 3266489909)
  return `${endRow - startRow},${endCol - startCol},${4294967296 * (2097151 & b) + (a >>> 0)}`
}

export function chartFormulas(chart: Chart): string[] {
  const series = (chart.series ?? []).flatMap((s) => slots.map(([key]) => s[key]))
  return [...series, ...(chart.formulas ?? [])].filter((formula) => formula !== undefined)
}

/** What may differ from the opened chart without writing the chart again. */
export function patchable(chart: Chart): string {
  return JSON.stringify({
    ...chart,
    anchor: !!chart.anchor && [!!chart.anchor.from, !!chart.anchor.to],
    altText: undefined,
    frameTitle: undefined,
    formulas: undefined,
    series: chart.series?.map((s) => ({
      ...s,
      valuesRef: undefined,
      categoriesRef: undefined,
      bubbleSizeRef: undefined,
    })),
  })
}

export function patchFrame(anchor: XmlElement, before: Chart, after: Chart): void {
  const meta = findDescendant(anchor, "cNvPr")
  for (const [name, key] of [
    ["descr", "altText"],
    ["title", "frameTitle"],
  ] as const) {
    if (!meta || before[key] === after[key]) continue
    if (after[key]) meta.attrs[name] = after[key]
    else delete meta.attrs[name]
  }
  for (const corner of ["from", "to"] as const) {
    const old = before.anchor?.[corner]
    const next = after.anchor?.[corner]
    const element = findChild(anchor, corner)
    if (!old || !next || !element) continue
    for (const field of ["row", "col", "rowOff", "colOff"] as const) {
      const value = next[field] ?? 0
      if ((old[field] ?? 0) === value) continue
      const cell = findChild(element, field)
      if (cell) cell.children = [String(field.endsWith("Off") ? Math.round(value * 9525) : value)]
    }
  }
}

const sheetOf = (ref?: string) => ref?.slice(0, ref.lastIndexOf("!") + 1)

/** Point formulas at their new cells, keeping a cache that still describes them. */
export function patchReferences(
  chart: XmlElement,
  before: Chart,
  after: Chart,
  sameCells: (old: string, next: string) => boolean,
): boolean {
  function repoint({ holder, formula }: Reference, next: string): void {
    const old = formula.text!
    formula.children = [next]
    if (!sameCells(old, next))
      holder.children = holder.children.filter(
        (c) => typeof c === "string" || !c.local.endsWith("Cache"),
      )
  }
  const others = otherReferences(chart, before)
  const series = seriesElements(chart)
  if (others.length !== (after.formulas?.length ?? 0)) return false
  // A series name stays with its values when only those were pointed at another sheet.
  const followers = new Map<XmlElement, [string, string]>()
  for (const [i, element] of series.entries()) {
    for (const [key, names] of slots) {
      const old = before.series?.[i]?.[key]
      const next = after.series?.[i]?.[key]
      if (old === next) continue
      const found = slotOf(element, names)
      if (!next || !found || found.formula.text !== old) return false
      repoint(found, next)
    }
    const from = sheetOf(before.series?.[i]?.valuesRef)
    const to = sheetOf(after.series?.[i]?.valuesRef)
    const name = findChild(element, "tx")
    const formula = name && findDescendant(name, "f")
    if (formula && from && to && from !== to) followers.set(formula, [from, to])
  }
  for (const [i, reference] of others.entries()) {
    const old = before.formulas![i]
    let next = after.formulas![i]
    const follow = followers.get(reference.formula)
    if (old === next && follow && sheetOf(old) === follow[0])
      next = follow[1] + old.slice(follow[0].length)
    if (old !== next) repoint(reference, next)
  }
  return true
}
