// Edits that fit into a chart's original XML, so its formatting survives.
import type { Chart } from "../_types"
import type { XmlElement } from "../xml/parser"
import { childElements, findChild, findDescendant } from "../xml/tree"

/** What may differ from the opened chart without writing the chart again. */
export function patchable(chart: Chart): string {
  return JSON.stringify({
    ...chart,
    anchor: !!chart.anchor && [!!chart.anchor.from, !!chart.anchor.to],
    altText: undefined,
    frameTitle: undefined,
    series: chart.series?.map((s) => ({ ...s, valuesRef: undefined, categoriesRef: undefined })),
  })
}

export function seriesRefs(chart: Chart): string {
  return JSON.stringify(chart.series?.map((s) => [s.valuesRef, s.categoriesRef]))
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

/** Repoint series formulas and drop the caches that described the old cells. */
export function patchReferences(chart: XmlElement, before: Chart, after: Chart): boolean {
  const plot = findDescendant(chart, "plotArea")
  const series = (plot ? childElements(plot) : []).flatMap((type) =>
    childElements(type).filter((el) => el.local === "ser"),
  )
  for (const [i, element] of series.entries()) {
    for (const [key, slots] of [
      ["valuesRef", ["val", "yVal"]],
      ["categoriesRef", ["cat", "xVal"]],
    ] as const) {
      const old = before.series?.[i]?.[key]
      const next = after.series?.[i]?.[key]
      if (old === next) continue
      const slot = childElements(element).find((el) =>
        (slots as readonly string[]).includes(el.local),
      )
      const reference = slot && childElements(slot)[0]
      const formula = reference && findChild(reference, "f")
      if (!next || !formula || formula.text !== old) return false
      formula.children = [next]
      reference.children = reference.children.filter(
        (c) => typeof c === "string" || !c.local.endsWith("Cache"),
      )
    }
    // The series name is not modeled; follow the values to their new sheet.
    const from = sheetOf(before.series?.[i]?.valuesRef)
    const to = sheetOf(after.series?.[i]?.valuesRef)
    const name = findChild(element, "tx")
    const formula = name && findDescendant(name, "f")
    if (from && to && from !== to && formula?.text && sheetOf(formula.text) === from)
      formula.children = [to + formula.text.slice(from.length)]
  }
  return true
}
