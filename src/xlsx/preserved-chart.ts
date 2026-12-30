// Edits that fit into a chart's original XML, so its formatting survives.
import type { Chart, Sheet, Workbook } from "../_types"
import { parseRange, type RangeFilter } from "../_cell-ref"
import { dateToSerial } from "../_date"
import { reconcileRowEdit } from "../_opened-values"
import { parseCellKey } from "../_validate"
import { MAX_COL_INDEX, MAX_ROW_INDEX } from "../limits"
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

function valueAt(sheet: Sheet, row: number, col: number) {
  const value = row < sheet.rows.length ? sheet.rows[row]?.[col] : undefined
  const source = sheet.cells?.get(`${row},${col}`)
  if (!source) return value
  const cell = reconcileRowEdit(source, value)
  if (cell.formula !== undefined)
    return cell.formulaResultType === "error" ? NaN : (cell.formulaResult ?? NaN)
  if (cell.type === "error") return NaN
  if (cell.richText?.length) return cell.richText.map((run) => run.text).join("")
  return cell.value === null && cell !== source ? null : (cell.value ?? value)
}

function singleChild(parent: XmlElement, name: string): XmlElement | undefined {
  let found: XmlElement | undefined
  for (const child of parent.children) {
    if (typeof child === "string" || child.local !== name) continue
    if (found) return undefined
    found = child
  }
  return found
}

function matchesNonblankCount(sheet: Sheet, range: RangeFilter, expected: number): boolean {
  const { startRow, endRow, startCol, endCol } = range
  let covered = endRow < sheet.rows.length
  for (let r = startRow; r <= endRow && r < sheet.rows.length; r++) {
    const length = sheet.rows[r]?.length ?? 0
    if (length <= endCol) covered = false
    for (let c = startCol; c <= endCol && c < length; c++)
      if (valueAt(sheet, r, c) != null && --expected < 0) return false
  }
  if (!covered && sheet.cells) {
    for (const key of sheet.cells.keys()) {
      const { row, col } = parseCellKey(key)
      if (row < startRow || row > endRow || col < startCol || col > endCol) continue
      if (row < sheet.rows.length && col < (sheet.rows[row]?.length ?? 0)) continue
      if (valueAt(sheet, row, col) != null && --expected < 0) return false
    }
  }
  return expected === 0
}

function matchesCache(cache: XmlElement, formula: string, workbook: Workbook): boolean {
  const numeric = cache.local === "numCache"
  if (!numeric && cache.local !== "strCache" && cache.local !== "multiLvlStrCache") return false
  const match =
    /^(?:'((?:[^']|'')+)'|([^'!,()]+))!(\$?[A-Z]{1,3}\$?[1-9]\d{0,6}(?::\$?[A-Z]{1,3}\$?[1-9]\d{0,6})?)$/i.exec(
      formula,
    )
  if (!match) return false
  const name = (match[1]?.replaceAll("''", "'") ?? match[2]).toLowerCase()
  const sheet = workbook.sheets.find((s) => s.name.toLowerCase() === name)
  if (!sheet) return false
  const range = parseRange(match[3].replaceAll("$", ""))
  const { startRow, endRow, startCol, endCol } = range
  if (endRow > MAX_ROW_INDEX || endCol > MAX_COL_INDEX || endRow < startRow || endCol < startCol)
    return false
  const height = endRow - startRow + 1
  const width = endCol - startCol + 1
  const rawCount = singleChild(cache, "ptCount")?.attrs.val
  if (!rawCount || !/^\d+$/.test(rawCount)) return false
  const count = Number(rawCount)
  const levels =
    cache.local === "multiLvlStrCache"
      ? childElements(cache).filter((child) => child.local === "lvl")
      : [cache]
  const vertical = height === count && width === levels.length
  if (!levels.length || (!vertical && (width !== count || height !== levels.length))) return false

  let present = 0
  for (const [level, points] of levels.entries()) {
    const row = vertical ? startRow : endRow - level
    const col = vertical ? endCol - level : startCol
    let previous = -1
    for (const point of points.children) {
      if (typeof point === "string" || point.local !== "pt") continue
      const idx = Number(point.attrs.idx)
      if (!/^\d+$/.test(point.attrs.idx) || idx <= previous || idx >= count) return false
      previous = idx
      const text = singleChild(point, "v")?.text
      if (text === undefined) return false
      const value = valueAt(sheet, vertical ? row + idx : row, vertical ? col : col + idx)
      if (numeric) {
        const number =
          value instanceof Date ? dateToSerial(value, workbook.dateSystem === "1904") : value
        if (
          !Number.isFinite(number) ||
          !/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(text.trim()) ||
          Number(text) !== number
        )
          return false
      } else if (text !== value) return false
      present++
    }
  }
  // With unique matching points, only an unlisted nonblank cell can invalidate the cache.
  return present === width * height || matchesNonblankCount(sheet, range, present)
}

export function formulasChanged(before: Chart, after: Chart): boolean {
  return (
    before.series?.some((s, i) => slots.some(([key]) => s[key] !== after.series?.[i]?.[key])) ||
    before.formulas?.length !== after.formulas?.length ||
    !!before.formulas?.some((f, i) => f !== after.formulas?.[i])
  )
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
  workbook: Workbook,
): boolean {
  function repoint({ holder, formula }: Reference, next: string): void {
    formula.children = [next]
    holder.children = holder.children.filter(
      (c) => typeof c === "string" || !c.local.endsWith("Cache") || matchesCache(c, next, workbook),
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
