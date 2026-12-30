// Auto filters, which ODF keeps as database ranges behind the tables.

import type { AutoFilter, AutoFilterColumn, Sheet, WriteSheet } from "../_types"
import { xmlElement, xmlSelfClose } from "../xml/writer"
import type { XmlElement } from "../xml/parser"
import { splitAddress } from "./address"

type Operator = NonNullable<AutoFilterColumn["custom"]>["conditions"][number]["operator"]

const OPERATORS: Array<[string, Operator]> = [
  ["=", "equal"],
  ["!=", "notEqual"],
  ["<", "lessThan"],
  ["<=", "lessThanOrEqual"],
  [">", "greaterThan"],
  [">=", "greaterThanOrEqual"],
]

// ── Excel → ODF ─────────────────────────────────────────────────────

interface Criterion {
  join: "and" | "or"
  conditions: string[]
}

function condition(field: number, operator: string, value: string, items?: string[]): string {
  const attrs: Record<string, string> = {
    "table:field-number": String(field),
    "table:operator": operator,
    "table:value": value,
  }
  if (value.trim() && Number.isFinite(Number(value))) attrs["table:data-type"] = "number"
  const tag = "table:filter-condition"
  if (!items) return xmlSelfClose(tag, attrs)
  const children = items.map((item) =>
    xmlSelfClose("table:filter-set-item", { "table:value": item }),
  )
  return xmlElement(tag, attrs, children)
}

/** What ODF can say about one column, or undefined: it is never approximated. */
function criterion(column: AutoFilterColumn): Criterion | undefined {
  const { colIndex, filters, blank, dateGroups, custom, top10 } = column
  if (dateGroups?.length) return undefined
  if (filters?.length || blank) {
    const conditions: string[] = []
    if (filters?.length) conditions.push(condition(colIndex, "=", filters[0]!, filters))
    if (blank) conditions.push(condition(colIndex, "empty", ""))
    return { join: "or", conditions }
  }
  if (custom?.conditions.length) {
    const conditions: string[] = []
    for (const { operator = "equal", value: val } of custom.conditions) {
      const equality = operator === "equal" || operator === "notEqual"
      // Excel matches `*` and `?` as wildcards, which ODF has no portable form of.
      if (equality && /[*?~]/.test(val)) return undefined
      // Excel spells "not blank" as unequal to a single space.
      if (operator === "notEqual" && val === " ") {
        conditions.push(condition(colIndex, "!empty", ""))
      } else {
        const sign = OPERATORS.find(([, name]) => name === operator)?.[0]
        if (!sign) return undefined
        conditions.push(condition(colIndex, sign, val))
      }
    }
    return { join: custom.and ? "and" : "or", conditions }
  }
  if (top10) {
    const operator = `${top10.bottom ? "bottom" : "top"} ${top10.percent ? "percent" : "values"}`
    return { join: "and", conditions: [condition(colIndex, operator, String(top10.val))] }
  }
  return undefined
}

function filterElement(columns: AutoFilterColumn[]): string {
  const criteria = columns.map(criterion).filter((c) => c !== undefined)
  const [first] = criteria
  if (!first) return ""
  const group = ({ join, conditions }: Criterion) =>
    conditions.length === 1
      ? conditions[0]!
      : xmlElement(`table:filter-${join}`, undefined, conditions)
  if (criteria.length === 1) return xmlElement("table:filter", undefined, group(first))
  // The grammar does not nest an "and" inside an "and".
  const all = criteria.flatMap((c) => (c.join === "and" ? c.conditions : [group(c)]))
  return xmlElement("table:filter", undefined, xmlElement("table:filter-and", undefined, all))
}

/** `<table:database-ranges>`; `address` turns a sheet's A1 range into ODF's form. */
export function databaseRanges(
  sheets: WriteSheet[],
  address: (range: string, sheet: string) => string | undefined,
): string {
  const ranges: string[] = []
  sheets.forEach((sheet, index) => {
    const { autoFilter } = sheet
    const target = autoFilter && address(autoFilter.range, sheet.name)
    if (!target) return
    ranges.push(
      xmlElement(
        "table:database-range",
        {
          // Calc's name for the one filter a sheet has of its own.
          "table:name": `__Anonymous_Sheet_DB__${index}`,
          "table:target-range-address": target,
          "table:display-filter-buttons": "true",
        },
        filterElement(autoFilter.columns ?? []),
      ),
    )
  })
  return ranges.length ? xmlElement("table:database-ranges", undefined, ranges) : ""
}

// ── ODF → Excel ─────────────────────────────────────────────────────

const elements = (el: XmlElement): XmlElement[] =>
  el.children.filter((c): c is XmlElement => typeof c !== "string")

interface Test {
  operator: string
  value: string
  items: string[]
}

function toColumn(colIndex: number, tests: Test[], and: boolean): AutoFilterColumn | undefined {
  const top = /^(top|bottom) (values|percent)$/.exec(tests[0]!.operator)
  if (top) {
    if (tests.length > 1) return undefined
    const top10: NonNullable<AutoFilterColumn["top10"]> = { val: Number(tests[0]!.value) }
    if (top[1] === "bottom") top10.bottom = true
    if (top[2] === "percent") top10.percent = true
    return { colIndex, top10 }
  }
  if (!and && tests.every((t) => t.operator === "=" || t.operator === "empty")) {
    const column: AutoFilterColumn = { colIndex }
    const filters: string[] = []
    for (const { operator, value, items } of tests) {
      if (operator === "empty") column.blank = true
      else if (items.length) for (const item of items) filters.push(item)
      else filters.push(value)
    }
    if (filters.length) column.filters = filters
    return column
  }
  if (tests.length > 2) return undefined
  const conditions: NonNullable<AutoFilterColumn["custom"]>["conditions"] = []
  for (const { operator, value, items } of tests) {
    if (operator === "!empty") conditions.push({ operator: "notEqual", value: " " })
    else {
      const name = OPERATORS.find(([sign]) => sign === operator)?.[1]
      if (!name || items.length > 1) return undefined
      conditions.push({ operator: name, value })
    }
  }
  return { colIndex, custom: and ? { and, conditions } : { conditions } }
}

function readColumns(filter: XmlElement): AutoFilterColumn[] | undefined {
  const fields = new Map<number, { tests: Test[]; and: boolean }>()
  // Excel joins columns with "and" only, so an "or" across columns has no form.
  // A loop, as a file nests groups as deeply as it likes. `either` holds the
  // columns under the outermost "or".
  const stack: Array<[XmlElement, string, Set<number>?]> = [[filter, ""]]
  const groups: Array<Set<number>> = []
  while (stack.length) {
    const [el, parent, either] = stack.pop()!
    if (el.local !== "filter-condition") {
      let inner = either
      if (!inner && el.local === "filter-or") groups.push((inner = new Set()))
      for (const c of elements(el).reverse()) stack.push([c, el.local, inner])
      continue
    }
    const number = Number(el.attrs["table:field-number"])
    either?.add(number)
    let field = fields.get(number)
    if (!field) fields.set(number, (field = { tests: [], and: false }))
    else if (parent === "filter-and") field.and = true
    field.tests.push({
      operator: el.attrs["table:operator"] ?? "",
      value: el.attrs["table:value"] ?? "",
      items: elements(el).map((item) => item.attrs["table:value"] ?? ""),
    })
  }
  if (groups.some((group) => group.size > 1)) return undefined
  const columns: AutoFilterColumn[] = []
  for (const [number, { tests, and }] of fields) {
    const column = toColumn(number, tests, and)
    if (column) columns.push(column)
  }
  return columns.length ? columns : undefined
}

export function readAutoFilters(spreadsheet: XmlElement, sheets: Sheet[]): void {
  const block = elements(spreadsheet).find((c) => c.local === "database-ranges")
  if (!block) return
  const byName = new Map(sheets.map((sheet) => [sheet.name, sheet]))
  for (const range of elements(block)) {
    // A database range without the buttons is a named data area, not a filter.
    if (range.attrs["table:display-filter-buttons"] !== "true") continue
    const { sheet: name, cells } = splitAddress(range.attrs["table:target-range-address"] ?? "")
    const sheet = byName.get(name)
    if (!sheet || sheet.autoFilter) continue
    const autoFilter: AutoFilter = { range: cells.join(":") }
    const filter = elements(range).find((c) => c.local === "filter")
    const columns = filter && readColumns(filter)
    if (columns) autoFilter.columns = columns
    sheet.autoFilter = autoFilter
  }
}
