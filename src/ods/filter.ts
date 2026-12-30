// Auto filters and tables, which ODF keeps as database ranges behind the sheets.

import type {
  AutoFilter,
  AutoFilterColumn,
  MergeRange,
  NamedRange,
  Sheet,
  TableColumn,
  WriteSheet,
} from "../_types"
import { parseCellRef } from "../_cell-ref"
import { MAX_COL_INDEX, MAX_ROW_INDEX } from "../limits"
import { computeTableRange } from "../xlsx/derived-ranges"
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

const withoutLastRow = (range: string): string =>
  range.replace(/(\d+)$/, (row) => String(Math.max(1, Number(row) - 1)))

/** `<table:database-ranges>`; `address` turns a sheet's A1 range into ODF's form. */
export function databaseRanges(
  sheets: WriteSheet[],
  address: (range: string, sheet: string) => string | undefined,
): string {
  const ranges: string[] = []
  sheets.forEach((sheet, index) => {
    for (const table of sheet.tables ?? []) {
      let range = table.range || computeTableRange(table, sheet)
      // A database range has no total row, and sorting would move one into the data.
      if (table.showTotalRow) range = withoutLastRow(range)
      const target = address(range, sheet.name)
      if (!target) continue
      ranges.push(
        xmlSelfClose("table:database-range", {
          "table:name": table.name,
          "table:target-range-address": target,
          "table:display-filter-buttons": String(table.showAutoFilter !== false),
        }),
      )
    }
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

/** Columns that the tables of one workbook may name between them. */
const MAX_TABLE_COLUMNS = 65_536
// Each is compared with the tables before it and with the sheet's merges.
const MAX_TABLE_CANDIDATES = 4096

const TABLE_NAME = /^[\p{L}_\\][\p{L}\p{M}\p{N}_.\\]{0,254}$/u
const R1C1 = /^(r\d*c?\d*|c\d*)$/i

function isTableName(name: string): boolean {
  if (!TABLE_NAME.test(name) || R1C1.test(name)) return false
  if (!/^[a-z]{1,3}\d+$/i.test(name)) return true
  const { row, col } = parseCellRef(name)
  return row < 0 || row > MAX_ROW_INDEX || col > MAX_COL_INDEX
}

const overlaps = (a: MergeRange, b: MergeRange): boolean =>
  a.startRow <= b.endRow &&
  b.startRow <= a.endRow &&
  a.startCol <= b.endCol &&
  b.startCol <= a.endCol

function toRect(cells: string[]): MergeRange | undefined {
  const from = parseCellRef((cells[0] ?? "").replaceAll("$", ""))
  const to = parseCellRef((cells[1] ?? cells[0] ?? "").replaceAll("$", ""))
  const valid = from.row >= 0 && from.col >= 0 && to.row >= from.row && to.col >= from.col
  if (!valid || to.row > MAX_ROW_INDEX || to.col > MAX_COL_INDEX) return
  return { startRow: from.row, startCol: from.col, endRow: to.row, endCol: to.col }
}

/**
 * Name the columns after the header cells, unique without case as Excel
 * makes them, and write the names back: XLSX requires the two to agree.
 */
function nameColumns(sheet: Sheet, rect: MergeRange): TableColumn[] | undefined {
  const { startRow, startCol, endCol } = rect
  for (let col = startCol; col <= endCol; col++) {
    if (sheet.cells?.get(`${startRow},${col}`)?.formula) return
  }
  while (sheet.rows.length <= startRow) sheet.rows.push([])
  const header = sheet.rows[startRow] ?? []
  while (header.length < startCol) header.push(null)
  const used = new Set<string>()
  const suffixes = new Map<string, number>()
  return Array.from({ length: endCol - startCol + 1 }, (_, i) => {
    const col = startCol + i
    const value = header[col]
    const base =
      value instanceof Date
        ? value.toISOString()
        : value === null || value === undefined || value === ""
          ? `Column${i + 1}`
          : String(value)
    const key = base.toLowerCase()
    let suffix = suffixes.get(key) ?? 2
    let name = base
    while (used.has(name.toLowerCase())) name = `${base}${suffix++}`
    suffixes.set(key, suffix)
    used.add(name.toLowerCase())
    if (header[col] !== name) {
      header[col] = name
      const cell = sheet.cells?.get(`${startRow},${col}`)
      if (cell) {
        cell.value = name
        cell.type = "string"
        delete cell.richText
      }
    }
    return { name }
  })
}

interface TableCandidate {
  sheet: Sheet
  name: string
  range: string
  rect: MergeRange
  buttons: boolean
}

/** Set `autoFilter` and `tables` from the database ranges of a spreadsheet. */
export function readDatabaseRanges(
  spreadsheet: XmlElement,
  sheets: Sheet[],
  namedRanges: NamedRange[] = [],
): void {
  const block = elements(spreadsheet).find((c) => c.local === "database-ranges")
  if (!block) return
  const byName = new Map(sheets.map((sheet) => [sheet.name, sheet]))
  const candidates: TableCandidate[] = []
  for (const range of elements(block)) {
    const { sheet: sheetName, cells } = splitAddress(
      range.attrs["table:target-range-address"] ?? "",
    )
    const sheet = byName.get(sheetName)
    if (!sheet) continue
    const buttons = range.attrs["table:display-filter-buttons"] === "true"
    const filter = elements(range).find((c) => c.local === "filter")
    const columns = filter && readColumns(filter)
    const name = range.attrs["table:name"]
    // A named range is a table, unless it filters, which a table cannot say here.
    if (name && !name.startsWith("__Anonymous") && !columns) {
      const headed =
        range.attrs["table:contains-header"] !== "false" &&
        range.attrs["table:orientation"] !== "column"
      const rect = headed && candidates.length < MAX_TABLE_CANDIDATES && toRect(cells)
      if (rect) candidates.push({ sheet, name, range: cells.join(":"), rect, buttons })
      continue
    }
    // A database range without the buttons is a named data area, not a filter.
    if (!buttons || sheet.autoFilter) continue
    const autoFilter: AutoFilter = { range: cells.join(":") }
    if (columns) autoFilter.columns = columns
    sheet.autoFilter = autoFilter
  }
  addTables(candidates, namedRanges)
}

function addTables(candidates: TableCandidate[], namedRanges: NamedRange[]): void {
  const taken = new Set(namedRanges.map((named) => named.name.toLowerCase()))
  const accepted = new Map<Sheet, MergeRange[]>()
  const rejected: TableCandidate[] = []
  let budget = MAX_TABLE_COLUMNS
  for (const candidate of candidates) {
    const { sheet, name, range, rect, buttons } = candidate
    const others = accepted.get(sheet) ?? []
    const filtered = sheet.autoFilter?.columns && toRect(sheet.autoFilter.range.split(":"))
    const valid =
      rect.endRow > rect.startRow &&
      // Checked before the columns are made, as a file repeats wide ranges cheaply.
      rect.endCol - rect.startCol < budget &&
      !taken.has(name.toLowerCase()) &&
      isTableName(name) &&
      !(filtered && overlaps(rect, filtered)) &&
      !others.some((other) => overlaps(rect, other)) &&
      !sheet.merges?.some((merge) => overlaps(rect, merge))
    const columns = valid ? nameColumns(sheet, rect) : undefined
    if (!columns) {
      if (buttons) rejected.push(candidate)
      continue
    }
    budget -= columns.length
    taken.add(name.toLowerCase())
    others.push(rect)
    accepted.set(sheet, others)
    ;(sheet.tables ??= []).push({ name, range, columns, showAutoFilter: buttons })
  }
  // XLSX allows no sheet filter over a table; one without criteria gives way.
  for (const [sheet, rects] of accepted) {
    const rect = sheet.autoFilter && toRect(sheet.autoFilter.range.split(":"))
    if (!rect || !rects.some((other) => overlaps(rect, other))) continue
    for (const table of sheet.tables ?? []) {
      if (table.range === sheet.autoFilter?.range) table.showAutoFilter = true
    }
    delete sheet.autoFilter
  }
  for (const { sheet, range, rect } of rejected) {
    if (sheet.autoFilter || accepted.get(sheet)?.some((other) => overlaps(rect, other))) continue
    sheet.autoFilter = { range }
  }
}
