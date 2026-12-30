// Data validation: <table:content-validations> and the cells that name them.

import type { DataValidation, ValidationOperator, ValidationType } from "../_types"
import { colToLetter, letterToCol } from "../cell-utils"
import { MAX_COL_INDEX, MAX_ROW_INDEX } from "../limits"
import { xmlElement } from "../xml/writer"
import type { XmlElement } from "../xml/parser"
import type { Shift } from "./formula"

/** Translates one formula between the Excel and OpenFormula spellings. */
type Translate = (formula: string) => string | undefined

/** Carries a formula the other dialect cannot express out of a condition. */
const UNTRANSLATABLE = Symbol("untranslatable formula")

function required(translate: Translate): (formula: string) => string {
  return (formula) => {
    const translated = translate(formula)
    if (translated === undefined) throw UNTRANSLATABLE
    return translated
  }
}

function unlessUntranslatable<T>(build: () => T): T | null {
  try {
    return build()
  } catch (error) {
    if (error !== UNTRANSLATABLE) throw error
    return null
  }
}

const COMPARE: Array<[string, ValidationOperator]> = [
  ["<=", "lessThanOrEqual"],
  [">=", "greaterThanOrEqual"],
  ["!=", "notEqual"],
  ["<", "lessThan"],
  [">", "greaterThan"],
  ["=", "equal"],
]

const CONTENT: Partial<Record<ValidationType, string>> = {
  whole: "cell-content-is-whole-number",
  decimal: "cell-content-is-decimal-number",
  date: "cell-content-is-date",
  time: "cell-content-is-time",
}

const quote = (value: string) => `"${value.replaceAll('"', '""')}"`

// ── Excel → ODF ─────────────────────────────────────────────────────

function conditionOf(dv: DataValidation, translateFormula: Translate): string | undefined {
  const toOds = required(translateFormula)
  const { type, formula1, formula2 } = dv
  if (type === "list") {
    let values = dv.values
    if (!values?.length && formula1?.startsWith('"') && formula1.endsWith('"')) {
      values = formula1.slice(1, -1).replaceAll('""', '"').split(",")
    }
    if (values?.length) return `of:cell-content-is-in-list(${values.map(quote).join(";")})`
    return formula1 === undefined ? undefined : `of:cell-content-is-in-list(${toOds(formula1)})`
  }
  if (type === "none" || formula1 === undefined) return undefined
  if (type === "custom") return `of:is-true-formula(${toOds(formula1)})`

  const subject = type === "textLength" ? "cell-content-text-length" : "cell-content"
  const operator = dv.operator ?? "between"
  let test: string
  if (operator === "between" || operator === "notBetween") {
    const not = operator === "between" ? "" : "not-"
    test = `${subject}-is-${not}between(${toOds(formula1)},${toOds(formula2 ?? formula1)})`
  } else {
    const [sign] = COMPARE.find(([, name]) => name === operator)!
    test = `${subject}()${sign}${toOds(formula1)}`
  }
  return type === "textLength" ? `of:${test}` : `of:${CONTENT[type]}() and ${test}`
}

function message(
  tag: string,
  attrs: Record<string, string>,
  text: string | undefined,
  escape: (text: string) => string,
): string {
  const lines = (text ?? "")
    .split("\n")
    .map((line) => xmlElement("text:p", undefined, escape(line)))
  return xmlElement(tag, attrs, lines)
}

interface Rect {
  r1: number
  c1: number
  r2: number
  c2: number
  name: string
}

const CORNER = /^\$?([A-Z]{1,3})?\$?(\d+)?$/i

/** The rectangles of a space-separated `sqref`, whole columns and rows included. */
function rectsOf(range: string, name: string): Rect[] {
  const rects: Rect[] = []
  for (const part of range.split(" ")) {
    const [from = "", to = from] = part.split(":")
    const a = CORNER.exec(from)
    const b = CORNER.exec(to)
    if (!part || !a || !b) continue
    const c1 = a[1] ? letterToCol(a[1].toUpperCase()) : 0
    const c2 = b[1] ? letterToCol(b[1].toUpperCase()) : MAX_COL_INDEX
    const r1 = a[2] ? Number(a[2]) - 1 : 0
    const r2 = b[2] ? Number(b[2]) - 1 : MAX_ROW_INDEX
    if (r1 < 0 || r1 > r2 || r2 > MAX_ROW_INDEX || c1 > c2 || c2 > MAX_COL_INDEX) continue
    rects.push({ r1, c1, r2, c2, name })
  }
  return rects
}

/** One sheet's validated areas, looked up as the writer walks its rows. */
export interface SheetValidations {
  rowCount: number
  colCount: number
  /** Whether the row set changes at `row`, so a repeated run must end there. */
  startsAt: (row: number) => boolean
  /** The areas covering one row, in declaration order. */
  row: (row: number) => Rect[]
}

export interface ValidationWriter {
  /** Declare one sheet's validations and say where they apply. */
  sheet: (name: string, validations: DataValidation[] | undefined) => SheetValidations
  /** `<table:content-validations>`, or nothing when no sheet has one. */
  element: () => string
}

export function createValidationWriter(
  toOds: Translate,
  escape: (text: string) => string,
): ValidationWriter {
  const elements: string[] = []

  return {
    sheet(name: string, validations: DataValidation[] | undefined): SheetValidations {
      const rects: Rect[] = []
      for (const dv of validations ?? []) {
        const id = `val${elements.length + 1}`
        const areas = rectsOf(dv.range, id)
        const first = areas[0]
        if (!first) continue
        const condition = unlessUntranslatable(() => conditionOf(dv, toOds))
        if (condition === null) continue
        rects.push(...areas)
        const children: string[] = []
        if (dv.showInputMessage || dv.inputTitle || dv.inputMessage) {
          const attrs = {
            "table:title": dv.inputTitle ?? "",
            "table:display": String(Boolean(dv.showInputMessage)),
          }
          children.push(message("table:help-message", attrs, dv.inputMessage, escape))
        }
        if (dv.showErrorMessage || dv.errorTitle || dv.errorMessage || dv.errorStyle) {
          const attrs = {
            "table:message-type": dv.errorStyle ?? "stop",
            "table:title": dv.errorTitle ?? "",
            "table:display": String(Boolean(dv.showErrorMessage)),
          }
          children.push(message("table:error-message", attrs, dv.errorMessage, escape))
        }
        const sheetName = /^\w+$/.test(name) ? name : `'${name.replaceAll("'", "''")}'`
        elements.push(
          xmlElement(
            "table:content-validation",
            {
              "table:name": id,
              "table:condition": condition,
              "table:allow-empty-cell": String(Boolean(dv.allowBlank)),
              "table:base-cell-address": `${sheetName}.${colToLetter(first.c1)}${first.r1 + 1}`,
            },
            children,
          ),
        )
      }

      const edges = new Set<number>()
      let rowCount = 0
      let colCount = 0
      for (const { r1, r2, c2 } of rects) {
        edges.add(r1).add(r2 + 1)
        rowCount = Math.max(rowCount, r2 + 1)
        colCount = Math.max(colCount, c2 + 1)
      }
      // Rows are asked for in order, so only areas starting or ending here change the answer.
      const starts = rects.map((_, i) => i).sort((a, b) => rects[a]!.r1 - rects[b]!.r1 || a - b)
      let next = 0
      let at = -1
      let active: number[] = []
      let covering: Rect[] = []
      return {
        rowCount,
        colCount,
        startsAt: (row) => edges.has(row),
        row(row) {
          if (row < at) {
            next = 0
            active = []
            covering = []
          }
          if (row !== at) {
            at = row
            const kept = active.filter((i) => rects[i]!.r2 >= row)
            let changed = kept.length !== active.length
            while (next < starts.length && rects[starts[next]!]!.r1 <= row) {
              const i = starts[next++]!
              if (rects[i]!.r2 < row) continue
              kept.push(i)
              changed = true
            }
            active = kept
            // The first area declared wins where two overlap.
            if (changed) covering = active.sort((a, b) => a - b).map((i) => rects[i]!)
          }
          return covering
        },
      }
    },

    element: () =>
      elements.length ? xmlElement("table:content-validations", undefined, elements) : "",
  }
}

// ── ODF → Excel ─────────────────────────────────────────────────────

/** Split at top-level `,` or `;`, leaving strings, brackets and calls whole. */
export function splitArguments(text: string): string[] {
  const out: string[] = []
  let depth = 0
  let quoted = ""
  let start = 0
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]!
    if (quoted) {
      if (ch === quoted) quoted = ""
    } else if (ch === '"' || ch === "'") quoted = ch
    else if (ch === "(" || ch === "[" || ch === "{") depth++
    else if (ch === ")" || ch === "]" || ch === "}") depth--
    else if ((ch === "," || ch === ";") && !depth) {
      out.push(text.slice(start, i).trim())
      start = i + 1
    }
  }
  out.push(text.slice(start).trim())
  return out
}

function parseCondition(
  condition: string,
  translateFormula: Translate,
): Partial<DataValidation> | undefined {
  const toExcel = required(translateFormula)
  let text = condition.replace(/^(?:of|oooc|msoxl):/, "").trim()
  if (!text) return { type: "none" }
  const call = (name: string) =>
    text.startsWith(`${name}(`) && text.endsWith(")") ? text.slice(name.length + 1, -1) : undefined

  const custom = call("is-true-formula")
  if (custom !== undefined) return { type: "custom", formula1: toExcel(custom) }
  const list = call("cell-content-is-in-list")
  if (list !== undefined) {
    const items = splitArguments(list)
    return items.every((item) => /^"(?:[^"]|"")*"$/.test(item))
      ? { type: "list", values: items.map((item) => item.slice(1, -1).replaceAll('""', '"')) }
      : { type: "list", formula1: toExcel(list) }
  }

  let type: ValidationType | undefined
  for (const [name, prefix] of Object.entries(CONTENT)) {
    const head = `${prefix}() and `
    if (text.startsWith(head)) {
      type = name as ValidationType
      text = text.slice(head.length).trim()
    }
  }
  const subject = text.startsWith("cell-content-text-length")
    ? "cell-content-text-length"
    : "cell-content"
  if (subject === "cell-content-text-length") type = "textLength"
  if (!type) return undefined

  for (const [suffix, operator] of [
    ["-is-between", "between"],
    ["-is-not-between", "notBetween"],
  ] as const) {
    const inner = call(subject + suffix)
    if (inner !== undefined) {
      const [from, to] = splitArguments(inner)
      if (to === undefined) return undefined
      return { type, operator, formula1: toExcel(from!), formula2: toExcel(to) }
    }
  }
  const head = `${subject}()`
  if (!text.startsWith(head)) return undefined
  const rest = text.slice(head.length)
  const compare = COMPARE.find(([sign]) => rest.startsWith(sign))
  if (!compare) return undefined
  return { type, operator: compare[1], formula1: toExcel(rest.slice(compare[0].length)) }
}

const attrChild = (el: XmlElement, local: string) =>
  el.children.find((c): c is XmlElement => typeof c !== "string" && c.local === local)

function textOf(el: XmlElement): string {
  return el.children.map((c) => (typeof c === "string" ? c : textOf(c))).join("")
}

function messageText(el: XmlElement): string {
  return el.children
    .filter((c): c is XmlElement => typeof c !== "string" && c.local === "p")
    .map(textOf)
    .join("\n")
}

interface Area {
  r1: number
  c1: number
  r2: number
  c2: number
}

/** Gathers the cells naming each validation of one table into rectangles. */
export interface TableValidations {
  /** One `table:table-row`, with its repeat count. */
  add: (row: XmlElement, repeat: number) => void
  finish: () => DataValidation[] | undefined
}

/** A collector per table, or `undefined` when the document declares no validation. */
export function createValidationReader(
  spreadsheet: XmlElement,
  toExcel: (formula: string, shift?: Shift) => string | undefined,
): (() => TableValidations) | undefined {
  const declared = new Map<string, XmlElement>()
  const block = attrChild(spreadsheet, "content-validations")
  for (const el of block?.children ?? []) {
    if (typeof el !== "string") declared.set(el.attrs["table:name"]!, el)
  }

  return declared.size === 0
    ? undefined
    : () => {
        const areas = new Map<string, Area[]>()
        const open = new Map<string, Area>()
        let at = 0
        return {
          /** One `table:table-row`, with its repeat count. */
          add(row: XmlElement, repeat: number): void {
            const r1 = at
            const r2 = Math.min(at + repeat, MAX_ROW_INDEX + 1) - 1
            at += repeat
            if (r2 < r1) return
            let col = 0
            let run: { c1: number; c2: number; name: string } | undefined
            const flush = () => {
              if (!run) return
              const key = `${run.c1},${run.c2},${run.name}`
              let area = open.get(key)
              if (area?.r2 === r1 - 1) area.r2 = r2
              else {
                area = { r1, c1: run.c1, r2, c2: run.c2 }
                open.set(key, area)
                if (!areas.has(run.name)) areas.set(run.name, [])
                areas.get(run.name)!.push(area)
              }
              run = undefined
            }
            for (const cell of row.children) {
              if (typeof cell === "string" || !cell.local.endsWith("table-cell")) continue
              const count = Number(cell.attrs["table:number-columns-repeated"] ?? "1")
              if (!(count > 0)) continue
              const end = Math.min(col + Math.ceil(count), MAX_COL_INDEX + 1) - 1
              const name = cell.attrs["table:content-validation-name"]
              if (run && run.name !== name) flush()
              if (name !== undefined && declared.has(name) && end >= col) {
                if (run) run.c2 = end
                else run = { c1: col, c2: end, name }
              }
              col = end + 1
            }
            flush()
          },
          finish(): DataValidation[] | undefined {
            const out: DataValidation[] = []
            // Declaration order, which is the order they were written in.
            for (const [name, el] of declared) {
              const list = areas.get(name)
              if (!list) continue
              const condition = el.attrs["table:condition"] ?? ""
              const base = /\.\$?([A-Z]{1,3})\$?(\d+)$/.exec(
                el.attrs["table:base-cell-address"] ?? "",
              )
              let shift: Shift | undefined
              if (base) {
                const col = letterToCol(base[1]!)
                const row = Number(base[2]) - 1
                // A formula is written against the first area listed, so the
                // one the base cell heads goes first.
                const head = list.findIndex((area) => area.r1 === row && area.c1 === col)
                if (head > 0) list.unshift(...list.splice(head, 1))
                const rows = list[0]!.r1 - row
                const cols = list[0]!.c1 - col
                if (rows || cols) shift = { rows, cols }
              }
              const parsed = unlessUntranslatable(() =>
                parseCondition(condition, (formula) => toExcel(formula, shift)),
              )
              if (!parsed) continue
              const range = list
                .map(({ r1, c1, r2, c2 }) => {
                  const from = `${colToLetter(c1)}${r1 + 1}`
                  return r1 === r2 && c1 === c2 ? from : `${from}:${colToLetter(c2)}${r2 + 1}`
                })
                .join(" ")
              const dv = { ...parsed, range } as DataValidation
              if (el.attrs["table:allow-empty-cell"] !== "false") dv.allowBlank = true
              const help = attrChild(el, "help-message")
              if (help) {
                if (help.attrs["table:display"] === "true") dv.showInputMessage = true
                if (help.attrs["table:title"]) dv.inputTitle = help.attrs["table:title"]
                const text = messageText(help)
                if (text) dv.inputMessage = text
              }
              const error = attrChild(el, "error-message")
              if (error) {
                if (error.attrs["table:display"] === "true") dv.showErrorMessage = true
                const style = error.attrs["table:message-type"]
                if (style === "warning" || style === "information") dv.errorStyle = style
                if (error.attrs["table:title"]) dv.errorTitle = error.attrs["table:title"]
                const text = messageText(error)
                if (text) dv.errorMessage = text
              }
              out.push(dv)
            }
            return out.length ? out : undefined
          },
        }
      }
}
