// Conditional formats, which Calc keeps in its own `calcext` elements after the
// rows of a table. Their formats are named cell styles of styles.xml.

import type { CellStyle, ConditionalRule, Sheet, WriteSheet } from "../_types"
import { parseCellRef } from "../_cell-ref"
import { xmlElement, xmlSelfClose } from "../xml/writer"
import type { XmlElement } from "../xml/parser"
import { addressList, fullRange, splitAddress } from "./address"
import { odsFormulaToExcel } from "./formula"
import { createStyleCollector, getOrCreateStyleName } from "./style-writer"
import { splitArguments } from "./validation"

type Cfvo = { type: "min" | "max" | "num" | "percent" | "percentile"; value?: string }

const CFVO: Array<[Cfvo["type"], string]> = [
  ["min", "minimum"],
  ["max", "maximum"],
  ["num", "number"],
  ["percent", "percent"],
  ["percentile", "percentile"],
]

const COMPARE: Array<[string, NonNullable<ConditionalRule["operator"]>]> = [
  [">=", "greaterThanOrEqual"],
  ["<=", "lessThanOrEqual"],
  ["!=", "notEqual"],
  [">", "greaterThan"],
  ["<", "lessThan"],
  ["=", "equal"],
]

const TEXT = {
  containsText: "contains-text",
  notContainsText: "not-contains-text",
  beginsWith: "begins-with",
  endsWith: "ends-with",
} as const

const SIMPLE = {
  duplicateValues: "duplicate",
  uniqueValues: "unique",
  aboveAverage: "above-average",
} as const

/** The formula Excel stores beside a rule of one of these types. */
function impliedFormula(type: ConditionalRule["type"], cell: string, text = ""): string {
  const quoted = `"${text.replaceAll('"', '""')}"`
  if (type === "containsText") return `NOT(ISERROR(SEARCH(${quoted},${cell})))`
  if (type === "notContainsText") return `ISERROR(SEARCH(${quoted},${cell}))`
  if (type === "beginsWith") return `LEFT(${cell},LEN(${quoted}))=${quoted}`
  if (type === "endsWith") return `RIGHT(${cell},LEN(${quoted}))=${quoted}`
  return `LEN(TRIM(${cell}))${type === "containsBlanks" ? "=0" : ">0"}`
}

// ── Excel → ODF ─────────────────────────────────────────────────────

export interface ConditionalWriter {
  /** `<calcext:conditional-formats>` of one table. */
  sheet: (sheet: WriteSheet) => string
  /** The cell styles the conditions name, for styles.xml. */
  styles: () => string[]
}

export function createConditionalWriter(
  translate: (formula: string) => string | undefined,
  address: (range: string, sheet: string) => string | undefined,
): ConditionalWriter {
  const collector = createStyleCollector()
  // Apart from the names content.xml gives its automatic styles.
  collector.counter = collector.dataStyleCounter = 1_000_000_000
  const styleName = (style: CellStyle | undefined) =>
    (style && getOrCreateStyleName(collector, style)) || "Default"

  /** `calcext:value` of a rule, or undefined when Calc has no such condition. */
  function valueOf(rule: ConditionalRule, cell: string): string | undefined {
    const { type, operator, text } = rule
    const formulas = [rule.formula ?? []].flat().map(translate)
    const [first, second] = formulas
    if (type === "cellIs") {
      if (!first) return undefined
      if (operator === "between" || operator === "notBetween") {
        const name = operator === "between" ? "between" : "not-between"
        return second && `${name}(${first},${second})`
      }
      const sign = COMPARE.find(([, name]) => name === operator)?.[0]
      return sign && sign + first
    }
    if (type === "expression") return first && `formula-is(${first})`
    if (type === "containsBlanks" || type === "notContainsBlanks") {
      const formula = first ?? translate(impliedFormula(type, cell))
      return formula && `formula-is(${formula})`
    }
    if (type in TEXT) {
      return text === undefined
        ? undefined
        : `${TEXT[type as keyof typeof TEXT]}("${text.replaceAll('"', '""')}")`
    }
    return SIMPLE[type as keyof typeof SIMPLE]
  }

  /** A threshold, or undefined when its type or formula has no ODF form. */
  function entry(tag: string, { type, value }: Cfvo, attrs: Record<string, string> = {}) {
    // OOXML also types a threshold "formula", which the model does not name.
    const isFormula =
      (type as string) === "formula" || (value !== undefined && !Number.isFinite(Number(value)))
    let kind = CFVO.find(([name]) => name === type)?.[1]
    let written: string | undefined = value ?? "0"
    if (isFormula) {
      written = value === undefined ? undefined : translate(value)
      kind = "formula"
    }
    if (kind === undefined || written === undefined) return undefined
    return xmlSelfClose(tag, {
      ...attrs,
      "calcext:value": written,
      "calcext:type": kind,
    })
  }

  const color = (argb = "000000") => `#${argb.slice(-6).toLowerCase()}`
  const complete = (entries: Array<string | undefined>): entries is string[] =>
    !entries.includes(undefined)

  /** The element of a rule that paints by value. */
  function scale({ colorScale, dataBar, iconSet }: ConditionalRule): string | undefined {
    if (colorScale) {
      const entries = colorScale.cfvo.map((cfvo, i) =>
        entry("calcext:color-scale-entry", cfvo, {
          "calcext:color": color(colorScale.colors[i]),
        }),
      )
      if (!complete(entries)) return undefined
      return xmlElement("calcext:color-scale", undefined, entries)
    }
    if (dataBar) {
      const bars = dataBar.cfvo.map((cfvo) => entry("calcext:formatting-entry", cfvo))
      if (!complete(bars)) return undefined
      const attrs = { "calcext:positive-color": color(dataBar.color) }
      return xmlElement("calcext:data-bar", attrs, bars)
    }
    // Calc's file format has no reversed icon set.
    if (!iconSet || iconSet.reverse) return undefined
    const entries = iconSet.cfvo.map((cfvo, i) =>
      entry(
        "calcext:formatting-entry",
        cfvo,
        i === 0 && iconSet.showValue === false ? { "calcext:show-value": "false" } : {},
      ),
    )
    if (!complete(entries)) return undefined
    return xmlElement("calcext:icon-set", { "calcext:icon-set-type": iconSet.iconSet }, entries)
  }

  return {
    sheet(sheet) {
      // Calc lets the format listed first win, so formats go in priority order
      // and a range is listed again when another one ranks between its rules.
      const runs: Array<[string, ConditionalRule[]]> = []
      const ordered = [...(sheet.conditionalRules ?? [])].sort((a, b) => a.priority - b.priority)
      for (const rule of ordered) {
        const last = runs[runs.length - 1]
        if (last?.[0] === rule.range) last[1].push(rule)
        else runs.push([rule.range, [rule]])
      }
      const formats: string[] = []
      for (const [range, rules] of runs) {
        const parts = range.split(/[ ,]+/).map(fullRange)
        const targets = parts.map((part) => address(part, sheet.name)).filter(Boolean)
        if (!targets.length) continue
        const base = targets[0]!.split(":")[0]!
        const cell = parts[0]!.split(":")[0]!.replaceAll("$", "")
        const conditions: string[] = []
        for (const rule of rules) {
          const painted = scale(rule)
          if (painted !== undefined) {
            conditions.push(painted)
            continue
          }
          const value = valueOf(rule, cell)
          if (value === undefined) continue
          conditions.push(
            xmlSelfClose("calcext:condition", {
              "calcext:apply-style-name": styleName(rule.style),
              "calcext:value": value,
              "calcext:base-cell-address": base,
            }),
          )
        }
        if (!conditions.length) continue
        const attrs = { "calcext:target-range-address": targets.join(" ") }
        formats.push(xmlElement("calcext:conditional-format", attrs, conditions))
      }
      return formats.length ? xmlElement("calcext:conditional-formats", undefined, formats) : ""
    },
    styles: () => [...collector.dataStyleElements.values(), ...collector.styleElements.values()],
  }
}

// ── ODF → Excel ─────────────────────────────────────────────────────

const elements = (el: XmlElement): XmlElement[] =>
  el.children.filter((c): c is XmlElement => typeof c !== "string")

function readCfvo(el: XmlElement): Cfvo {
  const kind = el.attrs["calcext:type"]
  const raw = el.attrs["calcext:value"] ?? ""
  if (kind === "formula") {
    return { type: "num", value: odsFormulaToExcel(`of:=${raw}`) ?? raw }
  }
  const type = CFVO.find(([, name]) => name === kind)?.[0] ?? "num"
  return type === "min" || type === "max" ? { type } : { type, value: raw }
}

const argb = (color: string | undefined) => `FF${(color ?? "#000000").slice(1).toUpperCase()}`

type Parsed = Partial<ConditionalRule> & { type: ConditionalRule["type"] }

function readCondition(
  condition: string,
  cell: string,
  excel: (formula: string) => string | undefined,
): Parsed | undefined {
  const call = /^([a-z-]+)\(([\s\S]*)\)$/.exec(condition)
  if (call) {
    const [, name, inner] = call as unknown as [string, string, string]
    if (name === "between" || name === "not-between") {
      const formula = splitArguments(inner).map(excel)
      if (formula.length !== 2 || !formula[0] || !formula[1]) return undefined
      const operator = name === "between" ? "between" : "notBetween"
      return { type: "cellIs", operator, formula: formula as string[] }
    }
    if (name === "formula-is") {
      const formula = excel(inner)
      if (!formula) return undefined
      const blank = /^LEN\(TRIM\([A-Z]+\d+\)\)(=0|>0)$/.exec(formula)?.[1]
      const type = blank ? (blank === "=0" ? "containsBlanks" : "notContainsBlanks") : "expression"
      return { type, formula }
    }
    const type = (Object.keys(TEXT) as Array<keyof typeof TEXT>).find((key) => TEXT[key] === name)
    if (!type || !inner.startsWith('"') || !inner.endsWith('"')) return undefined
    const text = inner.slice(1, -1).replaceAll('""', '"')
    return { type, text, formula: impliedFormula(type, cell, text) }
  }
  const compare = COMPARE.find(([sign]) => condition.startsWith(sign))
  if (compare) {
    const formula = excel(condition.slice(compare[0].length))
    return formula ? { type: "cellIs", operator: compare[1], formula } : undefined
  }
  const type = (Object.keys(SIMPLE) as Array<keyof typeof SIMPLE>).find(
    (key) => SIMPLE[key] === condition,
  )
  return type && { type }
}

function readRule(
  el: XmlElement,
  cell: string,
  styles: Map<string, CellStyle>,
): Parsed | undefined {
  if (el.local === "color-scale") {
    const entries = elements(el)
    return {
      type: "colorScale",
      colorScale: {
        cfvo: entries.map(readCfvo),
        colors: entries.map((e) => argb(e.attrs["calcext:color"])),
      },
    }
  }
  if (el.local === "data-bar") {
    return {
      type: "dataBar",
      dataBar: {
        cfvo: elements(el).map(readCfvo),
        color: argb(el.attrs["calcext:positive-color"]),
      },
    }
  }
  if (el.local === "icon-set") {
    const entries = elements(el)
    const iconSet: NonNullable<ConditionalRule["iconSet"]> = {
      iconSet: el.attrs["calcext:icon-set-type"] ?? "3Arrows",
      cfvo: entries.map(readCfvo) as NonNullable<ConditionalRule["iconSet"]>["cfvo"],
    }
    if (entries[0]?.attrs["calcext:show-value"] === "false") iconSet.showValue = false
    return { type: "iconSet", iconSet }
  }
  if (el.local !== "condition") return undefined
  const base = splitAddress(el.attrs["calcext:base-cell-address"] ?? "").cells[0]!
  // Relative references are written against the base cell, which Excel
  // expects to be the first cell of the range.
  const from = parseCellRef(base.replaceAll("$", ""))
  const to = parseCellRef(cell)
  // Without a base cell there is nothing to move the references from.
  const based = from.row >= 0 && from.col >= 0
  const shift = based ? { rows: to.row - from.row, cols: to.col - from.col } : { rows: 0, cols: 0 }
  const rule = readCondition(el.attrs["calcext:value"] ?? "", cell, (formula) =>
    odsFormulaToExcel(`of:=${formula}`, shift.rows || shift.cols ? shift : undefined),
  )
  const style = styles.get(el.attrs["calcext:apply-style-name"] ?? "")
  if (rule && style && el.attrs["calcext:apply-style-name"] !== "Default") rule.style = style
  return rule
}

export function readConditionalRules(
  table: XmlElement,
  sheet: Sheet,
  styles: Map<string, CellStyle>,
): void {
  const rules: ConditionalRule[] = []
  for (const block of elements(table)) {
    if (block.local !== "conditional-formats") continue
    for (const format of elements(block)) {
      const range = addressList(format.attrs["calcext:target-range-address"] ?? "")
        .map((address) => splitAddress(address).cells.join(":").replaceAll("$", ""))
        .join(" ")
      const cell = /^[A-Z]+\d+/.exec(range)?.[0]
      if (!cell) continue
      for (const el of elements(format)) {
        const rule = readRule(el, cell, styles)
        if (rule) rules.push({ ...rule, priority: rules.length + 1, range })
      }
    }
  }
  if (rules.length) sheet.conditionalRules = rules
}
