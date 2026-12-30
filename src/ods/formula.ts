// OpenFormula (ODF 1.3 Part 4) to Excel's A1 formula text, and the lexer rules
// the writing direction shares. `undefined` means Excel cannot say it; the
// caller keeps the cached value and drops the formula.

import { colToLetter, letterToCol } from "../cell-utils"
import { MAX_COL_INDEX } from "../limits"
import { quoteSheetName } from "../xlsx/sheet-name"

export const STRING: RegExp = /"(?:[^"]|"")*"/y
export const ERROR: RegExp = /#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A)/y
export const NUMBER: RegExp = /(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?/y
export const NAME: RegExp = /[\p{L}_\\][\p{L}\p{N}_.\\?]*/uy
export const SPACE: RegExp = /\s+/y
export const OPERATOR: RegExp = /<>|<=|>=|[-+*/^&=<>%:]/y
// A doubled quote reads as two adjacent strings here, which keeps this linear.
const ARRAY = /\{(?:"[^"]*"|[^"{}])*\}/y
const ELEMENT =
  /\s*("(?:[^"]|"")*"|#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A)|-?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?|TRUE|FALSE)\s*([,;|]|$)/iy

export const QUOTED: string = "'(?:[^']|'')+'"
export const CELL: string = "\\$?[A-Za-z]{1,3}\\$?\\d+"
const COL = "\\$?[A-Za-z]{1,3}"
const ROW = "\\$?\\d+"
const ODF_REFERENCE = /\[((?:'[^']*'|#REF!|[^\]'#])*)\]/y
const ODF_PART = `(?:\\$?(${QUOTED}|[^.'\\[\\]#$:]+))?\\.(${CELL}|${COL}|${ROW})`
const ODF_RANGE = new RegExp(`^${ODF_PART}(?::${ODF_PART})?$`)

const ODF_PREFIX = /^(?:COM\.MICROSOFT|LEGACY)\./i
const RENAMED = new Map([
  ["FDIST", "F.DIST"],
  ["FINV", "F.INV"],
  ["FORMULA", "FORMULATEXT"],
  ["SKEWP", "SKEW.P"],
])
// OpenFormula's own CEILING and FLOOR round negative numbers the other way.
const NOT_IN_EXCEL = /^(?:ORG\.|COM\.|CEILING$|FLOOR$|B$|MULTIPLE\.OPERATIONS$)/

interface Scanner {
  text: string
  at: number
}

export function eat(scanner: Scanner, rule: RegExp): RegExpExecArray | null {
  rule.lastIndex = scanner.at
  const match = rule.exec(scanner.text)
  if (match) scanner.at = rule.lastIndex
  return match
}

export function translateArray(
  array: string,
  separators: Record<string, string>,
): string | undefined {
  const scanner = { text: array.slice(1, -1), at: 0 }
  let out = ""
  while (true) {
    const match = eat(scanner, ELEMENT)
    if (!match) return undefined
    out += match[1]!
    const separator = match[2]!
    if (!separator) return `{${out}}`
    const translated = separators[separator]
    if (translated === undefined) return undefined
    out += translated
  }
}

export const unquote = (sheet: string): string =>
  sheet.startsWith("'") ? sheet.slice(1, -1).replaceAll("''", "'") : sheet

/** How far the relative references of a formula move. */
export interface Shift {
  rows: number
  cols: number
}

function move(ref: string, { rows, cols }: Shift): string {
  const [, col = "", row = ""] = /^(\$?[A-Za-z]+)?(\$?\d+)?$/.exec(ref)!
  let column = col
  if (col && !col.startsWith("$")) {
    const at = letterToCol(col.toUpperCase()) + cols
    if (at < 0 || at > MAX_COL_INDEX) return "#REF!"
    column = colToLetter(at)
  }
  let line = row
  if (row && !row.startsWith("$")) {
    const at = Number(row) + rows
    if (at < 1) return "#REF!"
    line = String(at)
  }
  return column + line
}

function excelReference(body: string, shift: Shift | undefined): string | undefined {
  if (body.includes("#REF!")) return "#REF!"
  const match = ODF_RANGE.exec(body)
  if (!match) return undefined
  const [, sheet, start, endSheet, end] = match
  const from = shift ? move(start!, shift) : start
  const to = shift && end !== undefined ? move(end, shift) : end
  const kind = (ref: string) => (/^\$?\d/.test(ref) ? 1 : /\d/.test(ref) ? 2 : 3)
  if (end === undefined ? kind(start!) !== 2 : kind(start!) !== kind(end)) return undefined

  let prefix = ""
  if (sheet !== undefined) {
    const excelName = (name: string) => (name.startsWith("'") ? name : quoteSheetName(name))
    prefix = excelName(sheet)
    if (endSheet !== undefined && unquote(endSheet) !== unquote(sheet)) {
      const last = excelName(endSheet)
      prefix =
        prefix.startsWith("'") || last.startsWith("'")
          ? `'${`${unquote(sheet)}:${unquote(endSheet)}`.replaceAll("'", "''")}'`
          : `${prefix}:${last}`
    }
    prefix += "!"
  } else if (endSheet !== undefined) return undefined
  const single = to === undefined || (to === from && prefix.includes(":"))
  return single ? prefix + from : `${prefix}${from}:${to}`
}

/** `of:=SUM([.A1];[.B1])` -> `SUM(A1,B1)`, or undefined when Excel cannot say it. */
export function odsFormulaToExcel(formula: string, shift?: Shift): string | undefined {
  // `msoxl:` is Excel's own syntax, kept verbatim by the application that wrote it.
  if (formula.startsWith("msoxl:=")) return formula.slice(7)
  const text = formula.replace(/^(?:of:|oooc:)?=/, "")
  const scanner = { text, at: 0 }
  const calls: boolean[] = []
  let out = ""
  let space = ""
  let intersect = false

  while (scanner.at < text.length) {
    let match: RegExpExecArray | null
    const next = text[scanner.at]!
    let piece: string | undefined
    if ((match = eat(scanner, SPACE))) {
      if (!intersect) space += match[0]
      continue
    }
    if (next === "!") {
      if (intersect) return undefined
      scanner.at++
      space = " "
      intersect = true
      continue
    }
    if ((match = eat(scanner, ODF_REFERENCE))) {
      piece = excelReference(match[1]!, shift)
    } else if ((match = eat(scanner, STRING) ?? eat(scanner, ERROR) ?? eat(scanner, NUMBER))) {
      piece = match[0]
    } else if ((match = eat(scanner, NAME))) {
      const name = match[0]
      if (text[scanner.at] !== "(") {
        piece = name.replace(/^_xlpm\./i, "")
      } else if (/^(?:TRUE|FALSE)$/i.test(name) && text[scanner.at + 1] === ")") {
        scanner.at += 2
        piece = name.toUpperCase()
      } else {
        let excel = name.replace(ODF_PREFIX, "")
        if (excel === name) {
          const upper = name.toUpperCase()
          if (NOT_IN_EXCEL.test(upper)) return undefined
          excel = RENAMED.get(upper) ?? name
        }
        scanner.at++
        piece = `${excel}(`
        calls.push(true)
      }
    } else if ((match = eat(scanner, ARRAY))) {
      piece = translateArray(match[0], { ";": ",", "|": ";" })
    } else if ((match = eat(scanner, OPERATOR))) {
      piece = match[0]
    } else {
      scanner.at++
      if (next === "(") {
        calls.push(false)
        piece = next
      } else if (next === ")") {
        if (calls.pop() !== undefined) piece = next
      } else if ((next === ";" || next === ",") && calls.length) piece = ","
      else if (next === "~" && calls[calls.length - 1] === false) piece = ","
    }
    if (piece === undefined) return undefined
    out += space + piece
    space = ""
    intersect = false
  }
  return calls.length ? undefined : out + space
}
