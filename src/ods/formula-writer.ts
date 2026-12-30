// Excel's A1 formula text to OpenFormula. `undefined` means ODF or LibreOffice
// cannot say it; the caller keeps the cached value and drops the formula.

import { letterToCol } from "../cell-utils"
import { MAX_COL_INDEX } from "../limits"
import { dropIllegalXmlChars } from "../xml/writer"
import {
  CELL,
  ERROR,
  NAME,
  NUMBER,
  OPERATOR,
  QUOTED,
  SPACE,
  STRING,
  eat,
  translateArray,
  unquote,
} from "./formula"

const ARRAY = /\{(?:"[^"]*"|[^"{}])*\}/y
const SHEET = `(?:${QUOTED}|[\\p{L}\\p{N}_][\\p{L}\\p{N}_.]*)`
const COL = "\\$?[A-Za-z]{1,3}"
const ROW = "\\$?\\d+"
const REFERENCE = new RegExp(
  `(?:\\$?(${SHEET})(?::(${SHEET}))?!|\\$?(${QUOTED}|[A-Za-z_]\\w*)\\.)?` +
    `(?:(${CELL})(?::(?:\\$?(${SHEET})[!.])?(${CELL}))?|(${COL}):(${COL})|(${ROW}):(${ROW}))` +
    "(?![\\p{L}\\p{N}_.(!\\[\\\\?])",
  "uy",
)

const words = (text: string) => text.split(" ")

// What LibreOffice 25.8 writes when it saves an Excel function as ODF.
const MICROSOFT = words(
  "AGGREGATE BETA.DIST BETA.INV BINOM.DIST BINOM.INV CEILING CEILING.MATH CEILING.PRECISE " +
    "CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHOOSECOLS CHOOSEROWS CONCAT " +
    "CONFIDENCE.NORM CONFIDENCE.T COVARIANCE.P COVARIANCE.S DROP ENCODEURL ERF.PRECISE " +
    "ERFC.PRECISE EXPAND EXPON.DIST F.DIST.RT F.INV.RT F.TEST FILTER FILTERXML FLOOR FLOOR.MATH " +
    "FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT " +
    "FORECAST.LINEAR GAMMA.DIST GAMMA.INV GAMMALN.PRECISE HSTACK HYPGEOM.DIST IFS ISO.CEILING " +
    "LET LOGNORM.DIST LOGNORM.INV MAXIFS MINIFS MODE.MULT MODE.SNGL NEGBINOM.DIST " +
    "NETWORKDAYS.INTL NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV PERCENTILE.EXC PERCENTILE.INC " +
    "PERCENTRANK.EXC PERCENTRANK.INC POISSON.DIST QUARTILE.EXC QUARTILE.INC RANDARRAY RANK.AVG " +
    "RANK.EQ SEQUENCE SORT SORTBY STDEV.P STDEV.S SWITCH T.DIST T.DIST.2T T.DIST.RT T.INV " +
    "T.INV.2T T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL TOROW UNIQUE VAR.P " +
    "VAR.S VSTACK WEBSERVICE WEIBULL.DIST WORKDAY.INTL WRAPCOLS WRAPROWS XLOOKUP XMATCH Z.TEST",
)

const TO_ODF = new Map<string, string>([
  ...MICROSOFT.map((name): [string, string] => [name, `COM.MICROSOFT.${name}`]),
  ...words("CHIDIST CHIINV CHITEST FDIST FINV NORMSDIST NORMSINV TDIST").map(
    (name): [string, string] => [name, `LEGACY.${name}`],
  ),
  ["F.DIST", "FDIST"],
  ["F.INV", "FINV"],
  ["FORMULATEXT", "FORMULA"],
  ["SKEW.P", "SKEWP"],
])

// LibreOffice 25.8 has no such function, so the formula would compute #NAME?.
const NOT_IN_CALC = new Set(
  words(
    "ANCHORARRAY ARRAYTOTEXT BAHTTEXT BINOM.DIST.RANGE BYCOL BYROW CUBEKPIMEMBER CUBEMEMBER " +
      "CUBEMEMBERPROPERTY CUBERANKEDMEMBER CUBESET CUBESETCOUNT CUBEVALUE DBCS DETECTLANGUAGE " +
      "ECMA.CEILING FIELDVALUE GROUPBY IMAGE IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH " +
      "IMTAN ISOMITTED LAMBDA MAKEARRAY MAP PERCENTOF PHONETIC PIVOTBY PQSOURCE PYTHON_STR " +
      "PYTHON_TYPE PYTHON_TYPENAME QUERYSTRING REDUCE REGEXEXTRACT REGEXREPLACE REGEXTEST RTD " +
      "SCAN SINGLE STOCKHISTORY TRANSLATE TRIMRANGE VALUETOTEXT",
  ),
)

function odfSheet(name: string): string {
  return /^[\p{L}\p{N}_]+$/u.test(name) ? `$${name}` : `$'${name.replaceAll("'", "''")}'`
}

const column = (ref: string) => letterToCol(ref.replace(/[$\d]/g, "").toUpperCase())

function odfReference(match: RegExpExecArray, names?: ReadonlySet<string>): string | undefined {
  const [, quotedOrBare, bare, dotted, cell, endSheet, endCell, col, endCol, row, endRow] = match
  const from = cell ?? col ?? row!
  const to = endCell ?? endCol ?? endRow
  if (row === undefined) {
    if (column(from) > MAX_COL_INDEX || (to !== undefined && column(to) > MAX_COL_INDEX)) {
      return undefined
    }
  }
  let first = quotedOrBare ?? dotted
  // `Rate.Q1` may be a sheet and a cell, unless the workbook declares the name.
  if (dotted !== undefined && names?.has(match[0].split(":")[0]!.toLowerCase())) return undefined
  // A quoted name with brackets can only be another workbook's.
  if (first?.includes("[")) return undefined
  let last = bare ?? endSheet
  if (first !== undefined) {
    first = unquote(first)
    const colon = first.indexOf(":")
    if (colon >= 0) {
      last = first.slice(colon + 1)
      first = first.slice(0, colon)
    } else if (last !== undefined) last = unquote(last)
  }
  const head = `${first === undefined ? "" : odfSheet(first)}.${from.toUpperCase()}`
  const tail = last === undefined || last === first ? "" : odfSheet(last)
  if (to === undefined && !tail) return `[${head}]`
  return `[${head}:${tail}.${(to ?? from).toUpperCase()}]`
}

/** `SUM(A1,B1)` -> `of:=SUM([.A1];[.B1])`, or undefined when ODF cannot say it. */
export function excelFormulaToOds(
  formula: string,
  names?: ReadonlySet<string>,
): string | undefined {
  const scanner = { text: formula, at: 0 }
  // One entry per open parenthesis: a comma means something else in each.
  const calls: boolean[] = []
  let out = "of:="
  let operand = false
  let space = ""

  const emit = (text: string, startsOperand: boolean, endsOperand: boolean) => {
    out += space && operand && startsOperand ? "!" : space
    out += text
    space = ""
    operand = endsOperand
  }

  while (scanner.at < formula.length) {
    let match: RegExpExecArray | null
    const next = formula[scanner.at]!
    if ((match = eat(scanner, SPACE))) {
      space += match[0]
      continue
    }
    const start = scanner.at
    if ((match = eat(scanner, REFERENCE))) {
      // A declared `Rate.Q2` after a colon is a name, not the end of the range.
      const colon = names ? match[0].lastIndexOf(":") : -1
      if (colon >= 0 && names!.has(match[0].slice(colon + 1).toLowerCase())) {
        REFERENCE.lastIndex = start
        match = REFERENCE.exec(formula.slice(0, start + colon))
        scanner.at = start + (match?.[0].length ?? 0)
      }
      const reference = match ? odfReference(match, names) : undefined
      if (reference !== undefined) {
        emit(reference, true, true)
        continue
      }
      scanner.at = start
    }
    if ((match = eat(scanner, STRING))) {
      emit(match[0], false, false)
    } else if ((match = eat(scanner, NUMBER))) {
      // Numbers run together would have the reference rule rescan the tail at each.
      if (/^[\p{L}\p{N}_.]/u.test(formula.charAt(scanner.at))) return undefined
      emit(match[0], false, false)
    } else if ((match = eat(scanner, ERROR))) {
      emit(match[0], true, true)
    } else if ((match = eat(scanner, NAME))) {
      let name = match[0]
      const after = formula[scanner.at]
      if (after === "!" || after === "[") return undefined
      if (after === "(") {
        const bare = name.replace(/^_xlfn\.(?:_xlws\.)?/i, "")
        const upper = bare.toUpperCase()
        if (NOT_IN_CALC.has(upper)) return undefined
        name = TO_ODF.get(upper) ?? bare
        emit(name, true, false)
        scanner.at++
        out += "("
        calls.push(true)
      } else if (/^(?:TRUE|FALSE)$/i.test(name)) {
        emit(`${name.toUpperCase()}()`, true, true)
      } else {
        emit(name, true, true)
      }
    } else if ((match = eat(scanner, ARRAY))) {
      const array = translateArray(match[0], { ",": ";", ";": "|" })
      if (array === undefined) return undefined
      emit(array, false, false)
    } else if ((match = eat(scanner, OPERATOR))) {
      emit(match[0], false, false)
    } else if (next === "(") {
      scanner.at++
      emit("(", true, false)
      calls.push(false)
    } else if (next === ")" && calls.length) {
      scanner.at++
      calls.pop()
      emit(")", false, true)
    } else if (next === "," && calls.length) {
      scanner.at++
      emit(calls[calls.length - 1] ? ";" : "~", false, false)
    } else {
      return undefined
    }
  }
  return calls.length ? undefined : dropIllegalXmlChars(out + space)
}
