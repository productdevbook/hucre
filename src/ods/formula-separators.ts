// ── Formula separators: Excel ↔ OpenFormula ─────────────────────────
//
// The two dialects spell the same punctuation differently (ODF 1.3 part 4,
// §5.6 parameters, §5.13 inline arrays, §6.4.13 reference union):
//
//                          Excel         OpenFormula
//   function arguments     IF(a,b,c)     IF(a;b;c)
//   array columns, rows    {1,2;3,4}     {1;2|3;4}
//   reference union        (A1,C1)       ([.A1]~[.C1])
//
// Only the references used to be translated, so every formula with more
// than one argument was an error in LibreOffice, and one read from an .ods
// reached `writeXlsx` as `IF(A1>1;2;3)`, which is not an Excel formula.

/** What the innermost open bracket around a character is. */
type Scope = "call" | "group" | "array"

/** A string literal or a quoted sheet name: text, whatever it contains. */
const QUOTED = /"(?:[^"]|"")*"|'(?:[^']|'')*'/y

/** What a `(` follows when it opens an argument list: a name, or a call's `)`. */
const CALLEE_END = /[\p{L}\p{N}_.)]/u

/**
 * Run `replace` over every character of a formula that is punctuation,
 * telling it which kind of bracket the character sits in. Quoted text and
 * `[…]` — a structured reference in Excel, a cell reference in
 * OpenFormula — are copied through untouched.
 */
function mapPunctuation(formula: string, replace: (char: string, scope: Scope) => string): string {
  const scopes: Scope[] = []
  let out = ""
  let i = 0
  while (i < formula.length) {
    const char = formula[i]!
    if (char === '"' || char === "'") {
      QUOTED.lastIndex = i
      const quoted = QUOTED.exec(formula)?.[0] ?? char
      out += quoted
      i += quoted.length
      continue
    }
    if (char === "[") {
      const end = bracketEnd(formula, i)
      out += formula.slice(i, end)
      i = end
      continue
    }

    if (char === "(") scopes.push(i > 0 && CALLEE_END.test(formula[i - 1]!) ? "call" : "group")
    else if (char === "{") scopes.push("array")
    else if (char === ")" || char === "}") scopes.pop()

    out += replace(char, scopes.at(-1) ?? "group")
    i++
  }
  return out
}

/**
 * The index just past the `]` closing the `[` at `start`. Structured
 * references nest (`Table1[[#All],[Q1]]`) and escape a literal bracket in
 * a column name with `'`.
 */
function bracketEnd(formula: string, start: number): number {
  let depth = 0
  for (let i = start; i < formula.length; i++) {
    const char = formula[i]
    if (char === "'") i++
    else if (char === "[") depth++
    else if (char === "]" && --depth === 0) return i + 1
  }
  return formula.length
}

/** `IF(A1>1,2,3)` → `IF(A1>1;2;3)`, with arrays and unions to match. */
export function excelSeparatorsToOds(formula: string): string {
  if (!/[,;]/.test(formula)) return formula
  return mapPunctuation(formula, (char, scope) => {
    if (char === ",") return scope === "group" ? "~" : ";"
    if (char === ";" && scope === "array") return "|"
    return char
  })
}

/**
 * `IF([.A1]>1;2;3)` → `IF([.A1]>1,2,3)`, with arrays and unions to match.
 *
 * OpenFormula has no bare comma, so a formula containing one is already in
 * Excel's spelling — hucre up to 1.4.0 wrote those — and is returned as it
 * is. Translating it would flatten its `{1,2;3,4}` into a single row.
 *
 * A `~` directly in an argument list stays: as a comma it would split one
 * argument into two.
 */
export function odsSeparatorsToExcel(formula: string): string {
  if (!/[;|~]/.test(formula)) return formula
  let isExcel = false
  const converted = mapPunctuation(formula, (char, scope) => {
    if (char === ",") isExcel = true
    if (char === ";") return ","
    if (char === "|" && scope === "array") return ";"
    if (char === "~" && scope === "group") return ","
    return char
  })
  return isExcel ? formula : converted
}
