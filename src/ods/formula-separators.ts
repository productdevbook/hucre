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
function mapPunctuation(
  formula: string,
  replace: (char: string, scope: Scope, index: number) => string,
): string {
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

    out += replace(char, scopes.at(-1) ?? "group", i)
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
 * An argument that is a bare union gets parentheses, without which Excel's
 * comma would split it in two: `RANK(1;[.A1]~[.A3])` → `RANK(1,([.A1],[.A3]))`.
 */
export function odsSeparatorsToExcel(formula: string): string {
  if (!/[;|~]/.test(formula)) return formula
  let isExcel = false
  const converted = mapPunctuation(parenthesizeUnions(formula), (char, scope) => {
    if (char === ",") isExcel = true
    if (char === ";") return ","
    if (char === "|" && scope === "array") return ";"
    if (char === "~" && scope === "group") return ","
    return char
  })
  return isExcel ? formula : converted
}

/**
 * Put parentheses around every argument that has a `~` directly in it, and
 * around a whole formula that does: Excel has no bare `=A1,A3` either.
 */
function parenthesizeUnions(formula: string): string {
  if (!formula.includes("~")) return formula
  const parens: Array<{ at: number; paren: string }> = []
  // The bracket around the current character, and its argument so far.
  // The formula itself counts as one.
  const whole = { isCall: true, start: 0, isUnion: false }
  const open = [whole]

  mapPunctuation(formula, (char, scope, index) => {
    if (char === "(" || char === "{") {
      open.push({ isCall: scope === "call", start: index + 1, isUnion: false })
      return char
    }
    const current = open.at(-1)
    if (!current) return char
    if (char === "~") current.isUnion = true
    if (char === ";" || char === ")" || char === "}") {
      if (current.isCall && current.isUnion) {
        parens.push({ at: current.start, paren: "(" }, { at: index, paren: ")" })
      }
      if (char === ";") Object.assign(current, { start: index + 1, isUnion: false })
      else open.pop()
    }
    return char
  })
  if (whole.isUnion) parens.push({ at: 0, paren: "(" }, { at: formula.length, paren: ")" })

  let out = ""
  let from = 0
  for (const { at, paren } of parens.sort((a, b) => a.at - b.at)) {
    out += formula.slice(from, at) + paren
    from = at
  }
  return out + formula.slice(from)
}
