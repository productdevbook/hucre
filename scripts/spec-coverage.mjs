#!/usr/bin/env node
// ── Spec coverage: what the format defines against what hucre handles ─
//
// Finding gaps by probing finds one at a time, and only the ones someone
// thought to probe for. The formats are specified, and the specifications
// are machine-readable — ECMA-376 ships XSDs for SpreadsheetML, OASIS
// ships a RELAX NG grammar for ODF. So the gap list can be *derived*
// rather than discovered.
//
// This reads a schema, reads hucre's source, reads the fixture corpus,
// and crosses the three:
//
//   in spec + in corpus + in code   supported, and a real file exercises it
//   in spec + in corpus + NOT code  **a gap that occurs in files people have**
//   in spec + no corpus + in code   supported, nothing here exercises it
//   in spec + no corpus + NOT code  not supported, and nothing here needs it
//
// The second row is the point. It is the difference between "hucre does
// not implement all of ECMA-376" — true of every implementation, Excel
// included — and "hucre drops something that is in the files you have".
//
// What this is not: a conformance test. Finding the name `pivotField` in
// `src/` does not prove hucre reads it correctly, only that something
// there knows the word. It answers "what have we never heard of", which
// is the question that cannot be answered by testing.
//
// The schemas are not vendored — ECMA-376 is a 42 MB download and the
// ODF grammar is 583 KB, and neither is hucre's to redistribute:
//
//   curl -sSLO https://www.ecma-international.org/wp-content/uploads/ECMA-376-1_5th_edition_december_2016.zip
//   unzip -o ECMA-376-1_5th_edition_december_2016.zip OfficeOpenXML-XMLSchema-Strict.zip
//   unzip -o OfficeOpenXML-XMLSchema-Strict.zip -d xsd
//   curl -sSLO https://docs.oasis-open.org/office/OpenDocument/v1.3/os/schemas/OpenDocument-v1.3-schema.rng
//
//   node scripts/spec-coverage.mjs --sml xsd/sml.xsd --odf OpenDocument-v1.3-schema.rng
//
// Either may be omitted. Add --inventory inventory.json for a full
// vocabulary listing alongside the Markdown report.

import { execFileSync } from "node:child_process"
import { readdirSync, readFileSync, statSync, writeFileSync } from "node:fs"
import { join, extname, resolve } from "node:path"

// ── Arguments ────────────────────────────────────────────────────────

const args = new Map()
for (let i = 2; i < process.argv.length; i += 2) {
  args.set(process.argv[i].replace(/^--/, ""), process.argv[i + 1])
}
const smlPath = args.get("sml")
const odfPath = args.get("odf")
const outPath = args.get("out") ?? "docs/SPEC-COVERAGE.md"
const inventoryPath = args.get("inventory")
if (
  args.has("inventory") &&
  (!inventoryPath || inventoryPath.startsWith("--") || resolve(inventoryPath) === resolve(outPath))
) {
  throw new Error("--inventory requires a JSON path distinct from --out")
}
const srcDir = args.get("src") ?? "src"
const fixturesDir = args.get("fixtures") ?? "test/fixtures"

// Offline test evidence is independent of the schema vocabulary report.
//   node scripts/spec-coverage.mjs --list-tests
//   node scripts/spec-coverage.mjs --evidence evidence.json [--vitest vitest.json]
if (args.has("list-tests") || args.has("evidence") || args.has("vitest")) {
  testEvidence()
  process.exit(process.exitCode ?? 0)
}

if (!smlPath && !odfPath) {
  console.error("usage: node scripts/spec-coverage.mjs --sml <sml.xsd> --odf <odf.rng>")
  console.error("       (see the header of this file for where to get them)")
  process.exit(1)
}

// ── The names hucre's source knows ───────────────────────────────────

/**
 * Every string literal in `src/`.
 *
 * A reader switches on a local name — `case "sheetPr"` — and a writer
 * emits one, so a name the source has never heard of cannot appear as a
 * literal anywhere in it. The converse does not hold, which is why the
 * report says "mentioned" rather than "supported".
 */
function sourceLiterals(dir) {
  /** The whole literal is the name: `case "sheetPr"`, `attr["spans"]`. */
  const exact = new Set()
  /** The name occurs anywhere, including inside a longer template. */
  let corpusText = ""

  const walk = (d) => {
    for (const entry of readdirSync(d)) {
      const p = join(d, entry)
      if (statSync(p).isDirectory()) walk(p)
      else if (extname(p) === ".ts") {
        const text = readFileSync(p, "utf8")
        corpusText += text + "\n"
        // A quoted literal — `case "sheetPr"` — is how a reader switches.
        for (const m of text.matchAll(/["'`]([A-Za-z_][\w:.-]*)["'`]/g)) exact.add(m[1])
        // An object key — `xmlSelfClose("calcPr", { calcId: 0 })` — is how
        // a writer emits an attribute. Missing this form reported a dozen
        // attributes hucre writes on every workbook as unknown to it.
        for (const m of text.matchAll(/(?:^|[{,\s])([A-Za-z_]\w*)\s*:/gm)) exact.add(m[1])
      }
    }
  }
  walk(dir)

  // Two signals, because one is not enough. A writer that emits
  // `<calcPr fullCalcOnLoad="1"/>` as one template has the name nowhere
  // as a literal of its own, so an exact-match-only report calls it a
  // gap — and hucre has written that attribute since #474. A
  // word-anywhere report has the opposite fault: `row`, `count`, `name`
  // and `value` occur in any codebase, so everything looks handled.
  //
  // Reporting both separates "the source switches on this" from "the
  // word appears somewhere" from "never heard of it".
  return {
    exact,
    mentions(name) {
      return new RegExp(`\\b${name.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}\\b`).test(corpusText)
    },
  }
}

// ── The names the corpus actually contains ───────────────────────────

function corpusNames({ fileCount, examples }) {
  const keys = Object.keys(examples)
  function names(prefix) {
    return new Set(
      keys.filter((key) => key.startsWith(prefix)).map((key) => key.slice(prefix.length)),
    )
  }
  return { fileCount, examples, elements: names("element:"), attributes: names("attribute:") }
}

// ── SpreadsheetML, from the XSD ──────────────────────────────────────

/**
 * Every element and attribute the schema declares, grouped by the
 * complexType that declares it — which is the unit a reader works in.
 */
function parseSml(path) {
  const xsd = readFileSync(path, "utf8")
  const types = []

  for (const block of xsd.split(/<xsd:complexType\s/).slice(1)) {
    const nameMatch = block.match(/^name="(CT_[\w]+)"/)
    if (!nameMatch) continue
    const body = block.split("</xsd:complexType>")[0]

    const elements = [...body.matchAll(/<xsd:element\s+name="([\w]+)"/g)].map((m) => m[1])
    const attributes = [...body.matchAll(/<xsd:attribute\s+name="([\w]+)"/g)].map((m) => m[1])
    if (elements.length === 0 && attributes.length === 0) continue

    types.push({ name: nameMatch[1], elements, attributes })
  }
  return types
}

// ── ODF, from the RELAX NG grammar ───────────────────────────────────

/** Elements and attributes in the namespaces a spreadsheet uses. */
function parseOdf(path) {
  const rng = readFileSync(path, "utf8")
  // `table:` and `office:` are the spreadsheet's own vocabulary, and
  // `number:` is the data-style one. `style:`, `text:`, `draw:` and `fo:`
  // are shared with the rest of ODF — most of a text document's grammar
  // is reachable from a cell, and listing all of it would bury the part
  // that is about spreadsheets in a thousand lines that are not.
  const wanted = /^(table|office|number):/

  const elements = new Map()
  for (const m of rng.matchAll(/<(?:\w+:)?element\s+name="([\w:.-]+)"/g)) {
    if (!wanted.test(m[1])) continue
    elements.set(m[1], (elements.get(m[1]) ?? 0) + 1)
  }

  const attributes = new Map()
  for (const m of rng.matchAll(/<(?:\w+:)?attribute\s+name="([\w:.-]+)"/g)) {
    if (!wanted.test(m[1])) continue
    attributes.set(m[1], (attributes.get(m[1]) ?? 0) + 1)
  }
  return { elements: [...elements.keys()].sort(), attributes: [...attributes.keys()].sort() }
}

// ── Triage ───────────────────────────────────────────────────────────

/**
 * Gaps that have been looked at and deliberately left.
 *
 * The point of writing them down is the ratchet: a regeneration lists
 * only what is *not* here, so a new gap stands out instead of being lost
 * in thirty already-judged ones. Removing a name from this map is how you
 * reopen the question.
 */
const REVIEWED = new Map(
  Object.entries({
    // Window geometry and view state. Where a window sat on someone's
    // screen is not data, and hucre does not model a window.
    autoFilterDateGrouping: "view state — not modelled",
    firstSheet: "view state — not modelled",
    minimized: "window geometry — not modelled",
    showHorizontalScroll: "window geometry — not modelled",
    showSheetTabs: "window geometry — not modelled",
    showVerticalScroll: "window geometry — not modelled",
    tabRatio: "window geometry — not modelled",
    tabSelected: "view state — not modelled",
    zoomToFit: "view state — not modelled",
    activeCell: "view state — not modelled",

    // Provenance of the writing application.
    appName: "writer provenance — not modelled",
    lastEdited: "writer provenance — not modelled",
    lowestEdited: "writer provenance — not modelled",
    rupBuild: "writer provenance — not modelled",
    fileVersion: "writer provenance — not modelled",
    defaultThemeVersion: "writer provenance — not modelled",

    // Out of scope by design.
    filterPrivacy: "privacy flag, no data — not modelled",
    pivotButton: "pivot UI affordance — pivots are round-trip only",
    outlineLevelCol: "summary of the per-column outline levels hucre reads",
    outlineLevelRow: "summary of the per-row outline levels hucre reads",

    visibility: "window visibility — not modelled",
    shapeId:
      "the VML shape a comment or control is drawn as. hucre generates its own on write and does not need the file's on read",
    spans:
      "a hint at which columns a row uses. hucre derives that from the cells themselves, which is the authority — Excel treats a wrong `spans` as advisory too",

    // Genuinely worth attention — kept here with the reason, so the
    // report shows them as judged rather than unseen.
    quotePrefix:
      'measured, inert — marks a cell forced to text by a leading apostrophe. The value is already a string in the file, so `rows` is unaffected. Every occurrence in the corpus is `"0"`: openpyxl writes it explicitly false, Excel omits it. Nothing observed to carry',
    baseColWidth:
      "measured, inert — the base every column width is relative to. Deriving `defaultColWidth` from it needs the normal font's maximum digit width, which hucre cannot measure. Every occurrence in the corpus is `8`, the schema default, and Excel omits it entirely — so nothing real is lost today",
    indexedColors:
      "read since #546 — the palette a file overrides, applied to every colour that names an index. Indices 64 and 65 stay unresolved: they are the system foreground and background and have no ARGB",
    rgbColor: "read since #546 — an entry of the `indexedColors` palette above",
  }),
)

/**
 * The ODF half of the same ratchet.
 *
 * Keyed by the prefixed name, because that is what the grammar and the
 * documents both use — the local-name shortcut that reads `src/` is
 * wrong here, and reported `table:value-type` as missing by matching it
 * against `office:value-type`.
 */
const REVIEWED_ODF = new Map(
  Object.entries({
    // The calculation block. hucre has no formula engine, so how another
    // application iterates, matches case, or resolves a two-digit year
    // is not something it can act on or usefully carry.
    "table:calculation-settings": "calculation preferences — hucre has no formula engine",
    "table:iteration": "iterative calculation settings — no formula engine",
    "table:case-sensitive": "formula comparison rule — no formula engine",
    "table:automatic-find-labels": "formula label lookup — no formula engine",
    "table:use-regular-expressions": "formula matching rule — no formula engine",
    "table:use-wildcards": "formula matching rule — no formula engine",
    "table:maximum-difference": "iteration convergence bound — no formula engine",
    "table:null-year": "the century a two-digit year resolves into, for the formula parser",

    // Presentation details of a number format with no Excel spelling.
    "number:boolean-style":
      "a data style for booleans. Excel has no format code for one — it shows TRUE/FALSE — so there is nothing to map it to",
    "number:fill-character":
      "the character Excel's `*` repeats to pad a cell. `*` is not in hucre's format model at either end",

    // Worth attention, and open.
    "table:named-expressions":
      "workbook and sheet-local ranges preserve relative base cells. Formula names remain outside the model",
    "table:default-cell-style-name":
      "with readStyles enabled, cell styles take precedence over row and column defaults. Common and automatic cell styles are resolved. Parent chains remain outside the model",
  }),
)

// ── Report ───────────────────────────────────────────────────────────

// Keep word matches separate from exact literals and keys. Both are
// lexical signals, including matches in comments and unrelated modules.
const smlItems = []
const odfItems = []
function inventory(items, corpus) {
  if (!items.length) throw new Error("No recognized vocabulary in supplied schema")
  const count = (predicate) => items.filter(predicate).length
  const summary = {
    schemaItems: items.length,
    sourceMentions: count((i) => i.source !== "absent"),
    sourceExact: count((i) => i.source === "exact"),
    fixtureHits: count((i) => i.fixture),
    sourceAndFixture: count((i) => i.source !== "absent" && i.fixture),
    absentFromSource: count((i) => i.source === "absent"),
    absentFromFixtures: count((i) => !i.fixture),
    absentFromBoth: count((i) => i.source === "absent" && !i.fixture),
    fixtureOnly: count((i) => i.source === "absent" && i.fixture),
  }
  const examples = {}
  for (const item of items) {
    if (!item.fixture) continue
    const key = item.kind + ":" + item.name
    examples[key] = corpus.examples[key]
  }
  return { summary, items, examples }
}

function sourceMatch(name, local = name) {
  if (literals.exact.has(name) || literals.exact.has(local)) return "exact"
  if (literals.mentions(name) || (local !== name && literals.mentions(local))) return "word"
  return "absent"
}

function classify(source, fixture) {
  if (source === "exact") return fixture ? "both" : "code"
  if (!fixture) return "neither"
  return source === "word" ? "weak" : "gap"
}

const literals = sourceLiterals(srcDir)
const [corpus, odsCorpus] = JSON.parse(
  execFileSync("bun", [join(import.meta.dirname, "fixture-vocabulary.mjs"), fixturesDir], {
    encoding: "utf8",
    maxBuffer: 32 * 1024 * 1024,
  }),
).map(corpusNames)

const lines = []
lines.push("# Spec coverage")
lines.push("")
lines.push(
  "Generated by `scripts/spec-coverage.mjs`. **Not** a conformance result:",
  "a name found in `src/` proves the source knows the word, not that hucre",
  "reads it correctly. What it answers is the question testing cannot —",
  "*what has this library never heard of* — and, by crossing the schema",
  "with the fixture corpus, which of those actually turn up in real files.",
  "",
)
lines.push(
  `Corpus under \`${fixturesDir}\`: ${corpus.fileCount} OOXML workbooks ` +
    `(${corpus.elements.size} element names, ${corpus.attributes.size} attribute names) ` +
    `and ${odsCorpus.fileCount} ODF documents ` +
    `(${odsCorpus.elements.size} element names, ${odsCorpus.attributes.size} attribute names).`,
  "",
)

if (smlPath) {
  const types = parseSml(smlPath)
  const rows = []
  let totals = { both: 0, code: 0, gap: 0, weak: 0, neither: 0 }

  for (const type of types) {
    for (const [kind, names] of [
      ["element", type.elements],
      ["attribute", type.attributes],
    ]) {
      for (const name of names) {
        const bucket = kind === "element" ? corpus.elements : corpus.attributes
        const source = sourceMatch(name)
        const fixture = bucket.has(name)
        if (inventoryPath) smlItems.push({ type: type.name, kind, name, source, fixture })
        const verdict = classify(source, fixture)
        totals[verdict]++
        if (verdict === "gap" || verdict === "weak")
          rows.push({ type: type.name, kind, name, verdict })
      }
    }
  }

  lines.push("## SpreadsheetML (ECMA-376 Part 1)", "")
  lines.push(
    `${types.length} complex types. ` +
      `**${totals.gap}** names appear in the corpus and are *nowhere* in \`src/\`; ` +
      `${totals.weak} appear in the corpus and occur in \`src/\` only inside a longer ` +
      `string, which usually means a writer emits them in a template; ` +
      `${totals.both} the source switches on directly; ${totals.code} it knows but ` +
      `the corpus does not use; ${totals.neither} are in neither.`,
    "",
  )

  if (rows.length > 0) {
    const fresh = rows.filter((r) => !REVIEWED.has(r.name))
    const judged = rows.filter((r) => REVIEWED.has(r.name))
    const byName = (a, b) => a.type.localeCompare(b.type) || a.name.localeCompare(b.name)

    lines.push("### Not yet looked at", "")
    if (fresh.length === 0) {
      lines.push(
        "Nothing. Every name the corpus uses and the source does not switch on",
        "has been judged — see the table below. A new one appearing here is the",
        "signal this report exists for.",
        "",
      )
    } else {
      lines.push("| complex type | kind | name | in src at all? |", "| --- | --- | --- | --- |")
      for (const r of fresh.sort(byName)) {
        lines.push(
          `| \`${r.type}\` | ${r.kind} | \`${r.name}\` | ${r.verdict === "gap" ? "**no**" : "in a template"} |`,
        )
      }
      lines.push("")
    }

    lines.push("### Looked at, and left", "")
    lines.push("| name | kind | why |", "| --- | --- | --- |")
    const seen = new Set()
    for (const r of judged.sort(byName)) {
      if (seen.has(r.name)) continue
      seen.add(r.name)
      lines.push(`| \`${r.name}\` | ${r.kind} | ${REVIEWED.get(r.name)} |`)
    }
    lines.push("")
  } else {
    lines.push("Nothing in the corpus is unknown to the source.", "")
  }
}

if (odfPath) {
  const { elements, attributes } = parseOdf(odfPath)
  const missing = { element: [], attribute: [] }
  const inCorpusGap = { element: [], attribute: [] }
  let known = 0

  for (const [kind, names] of [
    ["element", elements],
    ["attribute", attributes],
  ]) {
    const bucket = kind === "element" ? odsCorpus.elements : odsCorpus.attributes
    for (const name of names) {
      const local = name.includes(":") ? name.split(":")[1] : name
      // Prefixed or bare: the ODS reader switches on the local name, the
      // writer emits the prefixed one.
      const exact = literals.exact.has(name) || literals.exact.has(local)
      if (inventoryPath)
        odfItems.push({ kind, name, source: sourceMatch(name, local), fixture: bucket.has(name) })
      if (exact) {
        known++
        continue
      }
      missing[kind].push(name)
      // The same three-way cross the OOXML half gets, now that there is
      // a LibreOffice document in the corpus to cross against. A name a
      // real document uses and the source has never heard of is a
      // different thing from one no document here contains.
      // Prefixed only. The local-name fallback above is right for the
      // *source*, which switches on local names, and wrong here: it
      // matched the schema's `table:value-type` against the corpus's
      // `office:value-type` and reported a name no document contains.
      if (bucket.has(name)) inCorpusGap[kind].push(name)
    }
  }

  lines.push("## OpenDocument (OASIS ODF 1.3)", "")
  lines.push(
    `${elements.length} elements and ${attributes.length} attributes in the ` +
      "spreadsheet-relevant namespaces. " +
      `${known} are named somewhere in \`src/\`; ` +
      `${missing.element.length + missing.attribute.length} are not.`,
    "",
    "",
  )

  const allOds = [...inCorpusGap.element, ...inCorpusGap.attribute]
  const freshOds = allOds.filter((n) => !REVIEWED_ODF.has(n))
  const judgedOds = allOds.filter((n) => REVIEWED_ODF.has(n))

  lines.push("### In an ODF document here, not yet looked at", "")
  if (freshOds.length === 0) {
    lines.push(
      `Nothing. The ${odsCorpus.fileCount} \`.ods\` files in the corpus — SheetJS's`,
      "and LibreOffice's — use no name that has not been judged. A new one",
      "appearing here is the signal this half of the report exists for.",
      "",
    )
  } else {
    lines.push("```")
    lines.push(...freshOds)
    lines.push("```", "")
  }

  if (judgedOds.length > 0) {
    lines.push("### In an ODF document here, looked at and left", "")
    lines.push("| name | why |", "| --- | --- |")
    for (const name of judgedOds.sort()) {
      lines.push(`| \`${name}\` | ${REVIEWED_ODF.get(name)} |`)
    }
    lines.push("")
  }
  lines.push("### Not named in the source", "")
  lines.push(
    "`table:`, `office:` and `number:` only — the spreadsheet's own",
    "vocabulary and its data styles. `style:`, `text:`, `draw:` and `fo:`",
    "are shared with the rest of ODF; most of a text document's grammar is",
    "reachable from a cell, and listing it would bury this in a thousand",
    "lines that are not about spreadsheets.",
    "",
  )
  for (const [kind, names] of Object.entries(missing)) {
    if (names.length === 0) continue
    lines.push(`<details><summary>${names.length} ${kind}s</summary>`, "")
    lines.push("```")
    lines.push(...names)
    lines.push("```", "</details>", "")
  }
}

if (inventoryPath) {
  const schemas = {}
  if (smlPath) schemas.sml = inventory(smlItems, corpus)
  if (odfPath) schemas.odf = inventory(odfItems, odsCorpus)
  const scope =
    "Vocabulary only. No test results or conformance checks. SpreadsheetML counts named element and attribute declarations in CT_ types, matching SpreadsheetML and unqualified fixture XML by local name across types. ODF counts distinct table:, office: and number: names per kind, normalizing fixture namespaces. Examples identify owners and parts, not XSD type assignments. Source mentions include exact quoted tokens or keys and weaker word matches, including ODF local names. Absence means no lexical match in the scanned inputs."
  writeFileSync(inventoryPath, JSON.stringify({ schemaVersion: 1, scope, schemas }, null, 2) + "\n")
}

writeFileSync(outPath, lines.join("\n"))
console.log(`wrote ${outPath} (${lines.length} lines)`)

// A clause here is a reference used in this repository. A test exercises
// one behavior related to it. Do not infer either the number of normative
// requirements or the correctness of the references from this inventory.
function testEvidence() {
  const ecma = "ECMA-376 Part 1"
  const odf = "ODF 1.3 Part 3"
  const inventory = [
    [
      ecma,
      "18.2.28",
      "real-files",
      "keeps the Excel privacy flag and default theme version after a cell edit",
    ],
    [
      ecma,
      "18.2.28",
      "roundtrip",
      "keeps literal workbook preferences while honoring date system edits",
    ],
    [ecma, "18.2.30", "real-files", "retains openpyxl window controls across an edit"],
    [
      ecma,
      "18.3.1.78",
      "real-files",
      "retains Excel pane selections and the implicit active cell after editing A1",
    ],
    [
      ecma,
      "18.3.1.66",
      "real-files",
      "retains Excel pane selections and the implicit active cell after editing A1",
    ],
    [
      odf,
      "19.619",
      "ods-column-default-style",
      "preserves a named column format and explicit cell style across a value edit",
    ],
    [
      odf,
      "19.473.3",
      "ods-column-default-style",
      "preserves a named column format and explicit cell style across a value edit",
    ],
    [
      odf,
      "19.730.13",
      "ods-column-default-style",
      "preserves a named column format and explicit cell style across a value edit",
    ],
    [odf, "19.619", "coverage-ods-branches", "applies ODS defaults in cell, row and column order"],
    [
      odf,
      "19.679.3",
      "coverage-ods-branches",
      "resolves column defaults within repeated cells and trims unstyled tails",
    ],
    [
      ecma,
      "18.3.1.81",
      "roundtrip-sheet-format",
      "keeps the base width and both outline levels across an unrelated cell edit",
      "derives outline levels from the edited rows and effective column ranges",
    ],
    [
      "ISO/IEC 29500-1 (1st ed.)",
      "14.4.2.3",
      "comments",
      "keeps VML comment boxes inside the worksheet without moving their target cells",
    ],
    [
      ecma,
      "18.8.45",
      "styles-xf-identity",
      "keeps a shared string identical across quoted and plain formats",
    ],
    [
      ecma,
      "18.4.9",
      "quick-fixes",
      "counts string references separately from unique entries in the shared table",
    ],
    [
      odf,
      "19.590",
      "ods-named-ranges",
      "preserves non-A1 bases for workbook and sheet-local relative ranges after an edit",
    ],
    [
      ecma,
      "18.3.1.66",
      "roundtrip-views",
      "retains each pane selection and the selected tab across unrelated edits",
    ],
    [
      ecma,
      "18.3.1.78",
      "roundtrip-views",
      "retains each pane selection and the selected tab across unrelated edits",
    ],
    [
      ecma,
      "18.3.1.87",
      "roundtrip-views",
      "retains each pane selection and the selected tab across unrelated edits",
    ],
    [
      ecma,
      "18.2.30",
      "roundtrip-views",
      "keeps the first window on tab zero and selections in their own views",
    ],
    [
      ecma,
      "18.3.1.87",
      "roundtrip-views",
      "keeps the first window on tab zero and selections in their own views",
    ],
    [ecma, "18.2.19", "real-files", "keeps the chart sheet as a tab, so the indices are Excel's"],
    [ecma, "18.2.20", "real-files", "keeps the chart sheet as a tab, so the indices are Excel's"],
    [
      ecma,
      "18.3.1.35",
      "xlsx-row-encoding",
      "serializes resolved rows before reading subsequent data, including auto widths",
    ],
    [
      ecma,
      "18.3.1.13",
      "xlsx-row-encoding",
      "writes collapsed columns and range styles consistently before row styles",
    ],
    [
      ecma,
      "18.3.1.96",
      "xlsx-stream-writer-office-formulas",
      "keeps non-numeric cached results typed",
    ],
    [
      ecma,
      "18.3.1.40",
      "xlsx-stream-cell-types",
      "types a formula with no cached result as a formula",
    ],
    [
      ecma,
      "18.3.1.53",
      "xlsx-stream-cell-types",
      "keeps pronunciation hints out of worksheet values",
    ],
    [ecma, "18.4.6", "xlsx-stream-cell-types", "keeps pronunciation hints out of worksheet values"],
    [
      ecma,
      "18.4.9",
      "shared-strings-stream",
      "reads SST entries split at every UTF-8 byte, including rich text and escapes",
    ],
    [
      ecma,
      "18.4.4",
      "shared-strings-stream",
      "reads SST entries split at every UTF-8 byte, including rich text and escapes",
    ],
    [odf, "9.1.5", "ods-parity", "writes covered-table-cell for cells covered by a merge"],
    [
      odf,
      "9.1.7",
      "ods-stream-parity",
      "reads print headers and nested row groups in order without annotation text",
    ],
    [
      odf,
      "9.1.8",
      "ods-stream-parity",
      "reads print headers and nested row groups in order without annotation text",
    ],
    [
      odf,
      "9.1.9",
      "ods-stream-parity",
      "reads print headers and nested row groups in order without annotation text",
    ],
    [
      odf,
      "9.4.11",
      "ods-named-ranges",
      "keeps identically named ranges local to each sheet even with a sheet filter",
    ],
    [
      odf,
      "9.4.12",
      "ods-named-ranges",
      "writes local named ranges after their table rows and before the table closes",
    ],
    [
      odf,
      "19.597.8",
      "ods-named-ranges",
      "anchors a relative local range at A1 on its owning sheet",
    ],
    [odf, "19.371", "ods", "writes boolean cells with office:boolean-value attribute"],
    [odf, "19.374", "ods", "writes date cells with office:date-value attribute in ISO 8601 format"],
    [
      odf,
      "19.383",
      "ods-stream-parity",
      "preserves attribute-only strings and durations in repeated cells",
    ],
    [
      odf,
      "19.386",
      "ods-stream-parity",
      "preserves attribute-only strings and durations in repeated cells",
    ],
    [odf, "19.388", "ods", "writes numeric cells correctly"],
    [odf, "19.389", "ods", "round-trips all cell types in one row"],
    [odf, "19.646", "ods-parity", "writes table:formula attribute with of:= prefix"],
    [odf, "19.679.3", "coverage-ods-branches", "expands table:number-columns-repeated in place"],
    [
      odf,
      "19.679.4",
      "ods-spec-fixes",
      "reader correctly counts columns despite table:number-columns-repeated on table-column",
    ],
    [
      odf,
      "19.680",
      "ods-parity",
      "writes number-columns-spanned and number-rows-spanned attributes",
    ],
    [
      odf,
      "19.682",
      "ods-parity",
      "writes number-columns-spanned and number-rows-spanned attributes",
    ],
    [
      odf,
      "19.681",
      "coverage-ods-branches",
      "records the merge at each repeated row's own position",
    ],
    [ecma, "18.2.27", "writer-spec-compliance", "emits workbookProtection before bookViews"],
    [ecma, "18.3.1.4", "xlsx-empty-cell-no-style", "is read as the same cell as one with s=0"],
    [ecma, "18.3.1.32", "roundtrip-validation-without-type", "is read as type none"],
    [ecma, "18.3.1.73", "row-style", "writes s and customFormat on <row>, beside the height"],
    [
      ecma,
      "18.3.1.99",
      "writer-spec-compliance",
      "emits picture before tableParts, with sparkline extLst strictly last",
    ],
    [
      ecma,
      "18.4.8",
      "rich-text-shared-strings",
      "reads the rich text back from the shared string table",
    ],
    [ecma, "18.8.27", "indexed-color-palette", "is the 64 entries §18.8.27 defines"],
    [
      ecma,
      "18.8.30",
      "styles-parser",
      "must let a redefined built-in id override the date-id table",
    ],
    [ecma, "18.18.11", "iso-date-cells", "a plain ISO date", "honours a zone the cell does name"],
    [
      ecma,
      "21.2.2.22",
      "coverage-chart-series",
      "walks <c:bubbleSize><c:numRef><c:f> to the formula text",
    ],
    [
      ecma,
      "21.2.2.52",
      "coverage-chart-series",
      "requires a well-formed <c:idx> selector on every point",
    ],
    [
      ecma,
      "21.2.2.55",
      "coverage-chart-series",
      "requires all three ST_Err* selectors before admitting the block",
    ],
    [
      ecma,
      "21.2.2.211",
      "coverage-chart-series",
      "requires a recognized ST_TrendlineType before admitting the block",
    ],
    [
      ecma,
      "21.2.3.42",
      "coverage-chart-series",
      "reads every ST_Shape token Excel's 3-D bar UI exposes",
    ],
    [
      "MS-XLSX",
      "2.2.2",
      "formula-future-prefix",
      "prefixes dotted names and the dynamic-array family",
    ],
    ["MS-XLSB", "2.5.10", "xlsb-short-records", "a styled cell, which uses the full record form"],
    [
      "MS-XLS",
      "2.4.265",
      "coverage-binary-formats",
      "decodes every SST string flavour, including one split across CONTINUE",
    ],
    [
      "ODF 1.3 Part 2",
      "3.3",
      "ods",
      "writes mimetype as the first entry and uncompressed",
      "writes mimetype entry with no extra field in local file header",
    ],
    ["XML 1.0", "2.3", "xml-names", "round-trips a non-ASCII name through the reader"],
    ["XML 1.0", "2.11", "xml-eol-normalization", "CRLF becomes LF", "a lone CR becomes LF"],
  ]
  const path = (name) => `test/${name}.test.ts`
  if (args.has("list-tests")) {
    if (process.argv.length !== 3) throw new Error("Use --list-tests on its own")
    for (const file of new Set(inventory.map(([, , name]) => path(name)))) console.log(file)
    return
  }
  const output = args.get("evidence")
  const results = args.get("vitest")
  if (
    !output ||
    output.startsWith("--") ||
    (args.has("vitest") && !results) ||
    args.size !== (results ? 2 : 1) ||
    process.argv.length !== 2 + args.size * 2
  ) {
    throw new Error(
      "usage: node scripts/spec-coverage.mjs --evidence evidence.json [--vitest vitest.json]",
    )
  }
  const report = results ? JSON.parse(readFileSync(results, "utf8")) : undefined
  // Several files can exercise the same clause. Each must pass, but
  // the clause contributes only once to the denominator.
  const groups = new Map()
  for (const [standard, clause, name, ...titles] of inventory) {
    const file = path(name)
    const source = readFileSync(file, "utf8").split("\n")
    const citations = source.flatMap((line, i) =>
      [...line.matchAll(/§([\d.]*\d)/g)].some((m) => m[1] === clause) ? [i + 1] : [],
    )
    if (!citations.length) throw new Error(`Missing §${clause} reference in ${file}`)
    const suites =
      report?.testResults.filter((suite) => resolve(suite.name) === resolve(file)) ?? []
    const tests = titles.map((title) => {
      const lines = source.flatMap((line, i) =>
        line.trimStart().startsWith(`it(${JSON.stringify(title)},`) ? [i + 1] : [],
      )
      if (lines.length !== 1) throw new Error(`Expected one test named "${title}" in ${file}`)
      const matches = suites.flatMap((suite) =>
        suite.assertionResults.filter((t) => t.title === title),
      )
      // Ambiguous matches, skipped tests and missing results give no pass evidence.
      const status = matches.some((t) => t.status === "failed")
        ? "failed"
        : matches.length === 1 && matches[0].status === "passed"
          ? "passed"
          : "unverified"
      return { file, title, line: lines[0], status }
    })
    const key = standard + "/" + clause
    if (!groups.has(key)) groups.set(key, { standard, clause, citations: [], tests: [] })
    const group = groups.get(key)
    group.citations.push({ file, lines: citations })
    for (const test of tests) {
      if (group.tests.some((t) => t.file === file && t.title === test.title))
        throw new Error("Duplicate mapping for " + key + " in " + file)
      group.tests.push(test)
    }
  }
  const clauses = [...groups.values()].map(({ standard, clause, citations, tests }) => {
    const status = tests.some((t) => t.status === "failed")
      ? "failed"
      : tests.every((t) => t.status === "passed")
        ? "passed"
        : "unverified"
    return { standard, clause, citations, tests, status }
  })
  function summarize(rows) {
    const tests = rows.flatMap((row) => row.tests)
    const count = (list, status) => list.filter((item) => item.status === status).length
    return {
      clauses: rows.length,
      mappings: tests.length,
      distinctTests: new Set(tests.map((t) => t.file + "#" + t.title)).size,
      passed: count(tests, "passed"),
      failed: count(tests, "failed"),
      unverified: count(tests, "unverified"),
      passedClauses: count(rows, "passed"),
      failedClauses: count(rows, "failed"),
      unverifiedClauses: count(rows, "unverified"),
    }
  }
  const summary = summarize(clauses)
  const standards = new Set(clauses.map((row) => row.standard))
  const byStandard = Object.fromEntries(
    [...standards].map((s) => [s, summarize(clauses.filter((row) => row.standard === s))]),
  )
  const scope =
    "Selected clause citations in repository tests. A passed clause means all mapped tests passed in the supplied Vitest report. Full standards coverage and conformance are unmeasured."
  const runSuccess = results ? report?.success === true : null
  writeFileSync(
    output,
    JSON.stringify({ schemaVersion: 2, scope, runSuccess, summary, byStandard, clauses }, null, 2) +
      "\n",
  )
  if (results && (summary.failed || summary.unverified || !runSuccess)) process.exitCode = 1
}
