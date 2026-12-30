// Collect only results for this CI run. A skipped desktop job stays visible.
import { readFileSync, writeFileSync, existsSync } from "node:fs"
import { join } from "node:path"

const dir = process.argv[2] ?? "evidence"
const jobs = JSON.parse(process.env.CHECK_RESULTS ?? "{}")
const path = join(dir, "clauses.json")
const evidence = existsSync(path) ? JSON.parse(readFileSync(path, "utf8")) : undefined
const checks = [
  ["xlsx_schema", "OOXML", "Transitional SpreadsheetML, DrawingML and OPC parts"],
  ["ods_schema", "ODF 1.3", "Document parts and manifest, excluding ID/IDREF checks"],
  ["openxml", "Microsoft Open XML SDK", "Office 2019 validation, edit and reopen"],
  ["libreoffice", "LibreOffice Calc", "Conversion, edits, calculation and chart data"],
  ["onlyoffice", "ONLYOFFICE x2t", "Conversion, edits, cache and chart data"],
  ["gnumeric", "Gnumeric ssconvert", "XLSX and ODS import, recalculation and CSV export"],
  ["excel", "Microsoft Excel desktop", "Windows open, edit, recalculate and reopen"],
].map(([id, name, scope]) => ({ id, name, scope, result: jobs[id]?.result ?? "unverified" }))

const lines = [
  "## Spreadsheet compatibility",
  "",
  "| Check | Result | Scope |",
  "| --- | --- | --- |",
  ...checks.map((c) => `| ${c.name} | ${c.result} | ${c.scope} |`),
  "",
  "Visual layout and repair dialogs require desktop review. A failed job may indicate a setup error. Inspect its log before attributing a defect to a file.",
  "",
]
if (evidence) {
  lines.push(
    "### Selected standard clauses",
    "",
    evidence.scope,
    "",
    "| Standard | Passed / selected | Failed | Unverified |",
    "| --- | ---: | ---: | ---: |",
  )
  for (const [name, row] of Object.entries({ ...evidence.byStandard, Total: evidence.summary })) {
    lines.push(
      `| ${name} | ${row.passedClauses} / ${row.clauses} | ${row.failedClauses} | ${row.unverifiedClauses} |`,
    )
  }
  const s = evidence.summary
  lines.push(
    "",
    `${s.distinctTests} distinct tests provide ${s.mappings} mappings. A single test may exercise multiple clauses.`,
    `${((100 * s.passedClauses) / s.clauses).toFixed(1)}% of selected clauses passed. ${s.clauses - s.passedClauses} remain unconfirmed in this selection. The number of unmapped requirements is unknown.`,
  )
} else lines.push("Clause evidence unavailable.")
const inventories = {}
const parts = {}
const packages = load("xlsx-links.json")
let schemasVerified = true
function load(file) {
  const full = join(dir, file)
  return existsSync(full) ? JSON.parse(readFileSync(full, "utf8")) : undefined
}
lines.push(
  "",
  "### Generated workbooks",
  "",
  "| Format | Valid parts | Invalid or unreadable | Outside check |",
  "| --- | ---: | ---: | ---: |",
)
for (const fmt of ["xlsx", "ods"]) {
  const results = load(fmt + "-parts.json")
  if (!results?.length) {
    schemasVerified = false
    lines.push(`| ${fmt} | unavailable | — | — |`)
    continue
  }
  const valid = results.filter((r) => r.status === "valid").length
  const skipped = results.filter((r) => r.status === "skipped").length
  const failed = results.length - valid - skipped
  parts[fmt] = { valid, skipped, failed }
  if (!valid || failed || (fmt === "ods" && skipped)) schemasVerified = false
  if (fmt === "xlsx") {
    const labels = new Set(results.map((r) => r.label))
    const verified = new Set()
    for (const row of packages ?? []) {
      if (
        !labels.has(row.label) ||
        verified.has(row.label) ||
        ![row.internal, row.external, row.notes].every((n) => Number.isSafeInteger(n) && n >= 0) ||
        !row.internal
      )
        schemasVerified = false
      verified.add(row.label)
    }
    if (verified.size !== labels.size) schemasVerified = false
    // Only the legacy VML note drawings have no loadable XSD. Their
    // coordinates and target cells must still pass the package check.
    for (const result of results)
      if (
        result.status === "skipped" &&
        (!/^xl\/drawings\/vmlDrawing\d+\.vml$/.test(result.part) ||
          !packages?.some((p) => p.label === result.label && p.notes > 0))
      )
        schemasVerified = false
  }
  lines.push(`| ${fmt} | ${valid} | ${failed} | ${skipped} |`)
}
lines.push(
  "",
  packages?.length
    ? `Checked internal targets in ${packages.length} XLSX packages. The number of note anchors matched to comment cells was ${packages.reduce((n, p) => n + p.notes, 0)}. VML is excluded from XSD totals. External links were not opened.`
    : "Package link checks unavailable.",
  "",
  "### Schema vocabulary",
  "",
  "These counts compare names. Review the fixture-only entries first. A name match cannot establish feature support.",
  "",
  "| Vocabulary | Items | Mentioned in source | Absent from source | Fixture only | Distinct names to review |",
  "| --- | ---: | ---: | ---: | ---: | ---: |",
)
for (const key of ["sml", "odf"]) {
  const inventory = load(key + ".json")?.schemas?.[key]
  const counts = inventory?.summary
  if (!counts?.schemaItems || counts.schemaItems !== inventory.items.length) {
    schemasVerified = false
    lines.push(`| ${key} | unavailable | — | — | — | — |`)
    continue
  }
  const gaps = inventory.items.filter((i) => i.fixture && i.source === "absent")
  const review = new Map()
  for (const { kind, name, type } of gaps) {
    const id = kind + ":" + name
    if (!review.has(id)) {
      const examples = inventory.examples?.[id]
      if (!Array.isArray(examples) || !examples.length) schemasVerified = false
      review.set(id, { kind, name, declaringTypes: [], examples })
    }
    if (type) review.get(id).declaringTypes.push(type)
  }
  if (gaps.length !== counts.fixtureOnly) schemasVerified = false
  inventories[key] = { ...counts, reviewNames: review.size }
  const percent = ((100 * counts.sourceMentions) / counts.schemaItems).toFixed(1)
  lines.push(
    `| ${key} | ${counts.schemaItems} | ${counts.sourceMentions} (${percent}%) | ${counts.absentFromSource} | ${counts.fixtureOnly} | ${review.size} |`,
  )
  writeFileSync(
    join(dir, key + "-review.json"),
    JSON.stringify([...review.values()], null, 2) + "\n",
  )
}
const verified = Boolean(
  evidence?.runSuccess &&
  evidence.summary.clauses &&
  evidence.summary.passedClauses === evidence.summary.clauses &&
  schemasVerified,
)
const complete = verified && checks.every((c) => c.result === "success")
const report = {
  schemaVersion: 1,
  commit: process.env.GITHUB_SHA,
  checks,
  parts,
  packages,
  inventories,
  allJobsPassed: complete,
  visualReview: "unverified",
  selectedClauses: evidence?.summary ?? null,
  fullConformance: null,
}
writeFileSync(join(dir, "compatibility.json"), JSON.stringify(report, null, 2) + "\n")
writeFileSync(join(dir, "compatibility.md"), lines.join("\n") + "\n")
console.log(lines.join("\n"))
if (
  !verified ||
  checks.some((c) => c.result !== "success" && !(c.id === "excel" && c.result === "skipped"))
)
  process.exitCode = 1
