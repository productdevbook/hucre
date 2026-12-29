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
    `${((100 * s.passedClauses) / s.clauses).toFixed(1)}% of selected clauses passed. ${s.clauses - s.passedClauses} remain unconfirmed in this selection. The number of unmapped requirements is unknown.`,
  )
} else lines.push("Clause evidence unavailable.")
const complete = checks.every((c) => c.result === "success")
const report = {
  schemaVersion: 1,
  commit: process.env.GITHUB_SHA,
  checks,
  allJobsPassed: complete,
  visualReview: "unverified",
  selectedClauses: evidence?.summary ?? null,
  fullConformance: null,
}
writeFileSync(join(dir, "compatibility.json"), JSON.stringify(report, null, 2) + "\n")
writeFileSync(join(dir, "compatibility.md"), lines.join("\n") + "\n")
console.log(lines.join("\n"))
if (
  !evidence?.runSuccess ||
  !evidence.summary.clauses ||
  evidence.summary.passedClauses !== evidence.summary.clauses ||
  checks.some((c) => c.result !== "success" && !(c.id === "excel" && c.result === "skipped"))
)
  process.exitCode = 1
