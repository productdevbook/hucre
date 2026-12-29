// Local Microsoft Excel interoperability check for all three XLSX writers.
//
// Run in a Windows checkout with desktop Excel and VBScript installed.
//   bun run build
//   node scripts/excel.mjs
//
// A separate Excel instance opens each generated file normally, checks the
// cells, edits an input, calculates, saves a copy, then reopens it. Node
// checks both the originals and the Excel copies. No files are published.
// This checks data and formatting, not the appearance of the Excel UI.
//
// To check fixture generation and both readers without Excel on any OS:
//   node scripts/excel.mjs --self-test
// To retain the four verified inputs and a manual checklist in a new directory:
//   node scripts/excel.mjs --self-test --export-dir excel-fixtures
// With .NET 8, validate and edit the fixtures using Microsoft Open XML SDK.
//   node scripts/excel.mjs --openxml

import { deepStrictEqual, strictEqual } from "node:assert"
import { spawnSync } from "node:child_process"
import { cpSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs"
import { tmpdir } from "node:os"
import { join } from "node:path"
import { fileURLToPath } from "node:url"
import {
  openXlsx,
  saveXlsx,
  readXlsx,
  streamXlsxRows,
  writeXlsx,
  writeXlsxStream,
  XlsxStreamWriter,
} from "../dist/index.mjs"

const selfTest = process.argv[2] === "--self-test"
const sdk = process.argv[2] === "--openxml"
const args = process.argv.slice(2)
const exporting = args.some((arg) => arg === "--export-dir" || arg.startsWith("--export-dir="))
if (
  exporting &&
  (!selfTest ||
    args.length !== 3 ||
    args[1] !== "--export-dir" ||
    !args[2] ||
    args[2].startsWith("-"))
) {
  throw new Error("Usage: node scripts/excel.mjs --self-test --export-dir PATH")
}
if (!selfTest && !sdk && process.platform !== "win32") {
  throw new Error("Native Excel checks require Windows. Use --self-test to check fixtures only.")
}

const name = "Totals"
const label = { value: "Price & <Tax>", style: { font: { bold: true } } }
const price = { value: 12.5, style: { numFmt: "0.00" } }
const total = { formula: "B1*C1", value: 37.5 }

// Excel's OOXML escape syntax must survive as literal formula output.
const literal = { formula: '"_"&"x0041_"', value: "_x0041_" }

async function fixtures() {
  const row = [label, price, 3, total, literal]
  const cells = new Map([
    ["0,0", label],
    ["0,1", price],
    ["0,3", { ...total, formulaResult: total.value }],
    ["0,4", { ...literal, formulaResult: literal.value }],
  ])
  const rows = [[label.value, price.value, 3, total.value, literal.value]]
  const writer = new XlsxStreamWriter({ name })
  writer.addRow(row)
  const charts = [
    {
      type: "column",
      title: "Total",
      series: [{ name: "Total", values: "D1:D1", categories: "A1:A1" }],
      anchor: { from: { row: 3, col: 0 }, to: { row: 12, col: 5 } },
    },
  ]
  const batch = await writeXlsx({ sheets: [{ name, rows, cells, charts }] })
  const edited = await openXlsx(batch, { readStyles: true })
  edited.sheets[0].rows[0][0] = "Edited & <Tax>"
  edited.sheets[0].cells.get("0,0").value = "Edited & <Tax>"
  return {
    batch,
    edited: await saveXlsx(edited),
    stream: new Uint8Array(await new Response(writeXlsxStream([row], { name })).arrayBuffer()),
    incremental: await writer.finish(),
  }
}

async function verify(path, quantity, id) {
  const bytes = readFileSync(path)
  const expected = [
    [
      id === "edited" ? "Edited & <Tax>" : label.value,
      12.5,
      quantity,
      12.5 * quantity,
      literal.value,
    ],
  ]
  const { sheets } = await readXlsx(bytes, { readStyles: true })
  strictEqual(sheets.length, 1)
  const sheet = sheets[0]
  strictEqual(sheet.name, name)
  if (id === "batch" || id === "edited") {
    strictEqual(sheet.charts.length, 1)
    strictEqual(sheet.charts[0].title, "Total")
  }
  deepStrictEqual(sheet.rows, expected)
  strictEqual(sheet.cells.get("0,0").style.font.bold, true)
  strictEqual(sheet.cells.get("0,1").style.numFmt, "0.00")
  strictEqual(sheet.cells.get("0,3").formula, "B1*C1")
  strictEqual(sheet.cells.get("0,3").formulaResult, 12.5 * quantity)
  strictEqual(sheet.cells.get("0,4").formulaResult, literal.value)
  deepStrictEqual(await Array.fromAsync(streamXlsxRows(bytes), (row) => row.values), expected)
  console.log("  verified", path)
}

function exportFixtures(destination, files) {
  // A fresh directory keeps other files out of the CI artifact. Only
  // the original bytes verified above are eligible for export.
  mkdirSync(destination)
  for (const [id, bytes] of Object.entries(files)) {
    writeFileSync(join(destination, id + ".xlsx"), bytes, { flag: "wx" })
  }
  writeFileSync(
    join(destination, "CHECKLIST.md"),
    `# Excel desktop checklist

Use a separate copy of each file for edits. Record the Excel version, operating system and filename for each issue.

| File | A1 (bold) | B1 | C1 | D1 | E1 | Chart |
| --- | --- | --- | --- | --- | --- | --- |
| batch.xlsx | \`Price & <Tax>\` | 12.50 | 3 | 37.5 | \`_x0041_\` | Total |
| edited.xlsx | \`Edited & <Tax>\` | 12.50 | 3 | 37.5 | \`_x0041_\` | Total |
| stream.xlsx | \`Price & <Tax>\` | 12.50 | 3 | 37.5 | \`_x0041_\` | None |
| incremental.xlsx | \`Price & <Tax>\` | 12.50 | 3 | 37.5 | \`_x0041_\` | None |

- [ ] Open each workbook normally. Record any repair or unreadable-content warning and keep the repair log if offered.
- [ ] Check the single sheet \`Totals\` against the table. B1 displays two decimal places. Decimal separators follow your locale. D1 contains \`=B1*C1\`. E1 displays the literal text \`_x0041_\`.
- [ ] In batch.xlsx and edited.xlsx, check that the chart titled Total renders one column for the A1 label with value 37.5.
- [ ] Change C1 to 5 in each workbook and recalculate. D1 and each applicable chart should update to 62.5.
- [ ] Save each edited copy as XLSX, close it and reopen it. Check again for repair warnings. Verify C1 is 5, D1 retains its formula and result 62.5, and the labels, formatting and charts remain intact.
`,
    { flag: "wx" },
  )
  console.log("Exported verified workbooks and CHECKLIST.md to", destination)
}

const work = mkdtempSync(join(tmpdir(), "hucre-excel-"))
try {
  const files = await fixtures()
  for (const [id, bytes] of Object.entries(files)) {
    const input = join(work, id + ".xlsx")
    writeFileSync(input, bytes)
    await verify(input, 3, id)
  }
  if (selfTest) {
    if (exporting) exportFixtures(args[2], files)
    console.log("Fixture checks passed. Microsoft Excel was not run.")
  } else if (sdk) {
    const project = join(work, "openxml")
    cpSync(new URL("./fixtures/openxml/", import.meta.url), project, { recursive: true })
    const inputs = Object.keys(files).map((id) => join(work, id + ".xlsx"))
    const result = spawnSync("dotnet", ["run", "--project", project, "--", ...inputs], {
      stdio: "inherit",
    })
    if (result.error) throw result.error
    if (result.status !== 0) throw new Error("Open XML SDK validation failed")
    for (const id of Object.keys(files)) await verify(join(work, id + ".sdk.xlsx"), 5, id)
    console.log("Open XML SDK checks passed. Microsoft Excel was not run.")
  } else {
    const script = fileURLToPath(new URL("./fixtures/check-excel.vbs", import.meta.url))
    const result = spawnSync("cscript.exe", ["//Nologo", script, work, ...Object.keys(files)], {
      stdio: "inherit",
    })
    if (result.error) throw result.error
    if (result.status !== 0) throw new Error("Excel validation failed")
    for (const id of Object.keys(files)) await verify(join(work, id + "-excel.xlsx"), 5, id)
    console.log("All Excel round trips passed.")
  }
} finally {
  rmSync(work, { recursive: true, force: true, maxRetries: 5 })
}
