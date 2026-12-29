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
// With .NET 8, validate and edit the fixtures using Microsoft Open XML SDK.
//   node scripts/excel.mjs --openxml

import { deepStrictEqual, strictEqual } from "node:assert"
import { spawnSync } from "node:child_process"
import { cpSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs"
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

const work = mkdtempSync(join(tmpdir(), "hucre-excel-"))
try {
  const files = await fixtures()
  for (const [id, bytes] of Object.entries(files)) {
    const input = join(work, id + ".xlsx")
    writeFileSync(input, bytes)
    await verify(input, 3, id)
  }
  if (selfTest) {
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
