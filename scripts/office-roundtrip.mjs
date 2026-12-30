// After bun run build, run either check from a local checkout.
// SOFFICE=/path/to/soffice node scripts/office-roundtrip.mjs calc
// X2T=/path/to/x2t node scripts/office-roundtrip.mjs onlyoffice
//
// Reopen workbooks before and after a hucre edit. Calc recalculates
// uncached formulas. ONLYOFFICE's converter checks cache preservation
// via its binary format. Chart checks cover the model, not rendering.
import { deepStrictEqual, ok, strictEqual } from "node:assert"
import { execFileSync } from "node:child_process"
import { mkdtempSync, writeFileSync, readFileSync, rmSync, mkdirSync } from "node:fs"
import { tmpdir } from "node:os"
import { join } from "node:path"
import { pathToFileURL } from "node:url"
import { openXlsx, saveXlsx, writeXlsx, streamXlsxRows } from "../dist/index.mjs"
import { ZipReader, ZipWriter } from "../dist/zip/index.mjs"

const engine = process.argv[2]
if (engine !== "calc" && engine !== "onlyoffice") {
  throw new Error("Usage: node scripts/office-roundtrip.mjs <calc|onlyoffice>")
}
const recalculate = engine === "calc"
const initialCache = recalculate ? null : 37.5
const editedCache = recalculate ? null : 62.5
const work = mkdtempSync(join(tmpdir(), "hucre-office-roundtrip-"))

async function fixture() {
  const rows = [
    ["Product", "Price", "Count", "Total", "Margin"],
    ["İzmir & <A>", 12.5, 3, initialCache, 2.5],
    ["東京", 7, 1, 7, 1.5],
  ]
  const cells = new Map([
    ["0,0", { value: "Product", style: { font: { bold: true } } }],
    ["1,1", { value: 12.5, style: { numFmt: "0.00" } }],
    ["1,3", { formula: "B2*C2", formulaResult: initialCache }],
  ])
  const charts = [
    {
      type: "column",
      title: "Sales",
      series: [{ name: "Total", values: "D2:D3", categories: "A2:A3" }],
      anchor: { from: { row: 4, col: 0 }, to: { row: 14, col: 6 } },
    },
    {
      type: "scatter",
      title: "Price and margin",
      series: [{ name: "Units", categories: "B2:B3", values: "E2:E3", color: "2563EB" }],
      anchor: { from: { row: 15, col: 0 }, to: { row: 25, col: 6 } },
    },
  ]
  const bytes = await writeXlsx({ sheets: [{ name: "Data", rows, cells, charts }] })
  // Bubble charts can be read and preserved, but writeXlsx cannot create
  // one. Use the scatter chart's numeric axes and add a size range in
  // this fixture only. Every subsequent save goes through the real engines.
  const source = new ZipReader(bytes)
  const output = new ZipWriter()
  for (const path of source.entries()) {
    const part = await source.extract(path)
    if (path === "xl/charts/chart2.xml") {
      const xml = new TextDecoder()
        .decode(part)
        .replaceAll("c:scatterChart", "c:bubbleChart")
        .replace(/<c:scatterStyle[^>]*\/>/, "")
        .replace(
          "</c:yVal>",
          "</c:yVal><c:bubbleSize><c:numRef><c:f>Data!C2:C3</c:f></c:numRef></c:bubbleSize>",
        )
      output.add(path, new TextEncoder().encode(xml))
    } else output.add(path, part)
  }
  return output.build()
}

function resave(bytes, id) {
  const input = join(work, id + ".xlsx")
  const out = join(work, id)
  mkdirSync(out)
  writeFileSync(input, bytes)
  const output = join(out, id + ".xlsx")
  const options = { stdio: "inherit", timeout: 60000 }
  if (engine === "onlyoffice") {
    const converter = process.env.X2T ?? "x2t"
    const binary = join(out, "Editor.bin")
    execFileSync(converter, [input, binary], options)
    execFileSync(converter, [binary, output], options)
  } else {
    execFileSync(
      process.env.SOFFICE ?? "soffice",
      [
        `-env:UserInstallation=${pathToFileURL(join(work, "profile")).href}`,
        "--headless",
        "--norestore",
        "--convert-to",
        "xlsx",
        "--outdir",
        out,
        input,
      ],
      options,
    )
  }
  return readFileSync(output)
}

async function verify(bytes, count, result) {
  const book = await openXlsx(bytes, { readStyles: true })
  const sheet = book.sheets[0]
  const expected = [
    ["Product", "Price", "Count", "Total", "Margin"],
    ["İzmir & <A>", 12.5, count, result, 2.5],
    ["東京", 7, 1, 7, 1.5],
  ]
  strictEqual(book.sheets.length, 1)
  strictEqual(sheet.name, "Data")
  deepStrictEqual(sheet.rows, expected)
  deepStrictEqual(await Array.fromAsync(streamXlsxRows(bytes), (row) => row.values), expected)
  strictEqual(sheet.cells.get("0,0").style.font.bold, true)
  strictEqual(sheet.cells.get("1,1").style.numFmt, "0.00")
  strictEqual(sheet.cells.get("1,3").formula, "B2*C2")
  strictEqual(sheet.cells.get("1,3").formulaResult, result)
  strictEqual(sheet.charts.length, 2)
  const chart = sheet.charts.find((item) => item.title === "Sales")
  ok(chart, "Missing Sales chart")
  deepStrictEqual(chart.kinds, ["bar"])
  strictEqual(chart.series.length, 1)
  const series = chart.series[0]
  strictEqual(series.name, "Total")
  strictEqual(series.valuesRef.replaceAll("$", ""), "Data!D2:D3")
  strictEqual(series.categoriesRef.replaceAll("$", ""), "Data!A2:A3")
  // Price and margin are numeric X/Y values. The Count edit changes
  // the first bubble's size from 3 to 5 while the second stays at 1.
  const bubble = sheet.charts.find((item) => item.title === "Price and margin")
  ok(bubble, "Missing Price and margin chart")
  deepStrictEqual(bubble.kinds, ["bubble"])
  strictEqual(bubble.series.length, 1)
  const points = bubble.series[0]
  strictEqual(points.name, "Units")
  strictEqual(points.color, "2563EB")
  strictEqual(points.categoriesRef.replaceAll("$", ""), "Data!B2:B3")
  strictEqual(points.valuesRef.replaceAll("$", ""), "Data!E2:E3")
  strictEqual(points.bubbleSizeRef.replaceAll("$", ""), "Data!C2:C3")
  console.log(
    "Verified values, formatting, formula, column and bubble charts. Quantity",
    count,
    "cached total",
    result,
  )
  return book
}

try {
  const original = await fixture()
  await verify(original, 3, initialCache)
  const book = await verify(resave(original, "initial"), 3, 37.5)
  const sheet = book.sheets[0]
  sheet.rows[1][2] = 5
  // Remove the old cache before saving. Only Calc can provide the new
  // result on reopen, so a stale cache cannot masquerade as recalculation.
  sheet.rows[1][3] = editedCache
  const formula = sheet.cells.get("1,3")
  formula.value = editedCache
  formula.formulaResult = editedCache
  const edited = await saveXlsx(book)
  await verify(edited, 5, editedCache)
  await verify(resave(edited, "edited"), 5, 62.5)
} finally {
  rmSync(work, { recursive: true, force: true })
}
