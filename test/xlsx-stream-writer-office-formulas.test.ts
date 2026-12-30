import { describe, expect, it } from "vitest"
import { ZipReader } from "../src/zip/reader"
import { readXlsx } from "../src/xlsx/reader"
import { streamXlsxRows } from "../src/xlsx/stream-reader"
import { writeXlsx } from "../src/xlsx/writer"
import { writeXlsxStream, XlsxStreamWriter } from "../src/xlsx/stream-writer"

// The Excel self-test opens the incremental writer's files, but previously
// exercised only a numeric cached result. Excel, Calc and ONLYOFFICE use the
// cell type alongside <v> for formula results, so a string, boolean or error
// cache is a separate interoperability contract from a number.
describe("XlsxStreamWriter formula caches are office-compatible", () => {
  it("keeps non-numeric cached results typed", async () => {
    const writer = new XlsxStreamWriter({ name: "Data" })
    writer.addRow([
      { value: "cached text", formula: '"cached text"' },
      { value: true, formula: "1=1" },
      { value: "#DIV/0!", formula: "1/0", formulaResultType: "error" },
    ])

    const bytes = await writer.finish()
    const sheetXml = new TextDecoder().decode(
      await new ZipReader(bytes).extract("xl/worksheets/sheet1.xml"),
    )
    // ECMA-376 Part 1 §18.3.1.96 stores the last calculated result in
    // <v>. The cell type (§18.18.11) distinguishes str, b and e.
    expect(sheetXml).toContain('<c r="A1" t="str">')
    expect(sheetXml).toContain('<c r="B1" t="b">')
    expect(sheetXml).toContain('<c r="C1" t="e">')

    const workbook = await readXlsx(bytes, { readStyles: true })
    const cells = workbook.sheets[0]!.cells!

    expect(workbook.sheets[0]!.rows).toEqual([["cached text", true, "#DIV/0!"]])
    expect(cells.get("0,0")).toMatchObject({
      formula: '"cached text"',
      formulaResult: "cached text",
    })
    expect(cells.get("0,1")).toMatchObject({ formula: "1=1", formulaResult: true })
    expect(cells.get("0,2")).toMatchObject({
      formula: "1/0",
      formulaResult: "#DIV/0!",
      formulaResultType: "error",
    })
  })
})

it("keeps literal OOXML escapes distinct from control characters in formula caches", async () => {
  const name = "Data"
  const value = " _x0041_ & <_x000A_>\r\u0001 "
  const formula = '" _"&"x0041_ & <_"&"x000A_>"&CHAR(13)&CHAR(1)&" "'
  const row = [{ formula, value }]
  const cells = new Map([["0,0", { formula, formulaResult: value }]])
  const writer = new XlsxStreamWriter({ name })
  writer.addRow(row)

  const batch = await writeXlsx({ sheets: [{ name, rows: [[value]], cells }] })
  const stream = await new Response(writeXlsxStream([row], { name })).arrayBuffer()
  for (const bytes of [batch, new Uint8Array(stream), await writer.finish()]) {
    const sheet = (await readXlsx(bytes)).sheets[0]!
    expect(sheet.rows).toEqual([[value]])
    expect(sheet.cells?.get("0,0")).toMatchObject({ formula, formulaResult: value })
    const rows = await Array.fromAsync(streamXlsxRows(bytes))
    expect(rows[0].values).toEqual([value])
    const xml = new TextDecoder().decode(
      await new ZipReader(bytes).extract("xl/worksheets/sheet1.xml"),
    )
    expect(xml).toContain("<v> _x005F_x0041_ &amp; &lt;_x005F_x000A_&gt;_x000D__x0001_ </v>")
  }
})
