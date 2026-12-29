import { describe, expect, it } from "vitest"
import { ZipReader } from "../src/zip/reader"
import { readXlsx } from "../src/xlsx/reader"
import { XlsxStreamWriter } from "../src/xlsx/stream-writer"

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
