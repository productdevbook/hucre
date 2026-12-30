import { describe, expect, it } from "vitest"
import { readOds } from "../src/ods/reader"
import { streamOdsRows } from "../src/ods/stream"
import { writeOds } from "../src/ods/writer"
import { excelFormulaToOds } from "../src/ods/formula-writer"
import { odsFormulaToExcel } from "../src/ods/formula"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"
import type { WriteSheet } from "../src/_types"

const NS = [
  "office",
  "table",
  "text",
  "drawing:draw",
  "svg-compatible:svg",
  "xsl-fo-compatible:fo",
  "style",
]
  .map((entry) => {
    const [uri, prefix = uri] = entry.split(":")
    return `xmlns:${prefix}="urn:oasis:names:tc:opendocument:xmlns:${uri}:1.0"`
  })
  .join(" ")

async function ods(spreadsheet: string): Promise<Uint8Array> {
  const zip = new ZipWriter()
  const add = (path: string, text: string) => zip.add(path, new TextEncoder().encode(text))
  add("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
  add(
    "content.xml",
    `<office:document-content ${NS} xmlns:xlink="http://www.w3.org/1999/xlink"><office:body>${spreadsheet}</office:body></office:document-content>`,
  )
  add("Pictures/a.png", "png")
  return zip.build()
}

const spreadsheet = (body: string) => `<office:spreadsheet>${body}</office:spreadsheet>`
const table = (body: string) => `<table:table table:name="S">${body}</table:table>`
const cell = (content: string, attrs = "") =>
  `<table:table-row><table:table-cell office:value-type="string"${attrs}>${content}</table:table-cell></table:table-row>`

const streamed = async (bytes: Uint8Array) => {
  const rows = []
  for await (const row of streamOdsRows(bytes)) rows.push(row.values)
  return rows
}

describe("formula names and qualifiers", () => {
  it("keeps a dotted defined name", async () => {
    const bytes = await writeOds({
      sheets: [{ name: "S", rows: [], cells: new Map([["0,0", { formula: "rate.q1*2" }]]) }],
      namedRanges: [{ name: "Rate.Q1", range: "S!$B$1" }],
    })
    const xml = new TextDecoder().decode(await new ZipReader(bytes).extract("content.xml"))
    expect(xml).toContain('table:formula="of:=rate.q1*2"')
    // Without such a name it is the dot spelling of a sheet and a cell.
    expect(excelFormulaToOds("Rate.Q1*2")).toBe("of:=[$Rate.Q1]*2")
  })

  it("quotes a sheet name that reads as a cell", () => {
    expect(odsFormulaToExcel("of:=[$A1.B2]")).toBe("'A1'!B2")
  })

  it("quotes a sheet name that reads as a number", () => {
    expect(odsFormulaToExcel("of:=[$2024.A1]")).toBe("'2024'!A1")
    expect(odsFormulaToExcel("of:=[$2024.A1:$2025.A1]")).toBe("'2024:2025'!A1")
  })

  it("drops a reference into another workbook", () => {
    expect(excelFormulaToOds("'[1]Sheet1'!A1")).toBeUndefined()
  })
})

describe("hostile documents", () => {
  const nest = (tag: string, inner: string) =>
    `<${tag}>`.repeat(30_000) + inner + `</${tag}>`.repeat(30_000)

  it("reads deeply nested spans in both readers", async () => {
    const bytes = await ods(spreadsheet(table(cell(`<text:p>${nest("text:span", "x")}</text:p>`))))
    expect((await readOds(bytes)).sheets[0]!.rows).toEqual([["x"]])
    expect(await streamed(bytes)).toEqual([["x"]])
  })

  it("keeps the text of a link among spans", async () => {
    const bytes = await ods(
      spreadsheet(
        table(
          cell(
            '<text:p>a<text:span>b</text:span><text:a xlink:href="u">c<text:span>d</text:span></text:a>e</text:p>',
          ),
        ),
      ),
    )
    const sheet = (await readOds(bytes)).sheets[0]!
    expect(sheet.rows).toEqual([["abcde"]])
    expect(sheet.cells!.get("0,0")!.hyperlink).toEqual({ target: "u", display: "cd" })
  })

  it("clamps header columns and rows to the grid", async () => {
    const column = '<table:table-column table:number-columns-repeated="20000"/>'
    const bytes = await ods(
      spreadsheet(
        table(
          `<table:table-header-columns>${column}</table:table-header-columns>` +
            `<table:table-header-rows><table:table-row table:number-rows-repeated="3000000"><table:table-cell/></table:table-row></table:table-header-rows>`,
        ),
      ),
    )
    expect((await readOds(bytes)).sheets[0]!.pageSetup).toEqual({
      printTitlesRow: "$1:$1048576",
      printTitlesColumn: "$A:$XFD",
    })
  })

  it("reads the first of two spreadsheets", async () => {
    const one = spreadsheet(table(cell("<text:p>one</text:p>")))
    const bytes = await ods(one + one + one)
    expect((await readOds(bytes)).sheets.map((s) => s.rows)).toEqual([[["one"]]])
  })

  it("reads validations declared after the tables", async () => {
    const bytes = await ods(
      spreadsheet(
        table(cell("<text:p>a</text:p>", ' table:content-validation-name="v"')) +
          '<table:content-validations><table:content-validation table:name="v" table:condition="of:cell-content-is-in-list(&quot;a&quot;)" table:base-cell-address="S.A1"/></table:content-validations>',
      ),
    )
    expect((await readOds(bytes)).sheets[0]!.dataValidations).toEqual([
      { type: "list", values: ["a"], range: "A1", allowBlank: true },
    ])
  })

  it.each(["garbage", "S.A0", "S.XFE1", "S.A1"])("ignores the end cell %s", async (end) => {
    const frame = `<draw:frame table:end-cell-address="${end}"><draw:image xlink:href="Pictures/a.png"/></draw:frame>`
    const empty = "<table:table-row><table:table-cell/></table:table-row>"
    const second = `<table:table-row><table:table-cell/><table:table-cell>${frame}</table:table-cell></table:table-row>`
    const sheets = (await readOds(await ods(spreadsheet(table(empty + second))))).sheets
    expect(sheets[0]!.images![0]!.anchor).toEqual({ from: { row: 1, col: 1 } })
  })
})

describe("a sheet name that XML has to escape", () => {
  const name = "R&D 'x' <y>"
  const quoted = "'R&D ''x'' <y>'"
  const png = new Uint8Array([137, 80, 78, 71])
  const sheet: WriteSheet = {
    name,
    rows: [["h"], [1]],
    cells: new Map([["1,0", { formula: `${quoted}!A1`, value: 1 }]]),
    autoFilter: { range: "A1:A2" },
    pageSetup: { printArea: "$A$1:$A$2", printTitlesRow: "$1:$1" },
    freezePane: { rows: 1 },
    dataValidations: [{ type: "list", formula1: `${quoted}!$A$1:$A$2`, range: "B1" }],
    conditionalRules: [{ type: "expression", formula: `${quoted}!A1>0`, range: "A1", priority: 1 }],
    images: [
      {
        data: png,
        type: "png",
        anchor: { from: { row: 0, col: 2 }, to: { row: 2, col: 4 } },
        width: 1,
        height: 1,
      },
    ],
  }
  const namedRanges = [{ name: "n", range: `${quoted}!$A$1` }]

  it("is escaped once in every part", async () => {
    const bytes = await writeOds({ sheets: [sheet], namedRanges })
    const zip = new ZipReader(bytes)
    for (const part of ["content.xml", "styles.xml", "settings.xml"]) {
      const xml = new TextDecoder().decode(await zip.extract(part))
      expect(xml).not.toMatch(/&amp;(amp|lt|gt|apos|quot|#)/)
    }
    const workbook = await readOds(bytes)
    const read = workbook.sheets[0]!
    expect(read.name).toBe(name)
    expect(read.cells!.get("1,0")!.formula).toBe(sheet.cells!.get("1,0")!.formula)
    expect(read.autoFilter).toEqual(sheet.autoFilter)
    expect(read.pageSetup).toMatchObject(sheet.pageSetup!)
    expect(read.freezePane).toEqual(sheet.freezePane)
    expect(read.dataValidations![0]!.formula1).toBe(sheet.dataValidations![0]!.formula1)
    expect(read.conditionalRules![0]!.formula).toBe(sheet.conditionalRules![0]!.formula)
    expect(read.images![0]!.anchor).toEqual(sheet.images![0]!.anchor)
    expect(workbook.namedRanges).toEqual(namedRanges)
  })
})
