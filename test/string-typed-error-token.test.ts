import { describe, expect, it } from "vitest"
import { writeXlsx } from "../src/xlsx/writer"
import { readXlsx } from "../src/xlsx/reader"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"

// #640 — a string equal to an Excel error token was always written as an
// error cell, and an explicit `type` never reached the serializer, so text
// such as a part name "#N/A" could not be written as text and did not
// survive readXlsx -> writeXlsx.

const enc = new TextEncoder()
const dec = new TextDecoder()

async function sheetXmlOf(data: Uint8Array): Promise<string> {
  return dec.decode(await new ZipReader(data).extract("xl/worksheets/sheet1.xml"))
}

async function withCells(cellsXml: string): Promise<Uint8Array> {
  const base = await writeXlsx({ sheets: [{ name: "S", rows: [[1]] }] })
  const all = await new ZipReader(base).extractAll()
  const zw = new ZipWriter()
  for (const [name, data] of all) {
    zw.add(
      name,
      name === "xl/worksheets/sheet1.xml"
        ? enc.encode(
            dec
              .decode(data)
              .replace(
                /<sheetData>.*<\/sheetData>/,
                `<sheetData><row r="1">${cellsXml}</row></sheetData>`,
              ),
          )
        : data,
    )
  }
  return zw.build()
}

describe("an explicit cell type decides between text and error", () => {
  it('writes `type: "string"` as text and `type: "error"` as an error', async () => {
    const out = await writeXlsx({
      sheets: [
        {
          name: "S",
          rows: [["#N/A", { value: "#N/A", type: "string" }, { value: "#N/A", type: "error" }]],
        },
      ],
    })
    const sheetXml = await sheetXmlOf(out)

    expect(sheetXml).toContain('<c r="A1" t="e"><v>#N/A</v></c>')
    expect(sheetXml).toContain('<c r="B1" t="s">')
    expect(sheetXml).toContain('<c r="C1" t="e"><v>#N/A</v></c>')
  })

  it('honours `type: "string"` from the `cells` map', async () => {
    const out = await writeXlsx({
      sheets: [
        {
          name: "S",
          rows: [["#REF!"]],
          cells: new Map([["0,0", { value: "#REF!", type: "string" as const }]]),
        },
      ],
    })

    expect(await sheetXmlOf(out)).toContain('<c r="A1" t="s">')
  })
})

describe("text that reads like an error token survives a round trip", () => {
  it("reads it with type string and writes it back as text", async () => {
    const first = await readXlsx(
      await withCells(
        '<c r="A1" t="inlineStr"><is><t>#N/A</t></is></c><c r="B1" t="e"><v>#N/A</v></c>',
      ),
    )
    const cells = first.sheets[0]!.cells!

    expect(cells.get("0,0")).toEqual({ value: "#N/A", type: "string" })
    expect(cells.get("0,1")).toEqual({ value: "#N/A", type: "error" })

    const rewritten = await writeXlsx({
      sheets: first.sheets.map((s) => ({ name: s.name, rows: s.rows, cells: s.cells })),
    })
    const sheetXml = await sheetXmlOf(rewritten)

    expect(sheetXml).toContain('<c r="A1" t="s">')
    expect(sheetXml).toContain('<c r="B1" t="e"><v>#N/A</v></c>')

    const second = await readXlsx(rewritten)
    expect(second.sheets[0]!.cells!.get("0,0")?.type).toBe("string")
    expect(second.sheets[0]!.cells!.get("0,1")?.type).toBe("error")
  })

  it("leaves an ordinary string without a cells entry", async () => {
    const wb = await readXlsx(
      await withCells('<c r="A1" t="inlineStr"><is><t>hello</t></is></c>'),
    )

    expect(wb.sheets[0]!.cells?.get("0,0")).toBeUndefined()
  })
})
