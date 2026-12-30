import { describe, expect, it } from "vitest"
import { xmlEscape, xmlEscapeAttr } from "../src/xml/writer"
import { writeXlsx } from "../src/xlsx/writer"
import { readXlsx } from "../src/xlsx/reader"
import { writeOds } from "../src/ods/writer"
import { excelFormulaToOds } from "../src/ods/formula-writer"
import { readOds } from "../src/ods/reader"
import { ZipReader } from "../src/zip/reader"
import { parseCsv } from "../src/csv/reader"
import { streamCsvRows } from "../src/csv/stream"

const dec = new TextDecoder()

async function part(bytes: Uint8Array, name: string): Promise<string> {
  return dec.decode(await new ZipReader(bytes).extract(name))
}

describe("U+FFFE and U+FFFF are not written raw", () => {
  it("xmlEscape and xmlEscapeAttr encode them like the C0 controls", () => {
    expect(xmlEscape("a\ufffeb\uffffc")).toBe("a_xFFFE_b_xFFFF_c")
    expect(xmlEscapeAttr("a\ufffeb\uffffc")).toBe("a_xFFFE_b_xFFFF_c")
  })

  it("keeps them out of sharedStrings.xml and reads them back", async () => {
    const bytes = await writeXlsx({ sheets: [{ name: "S", rows: [["a\ufffeb\uffffc"]] }] })
    const xml = await part(bytes, "xl/sharedStrings.xml")

    expect(xml).not.toMatch(/[\ufffe\uffff]/)
    expect((await readXlsx(bytes)).sheets[0]!.rows[0]![0]).toBe("a\ufffeb\uffffc")
  })

  it("keeps them out of inline strings", async () => {
    const bytes = await writeXlsx({
      sheets: [{ name: "S", rows: [["a\ufffeb"]] }],
      stringMode: "inline",
    })

    expect(await part(bytes, "xl/worksheets/sheet1.xml")).not.toMatch(/[\ufffe\uffff]/)
  })

  it("drops them from ODS content.xml", async () => {
    const bytes = await writeOds({ sheets: [{ name: "S", rows: [["a\ufffeb\uffffc"]] }] })

    expect(await part(bytes, "content.xml")).not.toMatch(/[\ufffe\uffff]/)
    expect((await readOds(bytes)).sheets[0]!.rows[0]![0]).toBe("abc")
  })
})

describe("ODS has no _xHHHH_ convention", () => {
  it("drops a control character instead of writing it as literal text", async () => {
    const bytes = await writeOds({ sheets: [{ name: "S", rows: [["a\u0001b\u001fc"]] }] })

    expect(await part(bytes, "content.xml")).not.toContain("_x00")
    expect((await readOds(bytes)).sheets[0]!.rows[0]![0]).toBe("abc")
  })

  it("leaves XLSX on the _xHHHH_ spelling", async () => {
    const bytes = await writeXlsx({ sheets: [{ name: "S", rows: [["a\u0001b"]] }] })

    expect(await part(bytes, "xl/sharedStrings.xml")).toContain("_x0001_")
    expect((await readXlsx(bytes)).sheets[0]!.rows[0]![0]).toBe("a\u0001b")
  })
})

describe("ODS attribute values", () => {
  it("drop illegal characters from a formula string constant", () => {
    expect(excelFormulaToOds('"a\ufffeb\u0001c"')).toBe('of:="abc"')
  })
})

describe("skipLines counts records in both CSV readers", () => {
  const csv = 'exported by X,"multi\nline note"\nname,qty\npen,2\n'
  const expected = [
    ["name", "qty"],
    ["pen", "2"],
  ]

  it("parseCsv does not return half of a quoted field", () => {
    expect(parseCsv(csv, { skipLines: 1, delimiter: "," })).toEqual(expected)
  })

  it("streamCsvRows agrees", () => {
    expect([...streamCsvRows(csv, { skipLines: 1, delimiter: "," })]).toEqual(expected)
  })
})
