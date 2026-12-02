import { describe, expect, it } from "vitest"
import { ZipWriter } from "../src/zip/writer"
import { readXlsx } from "../src/xlsx/reader"

// #642 — a row formatted with the default format (`s="0" customFormat="1"`)
// was not read, so it looked the same as a row with no format.

const enc = new TextEncoder()
const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

async function workbook(sheetData: string): Promise<Uint8Array> {
  const zip = new ZipWriter()
  const parts: Record<string, string> = {
    "[Content_Types].xml":
      `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/></Types>`,
    "_rels/.rels": `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    "xl/workbook.xml": `<?xml version="1.0"?><workbook ${NS} ${R}><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    "xl/_rels/workbook.xml.rels":
      `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/>` +
      `<Relationship Id="rId2" Type="${REL}/styles" Target="styles.xml"/></Relationships>`,
    "xl/styles.xml": `<?xml version="1.0"?><styleSheet ${NS}><cellXfs><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="49" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs></styleSheet>`,
    "xl/worksheets/sheet1.xml": `<?xml version="1.0"?><worksheet ${NS} ${R}><sheetData>${sheetData}</sheetData></worksheet>`,
  }
  for (const [path, content] of Object.entries(parts)) zip.add(path, enc.encode(content))
  return zip.build()
}

const SHEET =
  `<row r="1" s="2" customFormat="1"><c r="B1"><v>1</v></c></row>` +
  `<row r="2" s="0" customFormat="1"><c r="B2"><v>2</v></c></row>` +
  `<row r="3" s="1" customFormat="1"><c r="B3"><v>3</v></c></row>` +
  `<row r="4" s="0"><c r="B4"><v>4</v></c></row>` +
  `<row r="5" s="2" customFormat="0"><c r="B5"><v>5</v></c></row>`

describe("a row formatted with the default format", () => {
  it("reads back with style {}, as a row with a format does", async () => {
    const rowDefs = (await readXlsx(await workbook(SHEET), { readStyles: true })).sheets[0]!
      .rowDefs!

    expect(rowDefs.get(0)).toEqual({ style: {} })
    expect(rowDefs.get(1)).toEqual({ style: {} })
    expect(rowDefs.get(2)).toEqual({ style: { numFmt: "@" } })
  })

  it("is told apart from a row with no format", async () => {
    const rowDefs = (await readXlsx(await workbook(SHEET), { readStyles: true })).sheets[0]!
      .rowDefs!

    expect(rowDefs.has(3)).toBe(false)
    expect(rowDefs.has(4)).toBe(false)
  })

  it("gives each row its own style object", async () => {
    const rowDefs = (await readXlsx(await workbook(SHEET), { readStyles: true })).sheets[0]!
      .rowDefs!

    expect(rowDefs.get(0)!.style).not.toBe(rowDefs.get(1)!.style)
  })

  it("is not read without readStyles", async () => {
    const sheet = (await readXlsx(await workbook(SHEET))).sheets[0]!

    expect(sheet.rowDefs).toBeUndefined()
  })
})
