import { describe, expect, it } from "vitest"
import { ZipWriter } from "../src/zip/writer"
import { readXlsx } from "../src/xlsx/reader"
import { streamXlsxRows } from "../src/xlsx/stream-reader"
import type { StreamRow } from "../src/_types"

// #649 — a `t="str"` formula with no `<v>` read back as "", the same as a
// formula whose cached result is "" (`<v/>`).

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
    "xl/_rels/workbook.xml.rels": `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
    "xl/worksheets/sheet1.xml": `<?xml version="1.0"?><worksheet ${NS} ${R}><sheetData>${sheetData}</sheetData></worksheet>`,
  }
  for (const [path, content] of Object.entries(parts)) zip.add(path, enc.encode(content))
  return zip.build()
}

const SHEET =
  `<row r="4">` +
  `<c r="E4" t="str"><f>A4</f></c>` +
  `<c r="F4" t="str"><f>IF(A4="x","",A4)</f><v/></c>` +
  `<c r="G4"><f>1+1</f></c>` +
  `</row>`

describe("a t=str formula with no cached value", () => {
  it("has no value, unlike one whose cached result is the empty string", async () => {
    const { cells } = (await readXlsx(await workbook(SHEET), { sparse: true })).sheets[0]!

    expect(cells!.get("3,4")).toMatchObject({
      value: null,
      type: "formula",
      formula: "A4",
      formulaResult: null,
    })
    expect(cells!.get("3,5")).toMatchObject({
      value: "",
      type: "formula",
      formulaResult: "",
    })
    expect(cells!.get("3,6")).toMatchObject({ value: null, formulaResult: null })
  })

  it("is null in the stream as well", async () => {
    const streamed: StreamRow[] = []
    for await (const row of streamXlsxRows(await workbook(SHEET))) streamed.push(row)

    expect(streamed).toEqual([{ index: 3, values: [null, null, null, null, null, "", null] }])
  })
})
