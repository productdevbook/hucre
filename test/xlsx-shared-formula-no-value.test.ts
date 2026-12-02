import { describe, expect, it } from "vitest"
import { ZipWriter } from "../src/zip/writer"
import { readXlsx } from "../src/xlsx/reader"
import { streamXlsxRows } from "../src/xlsx/stream-reader"
import type { StreamRow } from "../src/_types"

// #644 — a shared-formula cell with no cached value and no style was dropped.

const enc = new TextEncoder()
const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

async function workbook(sheetData: string, cellXfs?: string): Promise<Uint8Array> {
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
  if (cellXfs !== undefined) {
    parts["xl/styles.xml"] = `<?xml version="1.0"?><styleSheet ${NS}>${cellXfs}</styleSheet>`
    parts["xl/_rels/workbook.xml.rels"] = parts["xl/_rels/workbook.xml.rels"]!.replace(
      "</Relationships>",
      `<Relationship Id="rId2" Type="${REL}/styles" Target="styles.xml"/></Relationships>`,
    )
  }
  for (const [path, content] of Object.entries(parts)) zip.add(path, enc.encode(content))
  return zip.build()
}

const SHEET =
  `<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f><v>2</v></c><c r="C1"><f>A1+1</f></c></row>` +
  `<row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/><v>4</v></c></row>` +
  `<row r="3"><c r="A3"><v>3</v></c><c r="B3"><f t="shared" si="0"/></c></row>`

describe("a shared-formula cell with no cached value and no style", () => {
  it("is kept, like the same cell with a value", async () => {
    const { cells } = (await readXlsx(await workbook(SHEET), { sparse: true })).sheets[0]!

    expect(cells!.get("2,1")).toMatchObject({
      value: null,
      type: "formula",
      formula: "",
      formulaType: "shared",
      formulaSharedIndex: 0,
    })
    expect(cells!.get("1,1")).toMatchObject({ formulaType: "shared", formulaSharedIndex: 0 })
  })

  it("is kept in the dense grid", async () => {
    const { cells } = (await readXlsx(await workbook(SHEET))).sheets[0]!

    expect(cells!.get("2,1")).toMatchObject({ type: "formula", formulaSharedIndex: 0 })
  })

  it("does not invent a cached result for a typed follower", async () => {
    const bytes = await workbook(
      `<row r="1"><c r="A1"><v>1</v></c><c r="B1" t="b"><f t="shared" si="0"/></c></row>`,
    )
    const { cells } = (await readXlsx(bytes, { sparse: true })).sheets[0]!
    const streamed: StreamRow[] = []
    for await (const row of streamXlsxRows(bytes)) streamed.push(row)

    expect(cells!.get("0,1")).toMatchObject({ value: null, type: "formula", formulaResult: null })
    expect(streamed).toEqual([{ index: 0, values: [1, null] }])
  })

  it("keeps false for a boolean cell with no formula and no value, in both readers", async () => {
    const bytes = await workbook(
      `<row r="1"><c r="A1"><v>1</v></c><c r="B1" t="b" s="1"/></row>`,
      `<cellXfs><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>` +
        `<xf numFmtId="0" fontId="0" fillId="0" borderId="0"><extLst>` +
        `<ext uri="{C7286773-470A-42A8-94C5-96B5CB345126}" xmlns:xfpb="http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag">` +
        `<xfpb:xfComplement i="0"/></ext></extLst></xf></cellXfs>`,
    )
    const { rows } = (await readXlsx(bytes)).sheets[0]!
    const streamed: StreamRow[] = []
    for await (const row of streamXlsxRows(bytes)) streamed.push(row)

    expect(rows).toEqual([[1, false]])
    expect(streamed).toEqual([{ index: 0, values: [1, false] }])
  })

  it("keeps a row that holds nothing else, in the stream too", async () => {
    const bytes = await workbook(
      `<row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="B2"><f t="shared" si="0"/></c></row>`,
    )
    const streamed: StreamRow[] = []
    for await (const row of streamXlsxRows(bytes)) streamed.push(row)

    const { rows } = (await readXlsx(bytes)).sheets[0]!
    expect(streamed.map((r) => r.index)).toEqual([0, 1])
    expect(rows).toHaveLength(2)
  })
})
