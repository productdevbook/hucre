import { describe, expect, it } from "vitest"
import { ZipWriter } from "../src/zip/writer"
import { readXlsx } from "../src/xlsx/reader"

// #647 — `s` is optional on `<c>` and defaults to 0 (§18.3.1.4), so
// `<c r="A1"/>` is the same cell as `<c r="A1" s="0"/>`.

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
      `<Relationship Id="rId2" Type="${REL}/styles" Target="styles.xml"/>` +
      `<Relationship Id="rId3" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/></Relationships>`,
    "xl/sharedStrings.xml": `<?xml version="1.0"?><sst ${NS}><si><t>Hello</t></si></sst>`,
    "xl/styles.xml": `<?xml version="1.0"?><styleSheet ${NS}><cellXfs><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="49" fontId="0" fillId="0" borderId="0"/></cellXfs></styleSheet>`,
    "xl/worksheets/sheet1.xml":
      `<?xml version="1.0"?><worksheet ${NS} ${R}>` +
      `<cols><col min="1" max="1" width="10" style="1" customWidth="1"/></cols>` +
      `<sheetData>${sheetData}</sheetData></worksheet>`,
  }
  for (const [path, content] of Object.entries(parts)) zip.add(path, enc.encode(content))
  return zip.build()
}

describe("an empty cell with no s attribute under readStyles", () => {
  it("is read as the same cell as one with s=0", async () => {
    const bare = await workbook(`<row r="1"><c r="A1"/><c r="B1"><v>1</v></c></row>`)
    const zero = await workbook(`<row r="1"><c r="A1" s="0"/><c r="B1"><v>1</v></c></row>`)

    const options = { readStyles: true, sparse: true } as const
    const a = (await readXlsx(bare, options)).sheets[0]!.cells!.get("0,0")
    const b = (await readXlsx(zero, options)).sheets[0]!.cells!.get("0,0")

    expect(b).toBeDefined()
    expect(a).toEqual(b)
  })

  it("is in the dense grid and in cells", async () => {
    const sheet = (
      await readXlsx(await workbook(`<row r="1"><c r="A1"/><c r="B1"><v>1</v></c></row>`), {
        readStyles: true,
      })
    ).sheets[0]!

    expect(sheet.cells!.get("0,0")).toMatchObject({ value: null })
    expect(sheet.columns![0]!.style).toEqual({ numFmt: "@" })
  })

  it("does not grow the sheet when styles are not read", async () => {
    const sheet = (await readXlsx(await workbook(`<row r="1"><c r="D1"/></row>`))).sheets[0]!

    expect(sheet.rows.flat()).toEqual([])
  })

  it("does not read an empty shared-string cell as shared string 0", async () => {
    const sheet = (
      await readXlsx(
        await workbook(`<row r="1"><c r="A1" t="s"/><c r="B1" t="s"><v>0</v></c></row>`),
        { readStyles: true, sparse: true },
      )
    ).sheets[0]!

    expect(sheet.cells!.get("0,0")!.value).toBeNull()
    expect(sheet.cells!.get("0,1")!.value).toBe("Hello")
  })

  it("leaves a cell that has a value as it was", async () => {
    const sheet = (
      await readXlsx(await workbook(`<row r="1"><c r="B1"><v>1</v></c></row>`), {
        readStyles: true,
        sparse: true,
      })
    ).sheets[0]!

    expect(sheet.cells!.get("0,1")!.style).toBeUndefined()
  })
})
