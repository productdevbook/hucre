import { describe, expect, it } from "vitest"
import { ZipWriter } from "../src/zip/writer"
import { writeXlsx } from "../src/xlsx/writer"
import { readXlsx } from "../src/xlsx/reader"
import { streamXlsxRows } from "../src/xlsx/stream-reader"
import type { StreamRow, StreamXlsxOptions } from "../src/xlsx/stream-reader"

// ═══════════════════════════════════════════════════════════════════════
// `streamXlsxRows` yielded a value and nothing else, so a cell holding the
// text "#N/A" and a cell holding the error `#N/A` were the same string, as
// were a formula and the value it cached. `readXlsx` says which with
// `Cell.type` and `Cell.formulaResultType`; `cellTypes: true` gives the
// stream the same two. See #667.
// ═══════════════════════════════════════════════════════════════════════

const enc = new TextEncoder()
const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

const STYLES =
  `<?xml version="1.0"?><styleSheet ${NS}><numFmts count="0"/>` +
  `<cellXfs><xf numFmtId="0"/><xf numFmtId="14"/></cellXfs></styleSheet>`

const SHARED =
  `<?xml version="1.0"?><sst ${NS}><si><t>plain</t></si>` +
  `<si><r><rPr><b/></rPr><t>bold</t></r><r><t> tail</t></r></si></sst>`

async function workbook(sheetData: string): Promise<Uint8Array> {
  const zip = new ZipWriter()
  const relationships = (items: string): string =>
    `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`
  const parts: Record<string, string> = {
    "[Content_Types].xml":
      `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/></Types>`,
    "_rels/.rels": relationships(
      `<Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/>`,
    ),
    "xl/workbook.xml": `<?xml version="1.0"?><workbook ${NS} ${R}><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": relationships(
      `<Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/>` +
        `<Relationship Id="rId2" Type="${REL}/styles" Target="styles.xml"/>` +
        `<Relationship Id="rId3" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/>`,
    ),
    "xl/styles.xml": STYLES,
    "xl/sharedStrings.xml": SHARED,
    "xl/worksheets/sheet1.xml": `<?xml version="1.0"?><worksheet ${NS} ${R}><sheetData>${sheetData}</sheetData></worksheet>`,
  }
  for (const [path, content] of Object.entries(parts)) zip.add(path, enc.encode(content))
  return zip.build()
}

async function streamed(bytes: Uint8Array, options?: StreamXlsxOptions): Promise<StreamRow[]> {
  const out: StreamRow[] = []
  for await (const row of streamXlsxRows(bytes, options)) out.push(row)
  return out
}

const CELLS = [
  `<c r="A1"><v>1</v></c>`,
  `<c r="B1" t="s"><v>0</v></c>`,
  `<c r="C1" t="s"><v>1</v></c>`,
  `<c r="D1" t="inlineStr"><is><t>inline</t></is></c>`,
  `<c r="E1" t="inlineStr"><is><r><t>a</t></r><r><t>b</t></r></is></c>`,
  `<c r="F1" t="b"><v>1</v></c>`,
  `<c r="G1" t="e"><v>#N/A</v></c>`,
  `<c r="H1" s="1"><v>45000</v></c>`,
  `<c r="I1" t="d"><v>2024-03-17T00:00:00Z</v></c>`,
  `<c r="J1" t="str"><v>#N/A</v></c>`,
  `<c r="K1" t="str"><f>"#N/A"</f><v>#N/A</v></c>`,
  `<c r="L1" t="e"><f>1/0</f><v>#DIV/0!</v></c>`,
  `<c r="M1"><f>1+1</f><v>2</v></c>`,
  `<c r="N1" t="b"><f>TRUE()</f><v>1</v></c>`,
  `<c r="O1"><f t="shared" ref="O1:P1" si="0">1+1</f><v>2</v></c>`,
  `<c r="P1"><f t="shared" si="0"/><v>2</v></c>`,
  `<c r="Q1" t="s"><v>9</v></c>`,
  `<c r="R1" t="inlineStr"><is><t></t></is></c>`,
].join("")

describe("streamXlsxRows with cellTypes", () => {
  it("reports the type and formula result type readXlsx reports, cell for cell", async () => {
    const bytes = await workbook(`<row r="1">${CELLS}</row>`)

    const [row] = await streamed(bytes, { cellTypes: true })
    const sheet = (await readXlsx(bytes, { sparse: true })).sheets[0]!

    expect(row.types).toHaveLength(row.values.length)
    expect(row.formulaResultTypes).toHaveLength(row.values.length)
    for (let col = 0; col < row.values.length; col++) {
      const cell = sheet.cells?.get(`0,${col}`)
      expect(row.types![col], `column ${col}`).toBe(cell?.type ?? "empty")
      expect(row.formulaResultTypes![col], `column ${col}`).toBe(cell?.formulaResultType)
    }
  })

  it("tells an error from the text of one, and a formula from its cached result", async () => {
    const bytes = await workbook(`<row r="1">${CELLS}</row>`)

    const [row] = await streamed(bytes, { cellTypes: true })

    // ECMA-376 Part 1 §18.3.1.4 separates the cell type t from its
    // value and formula. G1 and J1 have identical text but different types.
    expect(row.values[6]).toBe("#N/A")
    expect(row.types![6]).toBe("error")
    expect(row.values[9]).toBe("#N/A")
    expect(row.types![9]).toBe("string")
    expect(row.types![10]).toBe("formula")
    expect(row.formulaResultTypes![10]).toBeUndefined()
    expect(row.types![11]).toBe("formula")
    expect(row.formulaResultTypes![11]).toBe("error")
    expect(row.types![14]).toBe("formula")
    expect(row.types![15]).toBe("formula")
  })

  it("keeps formulas whose cached text points at plain and rich shared strings", async () => {
    const bytes = await workbook(
      '<row r="1"><c r="A1" t="s"><f>"plain"</f><v>0</v></c>' +
        '<c r="B1" t="s"><f>"bold tail"</f><v>1</v></c></row>',
    )
    const sheet = (await readXlsx(bytes)).sheets[0]!
    const [row] = await streamed(bytes, { cellTypes: true })
    expect(row.values).toEqual(["plain", "bold tail"])
    const rewritten = await writeXlsx({
      sheets: [{ name: "S", rows: sheet.rows, cells: sheet.cells }],
    })
    for (const input of [(await readXlsx(rewritten)).sheets[0]!, sheet]) {
      expect(input.rows).toEqual([["plain", "bold tail"]])
      expect(input.cells?.get("0,0")).toMatchObject({
        type: "formula",
        formula: '"plain"',
        formulaResult: "plain",
      })
      expect(input.cells?.get("0,1")).toMatchObject({
        type: "formula",
        formula: '"bold tail"',
        formulaResult: "bold tail",
      })
    }
    expect(row.types).toEqual(["formula", "formula"])
  })

  it("does not invent cached results for uncached error and shared string formulas", async () => {
    const bytes = await workbook(
      '<row r="1"><c r="A1" t="e"><f>1/0</f></c>' + '<c r="B1" t="s"><f>"plain"</f></c></row>',
    )
    const [row] = await streamed(bytes, { cellTypes: true })
    expect(row.values).toEqual([null, null])
    expect(row.types).toEqual(["formula", "formula"])
    expect(row.formulaResultTypes).toEqual([undefined, undefined])
    const sheet = (await readXlsx(bytes)).sheets[0]!
    for (const key of ["0,0", "0,1"]) {
      expect(sheet.cells?.get(key)).toMatchObject({ type: "formula", formulaResult: null })
      expect(sheet.cells?.get(key)).not.toHaveProperty("formulaResultType")
    }
  })

  it("types a formula with no cached result as a formula", async () => {
    const bytes = await workbook(
      `<row r="1"><c r="A1"><f t="shared" ref="A1:B1" si="0">1+1</f><v>2</v></c>` +
        `<c r="B1"><f t="shared" si="0"/></c>` +
        `<c r="C1" t="str"><f>"x"</f></c>` +
        `<c r="D1" t="b"><f>TRUE()</f></c></row>`,
    )

    const [row] = await streamed(bytes, { cellTypes: true })
    const sheet = (await readXlsx(bytes, { sparse: true })).sheets[0]!

    // ECMA-376 Part 1 §18.3.1.40 lets B1 refer to the shared formula
    // by si. CT_Cell in §A.2 makes <v> optional independently of <f>.
    expect(row.types).toEqual(["formula", "formula", "formula", "formula"])
    for (let col = 0; col < 4; col++) {
      expect(sheet.cells?.get(`0,${col}`)?.type).toBe("formula")
    }
  })

  it("leaves types out unless asked", async () => {
    const bytes = await workbook(`<row r="1">${CELLS}</row>`)

    const [row] = await streamed(bytes)

    expect(row.types).toBeUndefined()
    expect(row.formulaResultTypes).toBeUndefined()
  })

  it("marks a gap between cells empty", async () => {
    const bytes = await workbook(
      `<row r="1"><c r="A1"><v>1</v></c><c r="C1" t="e"><v>#REF!</v></c></row>`,
    )

    const [row] = await streamed(bytes, { cellTypes: true })

    expect(row.types).toEqual(["number", "empty", "error"])
  })

  it("masks the types outside range the way it masks the values", async () => {
    const bytes = await workbook(`<row r="1">${CELLS}</row>`)

    const [row] = await streamed(bytes, { cellTypes: true, range: "F1:G1" })

    expect(row.values.slice(0, 5)).toEqual([null, null, null, null, null])
    expect(row.types!.slice(0, 7)).toEqual([
      "empty",
      "empty",
      "empty",
      "empty",
      "empty",
      "boolean",
      "error",
    ])
    expect(row.types!.slice(7).every((type) => type === "empty")).toBe(true)
    expect(row.formulaResultTypes).toHaveLength(row.values.length)
  })

  it("works from a ReadableStream too", async () => {
    const bytes = await workbook(`<row r="1">${CELLS}</row>`)
    const input = new ReadableStream<Uint8Array>({
      start(controller) {
        controller.enqueue(bytes)
        controller.close()
      },
    })

    const rows: StreamRow[] = []
    for await (const row of streamXlsxRows(input, { cellTypes: true })) rows.push(row)

    expect(rows[0].types![6]).toBe("error")
  })
})

describe("inline phonetic runs", () => {
  const values = ["東京", "大阪", "尾"]
  const xml =
    '<row r="1">' +
    '<c r="A1" t="inlineStr"><is><t>東京</t><rPh sb="0" eb="1"><t>とう</t></rPh>' +
    '<rPh sb="1" eb="2"><t>きょう</t></rPh><phoneticPr fontId="1"/></is></c>' +
    '<c r="B1" t="inlineStr"><is><r><t>大</t></r><r><t>阪</t></r>' +
    '<rPh sb="0" eb="2"><t>おおさか</t></rPh></is></c>' +
    '<c r="C1" t="inlineStr"><is><t>尾</t></is></c></row>'

  it("keeps pronunciation hints out of worksheet values", async () => {
    // ECMA-376 Part 1 §18.3.1.53 places inline text in <is>. Each
    // <rPh> (§18.4.6) annotates a span of the base text with pronunciation.
    const sheet = (await readXlsx(await workbook(xml))).sheets[0]!
    expect(sheet.rows).toEqual([values])
    expect(sheet.cells?.get("0,1")?.richText).toEqual([{ text: "大" }, { text: "阪" }])
  })

  it("streams only the base text and preserves the next cell's type", async () => {
    const [row] = await streamed(await workbook(xml), { cellTypes: true })
    expect(row.values).toEqual(values)
    expect(row.types).toEqual(["string", "richText", "string"])
  })
})
