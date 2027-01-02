import { describe, expect, it } from "vitest"
import { ZipWriter } from "../src/zip/writer"
import { readXlsx } from "../src/xlsx/reader"
import { resolveSharedFormula } from "../src/xlsx/shared-formula"

// A shared-formula follower carries no text of its own; the text a
// person sees in Excel is the master's formula translated to the
// follower's position. These hold `resolveSharedFormula` to that
// translation, and to `undefined` — never a guess — for every
// corrupt-group shape.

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

// The shape a customer workbook actually had: a fill-down group whose
// master mixes a relative column with absolute anchors.
const FILL_DOWN =
  `<row r="36"><c r="C36"><v>5</v></c><c r="E36"><f t="shared" ref="E36:E44" si="0">C36/($C$21+($C$33*2))</f><v>0.23</v></c></row>` +
  `<row r="37"><c r="E37"><f t="shared" si="0"/><v>0.2</v></c></row>` +
  `<row r="38"><c r="E38"><f t="shared" si="0"/></c></row>`

describe("resolveSharedFormula", () => {
  it("translates a fill-down group to the follower's position", async () => {
    const { sheets } = await readXlsx(await workbook(FILL_DOWN))
    const sheet = sheets[0]!

    // The master needs no resolving — its text is already in cell.formula.
    expect(resolveSharedFormula(sheet, 36, 4)).toBe("C37/($C$21+($C$33*2))") // one down: C shifts, $C$ stays
    expect(resolveSharedFormula(sheet, 37, 4)).toBe("C38/($C$21+($C$33*2))") // and the next one, cached value or not
  })

  it("keeps absolutes and shifts both ends of a range", async () => {
    const data =
      `<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B3" si="0">SUM($A$1:B1)</f><v>1</v></c></row>` +
      `<row r="2"><c r="B2"><f t="shared" si="0"/></c></row>` +
      `<row r="3"><c r="B3"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 2, 1)).toBe("SUM($A$1:B3)")
  })

  it("shifts sheet-qualified refs, quoted or not, and leaves the qualifier alone", async () => {
    const data =
      `<row r="1"><c r="C1"><f t="shared" ref="C1:C2" si="0">'My Sheet'!A1+Sheet2!A1</f></c></row>` +
      `<row r="2"><c r="C2"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 1, 2)).toBe("'My Sheet'!A2+Sheet2!A2")
  })

  it("leaves function names and string literals alone", async () => {
    const data =
      `<row r="1"><c r="D1"><f t="shared" ref="D1:D2" si="0">LOG10(A1)&amp;"A1"&amp;ATAN2(A1,A1)</f></c></row>` +
      `<row r="2"><c r="D2"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 1, 3)).toBe('LOG10(A2)&"A1"&ATAN2(A2,A2)')
  })

  it("returns undefined when no master carries the follower's si", async () => {
    const data = `<row r="1"><c r="B1"><f t="shared" si="7"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 0, 1)).toBeUndefined()
  })

  it("returns undefined when two masters share one si", async () => {
    const data =
      `<row r="1"><c r="B1"><f t="shared" ref="B1:B2" si="0">A1*2</f></c><c r="C1"><f t="shared" ref="C1:C2" si="0">A1*3</f></c></row>` +
      `<row r="2"><c r="B2"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 1, 1)).toBeUndefined()
  })

  it("returns undefined when the master carries no ref", async () => {
    // The format puts the group's range on the master; a text-carrying
    // shared cell without one is not a group Excel can have written, so
    // the pairing cannot be established (#698).
    const data =
      `<row r="1"><c r="B1"><f t="shared" si="0">A1*2</f></c></row>` +
      `<row r="2"><c r="B2"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 1, 1)).toBeUndefined()
  })

  it("returns undefined when the follower lies outside the master's ref", async () => {
    const data =
      `<row r="1"><c r="B1"><f t="shared" ref="B1:B2" si="0">A1*2</f></c></row>` +
      `<row r="3"><c r="B3"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 2, 1)).toBeUndefined()
  })

  it("returns undefined when the translation leaves the sheet", async () => {
    // A master at B5 whose formula names A1, with a follower three rows
    // above it: A1 would have to shift to A-2, so the group cannot exist.
    const data =
      `<row r="5"><c r="B5"><f t="shared" ref="B2:B5" si="0">A1</f></c></row>` +
      `<row r="2"><c r="B2"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 1, 1)).toBeUndefined()
  })

  it("returns undefined when the master's ref has more than two components", async () => {
    // `B1:B2:Z99` is not a range the format can have written; dropping
    // the third component would guess at the group's shape (#698).
    const data =
      `<row r="1"><c r="B1"><f t="shared" ref="B1:B2:Z99" si="0">A1*2</f></c></row>` +
      `<row r="2"><c r="B2"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 1, 1)).toBeUndefined()
  })

  it("returns undefined for a cell that is not a text-less follower", async () => {
    const data =
      `<row r="1"><c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f></c><c r="C1"><f>A1+1</f></c></row>` +
      `<row r="2"><c r="B2"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 0, 1)).toBeUndefined() // the master: its text is already in formula
    expect(resolveSharedFormula(sheets[0]!, 0, 2)).toBeUndefined() // an explicit formula, not a follower
    expect(resolveSharedFormula(sheets[0]!, 5, 5)).toBeUndefined() // no cell there
  })

  it("shifts lowercase references, preserving their case", async () => {
    const data =
      `<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B2" si="0">a1*2</f><v>2</v></c></row>` +
      `<row r="2"><c r="B2"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 1, 1)).toBe("a2*2")
  })

  it("never shifts a quoted sheet name that looks like a reference", async () => {
    const data =
      `<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B2" si="0">'A1'!A1</f></c></row>` +
      `<row r="2"><c r="B2"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    // The sheet is named "A1"; only the reference after the ! shifts.
    expect(resolveSharedFormula(sheets[0]!, 1, 1)).toBe("'A1'!A2")
  })

  it("shifts whole-row references on fill-down and leaves whole-column ones alone", async () => {
    const data =
      `<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B2" si="0">SUM(A:A)+SUM(1:1)</f></c></row>` +
      `<row r="2"><c r="B2"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 1, 1)).toBe("SUM(A:A)+SUM(2:2)")
  })

  it("shifts whole-column references on fill-across and leaves whole-row ones alone", async () => {
    const data = `<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:C1" si="0">SUM(A:A)+SUM(1:1)</f></c><c r="C1"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 0, 2)).toBe("SUM(B:B)+SUM(1:1)")
  })

  it("keeps absolute whole ranges where they are", async () => {
    const data =
      `<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B2" si="0">SUM($A:$A)+SUM($1:$1)</f></c></row>` +
      `<row r="2"><c r="B2"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 1, 1)).toBe("SUM($A:$A)+SUM($1:$1)")
  })

  it("returns undefined when a whole-row shift leaves the sheet", async () => {
    // A master at B5 whose formula sums rows 1:2, with a follower three
    // rows above it: the rows would shift to 1-3, so the group cannot exist.
    const data =
      `<row r="5"><c r="B5"><f t="shared" ref="B2:B5" si="0">SUM(1:2)</f></c></row>` +
      `<row r="2"><c r="B2"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 1, 1)).toBeUndefined()
  })

  it("never shifts a 3-D sheet span that looks like a whole-column range", async () => {
    // Sheets named A and B: `A:B` is a span of sheets, so a fill-across
    // must move only the reference after the `!` (#698).
    const data = `<row r="1"><c r="D1"><f t="shared" ref="D1:E1" si="0">SUM(A:B!A1)</f></c><c r="E1"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 0, 4)).toBe("SUM(A:B!B1)")
  })

  it("leaves a structured reference's column headers alone", async () => {
    // The brackets of a structured reference name columns, not cells: a
    // column can be headed "A1", and only the standalone reference
    // shifts (#698).
    const data =
      `<row r="1"><c r="B1"><f t="shared" ref="B1:B2" si="0">SUM(Table1[A1])+A1</f></c></row>` +
      `<row r="2"><c r="B2"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 1, 1)).toBe("SUM(Table1[A1])+A2")
  })

  it("leaves colon-containing column ranges alone in the whole-range pass", async () => {
    // `Table1[A:B]` is a range of columns named A and B; a fill-across
    // shifts the standalone reference only (#698).
    const data = `<row r="1"><c r="B1"><f t="shared" ref="B1:C1" si="0">SUM(Table1[A:B])+B1</f></c><c r="C1"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 0, 2)).toBe("SUM(Table1[A:B])+C1")
  })

  it("protects an escaped, ref-shaped column name inside nested brackets", async () => {
    // A column headed "A1" is escaped with its own brackets — still
    // inside the span, still not a cell reference (#698).
    const data = `<row r="1"><c r="B1"><f t="shared" ref="B1:C1" si="0">SUM(Table1[[A1]:[B]])+B1</f></c><c r="C1"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 0, 2)).toBe("SUM(Table1[[A1]:[B]])+C1")
  })

  it("keeps translating after a bracket that never closes", async () => {
    // A `[` without its `]` is not a structured reference Excel can have
    // written; the code around it still translates.
    const data =
      `<row r="1"><c r="B1"><f t="shared" ref="B1:B2" si="0">Table1[A1+B1</f></c></row>` +
      `<row r="2"><c r="B2"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 1, 1)).toBe("Table1[A2+B2")
  })

  it("keeps brackets inside string literals as literals", async () => {
    const data =
      `<row r="1"><c r="B1"><f t="shared" ref="B1:B2" si="0">"T[A1]"&amp;B1</f></c></row>` +
      `<row r="2"><c r="B2"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 1, 1)).toBe('"T[A1]"&B2')
  })

  it("never shifts a reference-shaped word inside a quoted sheet name", async () => {
    // The sheet is named "Data Q1"; a space inside the quotes can hide a
    // reference-shaped word, and only the reference after the `!` shifts (#698).
    const data =
      `<row r="1"><c r="B1"><f t="shared" ref="B1:B2" si="0">'Data Q1'!A1</f></c></row>` +
      `<row r="2"><c r="B2"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 1, 1)).toBe("'Data Q1'!A2")
  })

  it("never shifts a whole-range-shaped word inside a quoted sheet name", async () => {
    // The sheet is named "Data A:A"; a fill-across moves the reference
    // after the `!` only (#698).
    const data = `<row r="1"><c r="B1"><f t="shared" ref="B1:C1" si="0">'Data A:A'!A1</f></c><c r="C1"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 0, 2)).toBe("'Data A:A'!B1")
  })

  it("translates unqualified bracket forms as plain code", async () => {
    // A stored formula always carries its table name, so an unqualified
    // bracket is not a structured reference a writer produces; its
    // contents translate like any other code.
    const data =
      `<row r="1"><c r="B1"><f t="shared" ref="B1:B2" si="0">[@A1]+B1</f></c></row>` +
      `<row r="2"><c r="B2"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 1, 1)).toBe("[@A2]+B2")
  })

  it("keeps an escaped closing bracket inside a structured reference", async () => {
    // `A1']B1]` is a column headed "A1]B1" — the `'` escapes the bracket,
    // which is therefore not the span's end (#698).
    const data =
      `<row r="1"><c r="B1"><f t="shared" ref="B1:B2" si="0">SUM(Table1[A1']B1])</f></c></row>` +
      `<row r="2"><c r="B2"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 1, 1)).toBe("SUM(Table1[A1']B1])")
  })

  it("keeps a doubled apostrophe in a column name intact", async () => {
    // The writer itself doubles apostrophes in column names, so
    // `O''.A1` is a column headed "O'.A1" — the header stays, the
    // standalone reference shifts (#698).
    const data =
      `<row r="1"><c r="B1"><f t="shared" ref="B1:B2" si="0">SUM(Table1[O''.A1])+A1</f></c></row>` +
      `<row r="2"><c r="B2"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 1, 1)).toBe("SUM(Table1[O''.A1])+A2")
  })

  it("returns undefined when the master's ref names a column off the sheet", async () => {
    // XFE is past the last column; a range the sheet cannot hold is not
    // one the format can have written (#698).
    const data =
      `<row r="1"><c r="B1"><f t="shared" ref="B1:XFE2" si="0">A1*2</f></c></row>` +
      `<row r="2"><c r="B2"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 1, 1)).toBeUndefined()
  })

  it("returns undefined when the master's ref names a row off the sheet", async () => {
    // 1048577 is past the last row (#698).
    const data =
      `<row r="1"><c r="B1"><f t="shared" ref="B1:B1048577" si="0">A1*2</f></c></row>` +
      `<row r="2"><c r="B2"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 1, 1)).toBeUndefined()
  })

  it("returns undefined when the master's ref names a nonexistent row zero", async () => {
    // Row 0 does not exist; reading it as row -1 would widen the range
    // below the sheet (#698).
    const data =
      `<row r="1"><c r="B1"><f t="shared" ref="B0:B2" si="0">A1*2</f></c></row>` +
      `<row r="2"><c r="B2"><f t="shared" si="0"/></c></row>`
    const { sheets } = await readXlsx(await workbook(data))

    expect(resolveSharedFormula(sheets[0]!, 1, 1)).toBeUndefined()
  })
})
