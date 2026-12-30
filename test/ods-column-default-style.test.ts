import { describe, expect, it } from "vitest"
import { readFileSync } from "node:fs"
import { readOds } from "../src/ods/reader"
import { streamOdsRows } from "../src/ods/stream"
import { writeOds } from "../src/ods/writer"
import { ZipWriter } from "../src/zip/writer"

// The Calc fixture uses automatic styles in content.xml for dates and
// the common table-cell style Default in styles.xml for other columns.
const LIBREOFFICE = "test/fixtures/third-party/libreoffice-basic.ods"

describe("a column's default style reaches its cells", () => {
  it("gives the LibreOffice date column its format back", async () => {
    const bytes = new Uint8Array(readFileSync(LIBREOFFICE))
    const wb = await readOds(bytes, { readStyles: true })
    const sheet = wb.sheets[0]!

    // Column C (index 2) is the date column; its style is on the column.
    const dateCell = sheet.cells?.get("1,2")

    expect(dateCell?.style?.numFmt).toBe("yyyy-mm-dd")
  })

  it("without readStyles, nothing changes", async () => {
    // Styles are not being read, so a column default is not information
    // the caller asked for — the same rule the rest of the reader follows.
    const bytes = new Uint8Array(readFileSync(LIBREOFFICE))
    const wb = await readOds(bytes)

    expect(wb.sheets[0]!.cells?.get("1,2")?.style).toBeUndefined()
  })

  it("and the values are untouched either way", async () => {
    const bytes = new Uint8Array(readFileSync(LIBREOFFICE))
    const wb = await readOds(bytes, { readStyles: true })

    expect(wb.sheets[0]!.rows[0]).toEqual(["Name", "Qty", "Date", "Active", "Total"])
    expect(wb.sheets[0]!.rows[1]![2]).toBeInstanceOf(Date)
  })
})

describe("a cell's own style still wins", () => {
  it("over the column it sits in", async () => {
    // hucre's own writer puts the style on the cell. That must not be
    // overridden by a column default, whichever order they are read in.
    const bytes = await writeOds({
      sheets: [
        {
          name: "S",
          rows: [[1, 2]],
          cells: new Map([["0,0", { value: 1, style: { numFmt: "0.000" } }]]),
        },
      ],
    })
    const cell = (await readOds(bytes, { readStyles: true })).sheets[0]!.cells?.get("0,0")

    expect(cell?.style?.numFmt).toBe("0.000")
  })
})

async function styledFile(common: string, automatic = "") {
  const namespaces = `xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
    xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
    xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0"
    xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
    xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"`
  const zip = new ZipWriter()
  const encode = (text: string) => new TextEncoder().encode(text)
  zip.add("mimetype", encode("application/vnd.oasis.opendocument.spreadsheet"), { compress: false })
  zip.add(
    "styles.xml",
    encode(
      `<office:document-styles ${namespaces}><office:styles>${common}</office:styles></office:document-styles>`,
    ),
  )
  zip.add(
    "content.xml",
    encode(`<office:document-content ${namespaces}>
      ${automatic ? `<office:automatic-styles>${automatic}</office:automatic-styles>` : ""}
      <office:body><office:spreadsheet><table:table table:name="Data">
        <table:table-column table:default-cell-style-name="Price" table:number-columns-repeated="2"/>
        <table:table-row>
          <table:table-cell office:value-type="float" office:value="12.5"/>
          <table:table-cell table:style-name="Total" office:value-type="float" office:value="25"/>
        </table:table-row>
      </table:table></office:spreadsheet></office:body></office:document-content>`),
  )
  return zip.build()
}

describe("named cell styles in styles.xml", () => {
  const common = `<number:number-style style:name="Money"><number:number number:decimal-places="2" number:min-integer-digits="1"/></number:number-style>
    <style:style style:name="Price" style:family="table-cell" style:data-style-name="Money"/>
    <style:style style:name="Total" style:family="table-cell"><style:text-properties fo:font-weight="bold"/></style:style>`

  it("preserves a named column format and explicit cell style across a value edit", async () => {
    // ODF 1.3 Part 3 §19.619, §19.473.3 and §19.730.13. Only the first
    // cell inherits the column style and its associated number format.
    const book = await readOds(await styledFile(common), { readStyles: true })
    const sheet = book.sheets[0]!
    expect(sheet.cells?.get("0,0")?.style?.numFmt).toBe("0.00")
    expect(sheet.cells?.get("0,1")?.style?.font?.bold).toBe(true)
    expect(sheet.cells?.get("0,1")?.style?.numFmt).toBeUndefined()
    sheet.rows.push([7])
    const saved = await writeOds({
      sheets: [{ name: sheet.name, rows: sheet.rows, cells: sheet.cells }],
    })
    const reopened = (await readOds(saved, { readStyles: true })).sheets[0]!
    expect(reopened.rows).toEqual([[12.5, 25], [7]])
    expect(reopened.cells?.get("0,0")?.style?.numFmt).toBe("0.00")
    expect(reopened.cells?.get("0,1")?.style?.font?.bold).toBe(true)
  })

  it("resolves an automatic cell style against a common data style and prefers it to a namesake", async () => {
    const bytes = await styledFile(
      common,
      `<style:style style:name="Total" style:family="table-cell" style:data-style-name="Money">
        <style:text-properties fo:font-style="italic"/>
      </style:style>`,
    )
    const sheet = (await readOds(bytes, { readStyles: true })).sheets[0]!
    expect(sheet.cells?.get("0,1")?.style).toEqual({ numFmt: "0.00", font: { italic: true } })
  })

  it("drops common section rules when an automatic number style overrides them", async () => {
    const bytes = await styledFile(
      common.replace(
        "</number:number-style>",
        `
      <style:map style:condition="value()&gt;=0" style:apply-style-name="Positive"/>
      </number:number-style>
      <number:number-style style:name="Positive"><number:number number:decimal-places="1"/></number:number-style>`,
      ),
      '<number:number-style style:name="Money"><number:number number:decimal-places="3"/></number:number-style>',
    )
    const sheet = (await readOds(bytes, { readStyles: true })).sheets[0]!
    expect(sheet.cells?.get("0,0")?.style?.numFmt).toBe("0.000")
  })

  it("prefers an automatic number format over the same name in styles.xml", async () => {
    const bytes = await styledFile(
      common,
      `<number:number-style style:name="Money"><number:number number:decimal-places="3" number:min-integer-digits="1"/></number:number-style>
       <style:style style:name="Total" style:family="table-cell" style:data-style-name="Money"/>`,
    )
    const sheet = (await readOds(bytes, { readStyles: true })).sheets[0]!
    expect(sheet.cells?.get("0,1")?.style?.numFmt).toBe("0.000")
  })

  it("skips malformed styles.xml unless styles are requested", async () => {
    const bytes = await styledFile("<broken>")
    expect((await readOds(bytes)).sheets[0]!.rows).toEqual([[12.5, 25]])
    expect(await Array.fromAsync(streamOdsRows(bytes), (row) => row.values)).toEqual([[12.5, 25]])
    await expect(readOds(bytes, { readStyles: true })).rejects.toThrow()
  })

  it("resolves Calc Default on values without retaining empty padding", async () => {
    const bytes = new Uint8Array(readFileSync(LIBREOFFICE))
    const wb = await readOds(bytes, { readStyles: true, maxRows: 2, maxTotalCells: 10 })
    const sheet = wb.sheets[0]!
    expect(sheet.rows.map((row) => row.length)).toEqual([5, 5])
    expect(sheet.cells?.get("1,0")?.style?.font).toMatchObject({
      size: 11,
      color: { rgb: "000000" },
    })
    expect(sheet.cells?.get("1,2")?.style?.numFmt).toBe("yyyy-mm-dd")
    const saved = await writeOds({
      sheets: [{ name: sheet.name, rows: sheet.rows, cells: sheet.cells }],
    })
    const reopened = (await readOds(saved, { readStyles: true, maxTotalCells: 10 })).sheets[0]!
    expect(reopened.rows.map((row) => row.length)).toEqual([5, 5])
    expect(reopened.cells?.get("1,0")?.style?.font?.size).toBe(11)
  })
})
