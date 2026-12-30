import { describe, expect, it } from "vitest"
import { readOds } from "../src/ods/reader"
import { writeOds } from "../src/ods/writer"
import { readXlsx } from "../src/xlsx/reader"
import { writeXlsx } from "../src/xlsx/writer"
import { toWriteOptions } from "../src/write-model"
import { ZipWriter } from "../src/zip/writer"

const NS = [
  ["office", "urn:oasis:names:tc:opendocument:xmlns:office:1.0"],
  ["table", "urn:oasis:names:tc:opendocument:xmlns:table:1.0"],
  ["text", "urn:oasis:names:tc:opendocument:xmlns:text:1.0"],
  ["style", "urn:oasis:names:tc:opendocument:xmlns:style:1.0"],
  ["number", "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0"],
]
  .map(([prefix, uri]) => `xmlns:${prefix}="${uri}"`)
  .join(" ")

async function ods(cells: string, automatic: string) {
  const zip = new ZipWriter()
  const add = (path: string, text: string) => zip.add(path, new TextEncoder().encode(text))
  add("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
  add(
    "content.xml",
    `<office:document-content ${NS} xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"><office:automatic-styles>${automatic}</office:automatic-styles>` +
      `<office:body><office:spreadsheet><table:table table:name="S"><table:table-row>${cells}</table:table-row></table:table></office:spreadsheet></office:body></office:document-content>`,
  )
  return zip.build()
}

const textStyle = (name: string, props: string, extra = "") =>
  `<style:style style:name="${name}" style:family="text" ${extra}><style:text-properties ${props}/></style:style>`
const STYLES =
  textStyle("i", 'fo:font-style="italic"') +
  textStyle("red", 'fo:color="#ff0000"', 'style:parent-style-name="i"') +
  textStyle("plain", 'fo:font-weight="normal" fo:font-size="150%"') +
  '<style:style style:name="bold" style:family="table-cell"><style:text-properties fo:font-weight="bold" fo:font-size="10pt"/></style:style>'
const string = (paragraphs: string, attrs = "") =>
  `<table:table-cell ${attrs} office:value-type="string">${paragraphs}</table:table-cell>`
const span = (name: string, text: string) =>
  `<text:span text:style-name="${name}">${text}</text:span>`

describe("ODS rich text", () => {
  it("reads spans as runs that carry the whole font", async () => {
    const bytes = await ods(
      string(
        `<text:p>a<text:s text:c="2"/>${span("i", `b<text:tab/>${span("plain", "c")}`)}</text:p><text:p>${span("red", "d")}</text:p>`,
        'table:style-name="bold"',
      ),
      STYLES,
    )
    const sheet = (await readOds(bytes, { readStyles: true })).sheets[0]!
    const base = { bold: true, size: 10 }
    expect(sheet.rows[0]![0]).toBe("a  b\tc\nd")
    expect(sheet.cells!.get("0,0")!.richText).toEqual([
      { text: "a" },
      { text: "  " },
      { text: "b", font: { ...base, italic: true } },
      { text: "\t", font: { ...base, italic: true } },
      { text: "c", font: { size: 10, italic: true } },
      { text: "\n" },
      { text: "d", font: { ...base, italic: true, color: { rgb: "FF0000" } } },
    ])
  })

  it("leaves unstyled spans, and reads without styles, as plain text", async () => {
    const bytes = await ods(
      string(`<text:p>${span("none", "a")}${span("i", "b")}</text:p>`),
      STYLES,
    )
    const without = (await readOds(bytes)).sheets[0]!
    expect(without.rows).toEqual([["ab"]])
    expect(without.cells).toBeUndefined()

    const plain = await ods(string(`<text:p>${span("none", "a")}b</text:p>`), STYLES)
    expect((await readOds(plain, { readStyles: true })).sheets[0]!.cells).toBeUndefined()
  })

  it("lets a span switch off what the cell switches on", async () => {
    const styles =
      textStyle(
        "off",
        'fo:font-weight="normal" fo:font-style="normal" style:text-underline-style="none" style:text-line-through-style="none"',
      ) +
      textStyle("big", 'fo:font-size="200%"') +
      '<style:style style:name="all" style:family="table-cell"><style:text-properties fo:font-weight="bold" fo:font-style="italic" style:text-underline-style="solid" style:text-line-through-style="solid"/></style:style>'
    const bytes = await ods(
      string(
        `<text:p>${span("off", span("big", "x"))}${span("missing", "y")}</text:p>`,
        'table:style-name="all"',
      ),
      styles,
    )
    const cell = (await readOds(bytes, { readStyles: true })).sheets[0]!.cells!.get("0,0")!
    expect(cell.richText).toEqual([{ text: "x", font: {} }, { text: "y" }])
  })

  it("survives XLSX and ODS round trips, inside a link too", async () => {
    const richText = [{ text: "Hello " }, { text: "world", font: { italic: true } }]
    const link = { target: "https://example.com" }
    const first = await writeOds({
      sheets: [{ name: "S", cells: new Map([["0,0", { richText, hyperlink: link }]]) }],
    })
    const book = await readOds(first, { readStyles: true })
    const xlsx = await readXlsx(await writeXlsx(toWriteOptions(book)), { readStyles: true })
    expect(xlsx.sheets[0]!.cells!.get("0,0")!.richText).toMatchObject(richText)

    const again = await readOds(await writeOds(toWriteOptions(book)), { readStyles: true })
    expect(again.sheets[0]!.cells!.get("0,0")!.richText).toEqual(richText)

    book.sheets[0]!.rows[0]![0] = "edited"
    const edited = await readOds(await writeOds(toWriteOptions(book)), { readStyles: true })
    expect(edited.sheets[0]!.rows).toEqual([["edited"]])
  })

  it("bounds the runs that repeated cells multiply into", async () => {
    const spans = span("i", "x").repeat(200)
    const bytes = await ods(
      string(`<text:p>${spans}</text:p>`, 'table:number-columns-repeated="16384"'),
      STYLES,
    )
    await expect(readOds(bytes, { readStyles: true })).rejects.toThrow("rich text runs")
    expect((await readOds(bytes)).sheets[0]!.rows[0]).toHaveLength(16_384)
  })
})
