import { describe, expect, it } from "vitest"
import { readOds } from "../src/ods/reader"
import { writeOds } from "../src/ods/writer"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"
import type { CellStyle } from "../src/_types"

const roundTrip = async (style: CellStyle) => {
  const bytes = await writeOds({
    sheets: [{ name: "S", rows: [], cells: new Map([["0,0", { value: "x", style }]]) }],
  })
  const workbook = await readOds(bytes, { readStyles: true })
  return { bytes, style: workbook.sheets[0]!.cells!.get("0,0")!.style }
}

async function readProperties(properties: string): Promise<CellStyle | undefined> {
  const ns = ["office", "table", "text", "style"]
    .map((n) => `xmlns:${n}="urn:oasis:names:tc:opendocument:xmlns:${n}:1.0"`)
    .join(" ")
  const zip = new ZipWriter()
  const add = (path: string, text: string) => zip.add(path, new TextEncoder().encode(text))
  add("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
  add(
    "content.xml",
    `<office:document-content ${ns} xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><office:automatic-styles><style:style style:name="c" style:family="table-cell">${properties}</style:style></office:automatic-styles><office:body><office:spreadsheet><table:table table:name="S"><table:table-row><table:table-cell table:style-name="c" office:value-type="string"><text:p>x</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>`,
  )
  const workbook = await readOds(await zip.build(), { readStyles: true })
  return workbook.sheets[0]!.cells?.get("0,0")?.style
}

const content = async (bytes: Uint8Array) =>
  new TextDecoder().decode(await new ZipReader(bytes).extract("content.xml"))

describe("ODS cell style facets", () => {
  it.each<CellStyle>([
    { font: { vertAlign: "superscript" } },
    { font: { vertAlign: "subscript" } },
    { alignment: { indent: 1 } },
    { alignment: { horizontal: "right", indent: 15 } },
    { alignment: { textRotation: 45 } },
    { alignment: { textRotation: 90 } },
    { alignment: { textRotation: 135 } },
    { alignment: { textRotation: 180 } },
    { alignment: { textRotation: 255 } },
    { alignment: { shrinkToFit: true } },
    { alignment: { readingOrder: "ltr" } },
    { alignment: { readingOrder: "rtl" } },
    { protection: { locked: false } },
    { protection: { hidden: true } },
    { protection: { locked: false, hidden: true } },
  ])("round-trips %j", async (style) => {
    expect((await roundTrip(style)).style).toEqual(style)
  })

  it("writes the forms Calc reads", async () => {
    const { bytes } = await roundTrip({
      alignment: { textRotation: 135, indent: 2 },
      protection: { locked: false },
    })
    const xml = await content(bytes)
    expect(xml).toContain('style:rotation-angle="315"')
    expect(xml).toContain('fo:margin-left="15pt"')
    expect(xml).toContain('style:cell-protect="none"')
  })

  it("keeps cells that differ only in protection apart", async () => {
    const cells = new Map([
      ["0,0", { value: "a", style: { protection: { locked: false } } }],
      ["0,1", { value: "b", style: { protection: { hidden: true } } }],
    ])
    const bytes = await writeOds({ sheets: [{ name: "S", rows: [], cells }] })
    const sheet = (await readOds(bytes, { readStyles: true })).sheets[0]!
    expect(sheet.cells!.get("0,1")!.style).toEqual({ protection: { hidden: true } })
  })

  it.each<[string, CellStyle]>([
    [
      '<style:text-properties style:text-position="33% 58%"/>',
      { font: { vertAlign: "superscript" } },
    ],
    [
      '<style:text-properties style:text-position="-33% 58%"/>',
      { font: { vertAlign: "subscript" } },
    ],
    [
      '<style:table-cell-properties style:cell-protect="hidden-and-protected"/>',
      { protection: { hidden: true } },
    ],
    ['<style:paragraph-properties fo:margin-left="0.2083in"/>', { alignment: { indent: 2 } }],
  ])("reads %s", async (properties, expected) => {
    expect(await readProperties(properties)).toEqual(expected)
  })

  it.each([
    '<style:text-properties style:text-position="0% 100%"/>',
    '<style:table-cell-properties style:cell-protect="protected" style:rotation-angle="0" style:shrink-to-fit="false" style:direction="ltr"/>',
    '<style:table-cell-properties style:rotation-angle="180"/>',
    '<style:paragraph-properties style:writing-mode="page" fo:margin-left="0in"/>',
  ])("reads no style from %s", async (properties) => {
    expect(await readProperties(properties)).toEqual({})
  })
})
