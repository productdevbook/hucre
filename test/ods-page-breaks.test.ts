import { describe, expect, it } from "vitest"
import { readOds } from "../src/ods/reader"
import { writeOds } from "../src/ods/writer"
import { ZipWriter } from "../src/zip/writer"

async function readRepeated(count: number) {
  const ns = ["office", "table", "style"]
    .map((n) => `xmlns:${n}="urn:oasis:names:tc:opendocument:xmlns:${n}:1.0"`)
    .concat('xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"')
    .join(" ")
  const style = (name: string, family: string) =>
    `<style:style style:name="${name}" style:family="table-${family}"><style:table-${family}-properties fo:break-before="page"/></style:style>`
  const zip = new ZipWriter()
  const add = (path: string, text: string) => zip.add(path, new TextEncoder().encode(text))
  add("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
  add(
    "content.xml",
    `<office:document-content ${ns}><office:automatic-styles>${style("r", "row")}${style("c", "column")}</office:automatic-styles><office:body><office:spreadsheet><table:table table:name="S"><table:table-column/><table:table-column table:style-name="c" table:number-columns-repeated="${count}"/><table:table-row><table:table-cell/></table:table-row><table:table-row table:style-name="r" table:number-rows-repeated="${count}"><table:table-cell/></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>`,
  )
  return (await readOds(await zip.build())).sheets[0]!
}

describe("adjacent ODS page breaks", () => {
  it("round-trips breaks on neighbouring rows and columns", async () => {
    const bytes = await writeOds({
      sheets: [{ name: "S", rows: [[1, 2, 3, 4]], rowBreaks: [0, 1, 2], colBreaks: [0, 1, 2] }],
    })
    const sheet = (await readOds(bytes)).sheets[0]!
    expect(sheet.rowBreaks).toEqual([0, 1, 2])
    expect(sheet.colBreaks).toEqual([0, 1, 2])
  })

  it("breaks before each row and column of a repeated element", async () => {
    const sheet = await readRepeated(3)
    expect(sheet.rowBreaks).toEqual([0, 1, 2])
    expect(sheet.colBreaks).toEqual([0, 1, 2])
  })

  it("stops at Excel's limit of manual breaks", async () => {
    const sheet = await readRepeated(1_000_000)
    expect(sheet.rowBreaks).toHaveLength(1026)
    expect(sheet.colBreaks).toHaveLength(1026)
  })
})
