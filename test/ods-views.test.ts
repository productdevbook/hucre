import { describe, expect, it } from "vitest"
import { readOds } from "../src/ods/reader"
import { writeOds } from "../src/ods/writer"
import { readXlsx } from "../src/xlsx/reader"
import { writeXlsx } from "../src/xlsx/writer"
import { toWriteOptions } from "../src/write-model"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"
import type { WriteSheet } from "../src/_types"

const sheets: WriteSheet[] = [
  { name: "Both", rows: [[1]], freezePane: { rows: 2, columns: 1 } },
  { name: "Rows", rows: [[1]], freezePane: { rows: 3 } },
  { name: "Split & <", rows: [[1]], splitPane: { xSplit: 1500, ySplit: 900 } },
  { name: "Tab", rows: [[1]], view: { tabColor: { rgb: "FF8800" } } },
  { name: "Plain", rows: [[1]] },
]

const views = (book: Awaited<ReturnType<typeof readOds>>) =>
  book.sheets.map(({ freezePane, splitPane, view }) => ({
    ...(freezePane && { freezePane }),
    ...(splitPane && { splitPane }),
    ...(view?.tabColor && { tabColor: view.tabColor.rgb }),
  }))

const EXPECTED = [
  { freezePane: { rows: 2, columns: 1 } },
  { freezePane: { rows: 3 } },
  { splitPane: { xSplit: 1500, ySplit: 900 } },
  { tabColor: "FF8800" },
  {},
]

async function withSettings(settings: string) {
  const bytes = await writeOds({ sheets: [{ name: "S", rows: [[1]] }] })
  const zip = new ZipReader(bytes)
  const out = new ZipWriter()
  for (const path of zip.entries()) {
    const data =
      path === "settings.xml" ? new TextEncoder().encode(settings) : await zip.extract(path)
    out.add(path, data, { compress: path !== "mimetype" })
  }
  return out.build()
}

describe("ODS panes and tab colour", () => {
  it("round trips through ODS and into XLSX", async () => {
    const book = await readOds(await writeOds({ sheets }))
    expect(views(book)).toEqual(EXPECTED)
    // Calc ignores `ooo:view-settings` when the prefix is not declared.
    const settings = await new ZipReader(await writeOds({ sheets })).extract("settings.xml")
    expect(new TextDecoder().decode(settings)).toContain(
      'xmlns:ooo="http://openoffice.org/2004/office"',
    )
    const xlsx = await readXlsx(await writeXlsx(toWriteOptions(book)))
    expect(views(xlsx)).toEqual(EXPECTED)
  })

  it("ignores positions that are out of range or not numbers", async () => {
    const item = (name: string, value: string) =>
      `<config:config-item config:name="${name}" config:type="int">${value}</config:config-item>`
    const table =
      item("HorizontalSplitMode", "2") +
      item("HorizontalSplitPosition", "1e12") +
      item("VerticalSplitMode", "2") +
      item("VerticalSplitPosition", "-4")
    const settings =
      '<office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0"><office:settings>' +
      '<config:config-item-set config:name="ooo:view-settings"><config:config-item-map-indexed config:name="Views"><config:config-item-map-entry>' +
      `<config:config-item-map-named config:name="Tables"><config:config-item-map-entry config:name="S">${table}</config:config-item-map-entry>` +
      '<config:config-item-map-entry config:name="Missing"/></config:config-item-map-named>' +
      "</config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set></office:settings></office:document-settings>"
    expect(views(await readOds(await withSettings(settings)))).toEqual([{}])
  })
})
