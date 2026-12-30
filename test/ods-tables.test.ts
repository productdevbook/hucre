import { describe, expect, it } from "vitest"
import { readOds } from "../src/ods/reader"
import { writeOds } from "../src/ods/writer"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"
import type { TableDefinition, WriteSheet } from "../src/_types"

const rows = [
  ["Item", "Qty"],
  ["a", 1],
  ["b", 2],
  ["Total", 3],
]
const columns = [{ name: "Item" }, { name: "Qty" }]

const roundTrip = async (sheet: Partial<WriteSheet>) =>
  (await readOds(await writeOds({ sheets: [{ name: "S", rows, ...sheet }] }))).sheets[0]!

async function readRanges(ranges: string) {
  const ns = ["office", "table", "text"]
    .map((n) => `xmlns:${n}="urn:oasis:names:tc:opendocument:xmlns:${n}:1.0"`)
    .join(" ")
  const zip = new ZipWriter()
  const add = (path: string, text: string) => zip.add(path, new TextEncoder().encode(text))
  add("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
  add(
    "content.xml",
    `<office:document-content ${ns}><office:body><office:spreadsheet><table:table table:name="S"><table:table-row><table:table-cell/></table:table-row></table:table><table:database-ranges>${ranges}</table:database-ranges></office:spreadsheet></office:body></office:document-content>`,
  )
  return (await readOds(await zip.build())).sheets[0]!
}

const range = (name: string, target: string, attrs = "") =>
  `<table:database-range table:name="${name}" table:target-range-address="${target}"${attrs}/>`

describe("ODS tables as database ranges", () => {
  it("round-trips name, range, columns and filter buttons beside the sheet filter", async () => {
    const tables: TableDefinition[] = [
      { name: "Sales", range: "A1:B3", columns, showAutoFilter: true },
      { name: "Plain", range: "D1:D2", columns: [{ name: "Column1" }], showAutoFilter: false },
    ]
    const sheet = await roundTrip({ tables, autoFilter: { range: "F1:F3" } })
    expect(sheet.tables).toEqual(tables)
    expect(sheet.autoFilter).toEqual({ range: "F1:F3" })
  })

  it("leaves the total row outside the range, its cells in place", async () => {
    const sheet = await roundTrip({ tables: [{ name: "T", columns, showTotalRow: true }] })
    expect(sheet.tables).toEqual([{ name: "T", range: "A1:B4", columns, showAutoFilter: true }])
    const stated = await roundTrip({
      tables: [{ name: "T", range: "A1:B4", columns, showTotalRow: true }],
    })
    expect(stated.tables![0]!.range).toBe("A1:B3")
    expect(stated.rows[3]).toEqual(["Total", 3])
  })

  it("writes the table's name", async () => {
    const bytes = await writeOds({
      sheets: [{ name: "S", rows, tables: [{ name: "R&D", range: "A1:B3", columns }] }],
    })
    const xml = new TextDecoder().decode(await new ZipReader(bytes).extract("content.xml"))
    expect(xml).toContain('table:name="R&amp;D" table:target-range-address="$S.A1:$S.B3"')
  })

  it.each([
    ["one without a header row", range("T", "S.A1:S.B2", ' table:contains-header="false"')],
    ["one that runs across", range("T", "S.A1:S.B2", ' table:orientation="column"')],
    ["an anonymous one", range("__Anonymous_DB_", "S.A1:S.B2")],
    ["an address that is no range", range("T", "S.nonsense")],
  ])("reads no table from %s", async (_, xml) => {
    expect((await readRanges(xml)).tables).toBeUndefined()
  })

  it("reads each name once and no more columns than the budget", async () => {
    const wide = (name: string) => range(name, "S.A1:S.XFD2")
    const sheet = await readRanges(
      wide("a") + wide("a") + Array.from({ length: 100_000 }, (_, i) => wide(`t${i}`)).join(""),
    )
    expect(sheet.tables!.map((t) => t.name)).toEqual(["a", "t0", "t1", "t2"])
  }, 60_000)
})
