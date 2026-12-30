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

const texts = (width: number, count: number) =>
  Array.from(
    { length: count },
    () =>
      `<table:table-row>${Array.from({ length: width }, (_, i) => `<table:table-cell office:value-type="string"><text:p>h${i}</text:p></table:table-cell>`).join("")}</table:table-row>`,
  ).join("")

async function readRanges(ranges: string, body = texts(4, 3)) {
  const ns = ["office", "table", "text"]
    .map((n) => `xmlns:${n}="urn:oasis:names:tc:opendocument:xmlns:${n}:1.0"`)
    .join(" ")
  const zip = new ZipWriter()
  const add = (path: string, text: string) => zip.add(path, new TextEncoder().encode(text))
  add("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
  add(
    "content.xml",
    `<office:document-content ${ns}><office:body><office:spreadsheet><table:table table:name="S">${body}</table:table><table:database-ranges>${ranges}</table:database-ranges></office:spreadsheet></office:body></office:document-content>`,
  )
  return (await readOds(await zip.build())).sheets[0]!
}

const range = (name: string, target: string, attrs = "") =>
  `<table:database-range table:name="${name}" table:target-range-address="${target}"${attrs}/>`

describe("ODS tables as database ranges", () => {
  it("round-trips name, range, columns and filter buttons beside the sheet filter", async () => {
    const tables: TableDefinition[] = [
      { name: "Sales", range: "A1:B3", columns, showAutoFilter: true },
      { name: "Plain", range: "D1:D2", columns: [{ name: "Note" }], showAutoFilter: false },
    ]
    const sheet = await roundTrip({
      rows: [
        ["Item", "Qty", null, "Note"],
        ["a", 1],
      ],
      tables,
      autoFilter: { range: "F1:F3" },
    })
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
    const wide = (name: string, i: number) => range(name, `S.A${2 * i + 1}:S.XFD${2 * i + 2}`)
    const sheet = await readRanges(
      wide("a", 0) +
        wide("a", 1) +
        Array.from({ length: 100_000 }, (_, i) => wide(`t_${i}`, i + 2)).join(""),
      texts(16_384, 12),
    )
    expect(sheet.tables!.map((t) => t.name)).toEqual(["a", "t_0", "t_1", "t_2"])
  }, 60_000)
})

describe("ODS ranges that are no valid XLSX table", () => {
  const buttons = ' table:display-filter-buttons="true"'
  const names = async (ranges: string) => (await readRanges(ranges)).tables?.map((t) => t.name)

  it("skips a table that overlaps an earlier one", async () => {
    expect(await names(range("One", "S.A1:S.B3") + range("Two", "S.B1:S.B3"))).toEqual(["One"])
  })

  it("compares names without case", async () => {
    expect(await names(range("Data", "S.A1:S.A2") + range("data", "S.C1:S.C2"))).toEqual(["Data"])
  })

  it.each(["my table", "1st", "A1", "xfd1048576", "R1C1", "c", "a-b", "x".repeat(256)])(
    "reads no table named %s",
    async (name) => {
      expect(await names(range(name, "S.A1:S.B2"))).toBeUndefined()
    },
  )

  it("reads no table that takes a defined name", async () => {
    const bytes = await writeOds({
      sheets: [{ name: "S", rows, tables: [{ name: "Data", range: "A1:B3", columns }] }],
      namedRanges: [{ name: "DATA", range: "S!$D$1" }],
    })
    expect((await readOds(bytes)).sheets[0]!.tables).toBeUndefined()
  })

  it("keeps a header-only or otherwise rejected range with buttons as the filter", async () => {
    const sheet = await readRanges(range("T", "S.A1:S.B1", buttons))
    expect(sheet.tables).toBeUndefined()
    expect(sheet.autoFilter).toEqual({ range: "A1:B1" })
    expect((await readRanges(range("T", "S.A1:S.B1"))).autoFilter).toBeUndefined()
  })

  it("reads no table over merged cells", async () => {
    const sheet = await roundTrip({
      tables: [{ name: "T", range: "A1:B3", columns }],
      merges: [{ startRow: 1, startCol: 0, endRow: 1, endCol: 1 }],
    })
    expect(sheet.tables).toBeUndefined()
    expect(sheet.autoFilter).toEqual({ range: "A1:B3" })
  })

  it("lets the table take the buttons of a sheet filter on its cells", async () => {
    const sheet = await roundTrip({
      tables: [{ name: "T", range: "A1:B3", columns, showAutoFilter: false }],
      autoFilter: { range: "A1:B3" },
    })
    expect(sheet.tables![0]!.showAutoFilter).toBe(true)
    expect(sheet.autoFilter).toBeUndefined()
  })

  it("keeps a sheet filter with criteria over a table on its cells", async () => {
    const autoFilter = { range: "A1:B3", columns: [{ colIndex: 0, filters: ["a"] }] }
    const sheet = await roundTrip({
      tables: [{ name: "T", range: "A1:B3", columns }],
      autoFilter,
    })
    expect(sheet.tables).toBeUndefined()
    expect(sheet.autoFilter).toEqual(autoFilter)
  })

  it.each([
    ["repeated", ["a", "A"]],
    ["numeric", ["a", 2024]],
    ["empty", [null, "a"]],
    ["dated", ["a", new Date(Date.UTC(2024, 0, 1))]],
  ])("reads no table under a %s header and leaves its cells alone", async (_, header) => {
    const sheet = await roundTrip({
      rows: [header, [1, 2]],
      tables: [{ name: "T", range: "A1:B2", columns: [] }],
    })
    expect(sheet.tables).toBeUndefined()
    expect(sheet.autoFilter).toEqual({ range: "A1:B2" })
    expect(sheet.rows[0]!.map((v) => v ?? null)).toEqual(header)
  })
})
