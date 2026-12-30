import { describe, expect, it } from "vitest"
import { readOds } from "../src/ods/reader"
import { writeOds } from "../src/ods/writer"
import type { AutoFilter, HeaderFooter, PageSetup, WriteSheet } from "../src/_types"

const roundTrip = async (sheets: WriteSheet[]) => (await readOds(await writeOds({ sheets }))).sheets

const rows = [
  ["n", "v"],
  ["a", 1],
  ["b", 2],
  ["", 3],
]

describe("ODS auto filter", () => {
  it.each<[string, AutoFilter]>([
    ["no criteria", { range: "A1:B4" }],
    [
      "values and blanks",
      { range: "A1:B4", columns: [{ colIndex: 0, filters: ["a", "b"], blank: true }] },
    ],
    ["blanks", { range: "A1:B4", columns: [{ colIndex: 0, blank: true }] }],
    [
      "two columns",
      {
        range: "A1:B4",
        columns: [
          { colIndex: 0, filters: ["a"], blank: true },
          {
            colIndex: 1,
            custom: {
              and: true,
              conditions: [
                { operator: "greaterThan", value: "0" },
                { operator: "lessThanOrEqual", value: "3" },
              ],
            },
          },
        ],
      },
    ],
    [
      "either of two, and not blank",
      {
        range: "A1:B4",
        columns: [
          {
            colIndex: 0,
            custom: {
              conditions: [
                { operator: "greaterThanOrEqual", value: "b" },
                { operator: "notEqual", value: " " },
              ],
            },
          },
        ],
      },
    ],
    [
      "top ten",
      {
        range: "A1:B4",
        columns: [{ colIndex: 1, top10: { val: 3, bottom: true, percent: true } }],
      },
    ],
  ])("keeps %s", async (_, autoFilter) => {
    const [sheet] = await roundTrip([{ name: "It's a.b & <c>", rows, autoFilter }])
    expect(sheet!.autoFilter).toEqual(autoFilter)
  })

  it("leaves out criteria ODF has no form of", async () => {
    const [sheet] = await roundTrip([
      {
        name: "S",
        rows,
        autoFilter: {
          range: "A1:B4",
          columns: [
            { colIndex: 0, custom: { conditions: [{ operator: "equal", value: "a*" }] } },
            { colIndex: 1, dynamic: { type: "aboveAverage" } },
          ],
        },
      },
    ])
    expect(sheet!.autoFilter).toEqual({ range: "A1:B4" })
  })
})

describe("ODS page setup", () => {
  const pageSetup: PageSetup = {
    paperSize: "a4",
    orientation: "landscape",
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
    margins: { top: 1, bottom: 1, left: 0.5, right: 0.5, header: 0.3, footer: 0.4 },
    printArea: "$A$1:$B$4,$D$1:$E$2",
    printTitlesRow: "$2:$3",
    printTitlesColumn: "$B:$C",
    horizontalCentered: true,
    verticalCentered: true,
    showGridLines: true,
    showRowColHeaders: true,
    firstPageNumber: 3,
    pageOrder: "overThenDown",
  }
  const headerFooter: HeaderFooter = {
    oddHeader: "&LLeft &A&CPage &P of &N&R&D &T",
    oddFooter: "&C&F  && <x>\tmore\nnext",
    evenHeader: "&Ceven",
    firstHeader: "&L&Z",
    differentOddEven: true,
    differentFirst: true,
  }

  it("keeps the setup, the repeated titles and the header fields", async () => {
    const [sheet] = await roundTrip([{ name: "My & S", rows, pageSetup, headerFooter }])
    expect(sheet!.pageSetup).toEqual(pageSetup)
    expect(sheet!.headerFooter).toEqual(headerFooter)
    expect(sheet!.rows).toHaveLength(4)
  })

  it("keeps a custom paper size and a scale", async () => {
    const setup: PageSetup = {
      paperWidth: "100mm",
      paperHeight: "150mm",
      orientation: "portrait",
      scale: 60,
      margins: { top: 0.75, bottom: 0.75, left: 0.7, right: 0.7 },
    }
    const [sheet] = await roundTrip([{ name: "S", rows: [[1]], pageSetup: setup }])
    expect(sheet!.pageSetup).toEqual(setup)
    expect(sheet!.headerFooter).toBeUndefined()
  })

  it("drops font codes rather than printing them", async () => {
    const [sheet] = await roundTrip([
      { name: "S", rows: [[1]], headerFooter: { oddHeader: '&C&"Arial,Bold"&12&KFF0000&Bx' } },
    ])
    expect(sheet!.headerFooter!.oddHeader).toBe("&Cx")
  })

  it("repeats titles beyond the data without writing the gap row by row", async () => {
    const pageSetup: PageSetup = { printTitlesRow: "$100000:$1000000", printTitlesColumn: "$D:$D" }
    const bytes = await writeOds({ sheets: [{ name: "S", rows: [[1]], pageSetup }] })
    expect(bytes.length).toBeLessThan(5000)
    const [sheet] = (await readOds(bytes)).sheets
    expect(sheet!.pageSetup).toMatchObject(pageSetup)
    expect(sheet!.rows).toEqual([[1]])
  })
})
