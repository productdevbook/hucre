import { describe, expect, it } from "vitest"
import { readOds } from "../src/ods/reader"
import { writeOds } from "../src/ods/writer"
import { readXlsx } from "../src/xlsx/reader"
import { writeXlsx } from "../src/xlsx/writer"
import { ZipReader } from "../src/zip/reader"
import type { ConditionalRule, WriteSheet } from "../src/_types"

const roundTrip = async (sheet: WriteSheet) =>
  (await readOds(await writeOds({ sheets: [sheet] }))).sheets[0]!

const content = async (sheet: WriteSheet) =>
  new TextDecoder().decode(
    await new ZipReader(await writeOds({ sheets: [sheet] })).extract("content.xml"),
  )

const expression = (range: string, priority: number): ConditionalRule => ({
  type: "expression",
  formula: "TRUE",
  range,
  priority,
})

describe("conditional formats from review", () => {
  it('writes a threshold typed "formula", as an XLSX file holds it', async () => {
    const rule = {
      type: "colorScale",
      priority: 1,
      range: "A1:A2",
      colorScale: {
        cfvo: [{ type: "formula", value: "$A$1" }, { type: "max" }],
        colors: ["FFFF0000", "FF00FF00"],
      },
    } as unknown as ConditionalRule
    const xlsx = await writeXlsx({ sheets: [{ name: "S", rows: [[1]], conditionalRules: [rule] }] })
    const sheets = (await readXlsx(xlsx)).sheets as WriteSheet[]
    const read = await roundTrip(sheets[0]!)
    expect(read.conditionalRules![0]!.colorScale!.cfvo[0]).toEqual({ type: "num", value: "$A$1" })
  })

  it("drops a rule whose threshold has no translation", async () => {
    const sheet = await roundTrip({
      name: "S",
      rows: [[1]],
      conditionalRules: [
        {
          type: "dataBar",
          priority: 1,
          range: "A1",
          dataBar: { cfvo: [{ type: "num", value: "Table1[x]" }], color: "FF000000" },
        },
      ],
    })
    expect(sheet.conditionalRules).toBeUndefined()
  })

  it("orders overlapping ranges by priority", async () => {
    const [first, second, third] = [
      expression("B1:B5", 1),
      expression("A1:B5", 2),
      expression("B1:B5", 3),
    ]
    const sheet = await roundTrip({
      name: "S",
      rows: [[1]],
      conditionalRules: [third!, second!, first!],
    })
    expect(sheet.conditionalRules).toEqual([first, second, third])
  })

  it("writes whole columns and rows as the cells they cover", async () => {
    const sheet = await roundTrip({
      name: "S",
      rows: [[1]],
      conditionalRules: [expression("B:C", 1), expression("$2:$3", 2)],
      autoFilter: { range: "A:B" },
      pageSetup: { printArea: "$A:$D" },
      dataValidations: [{ type: "list", values: ["a"], range: "B:B" }],
    })
    expect(sheet.conditionalRules!.map((rule) => rule.range)).toEqual(["B1:C1048576", "A2:XFD3"])
    expect(sheet.autoFilter).toEqual({ range: "A1:B1048576" })
    expect(sheet.pageSetup!.printArea).toBe("$A$1:$D$1048576")
    expect(sheet.dataValidations![0]!.range).toBe("B1:B1048576")
  })

  it("does not throw on a filter operator it does not know", async () => {
    const column = { colIndex: 0, custom: { conditions: [{ operator: "like", value: "a" }] } }
    const xml = await content({
      name: "S",
      rows: [[1]],
      autoFilter: { range: "A1", columns: [column as never] },
    })
    expect(xml).not.toContain("table:filter-condition")
  })
})
