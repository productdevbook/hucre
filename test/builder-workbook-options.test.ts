import { describe, expect, it } from "vitest"
import { WorkbookBuilder } from "../src/builder"
import { readXlsx } from "../src/xlsx/reader"
import { BufferedZipReader } from "../src/zip/reader"

const PNG = Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])

describe("builder options reach the workbook", () => {
  it("writes names, protection, inline strings, images and charts", async () => {
    const bytes = await WorkbookBuilder.create()
      .namedRanges([{ name: "Total", range: "S!$B$1:$B$2" }])
      .protect({ lockStructure: true })
      .stringMode("inline")
      .addSheet("S")
      .rows([
        ["a", 1],
        ["b", 2],
      ])
      .image({ data: PNG, type: "png", anchor: { from: { row: 4, col: 0 } } })
      .chart({
        type: "column",
        series: [{ values: "B1:B2" }],
        anchor: { from: { row: 4, col: 3 } },
      })
      .build()

    const workbook = await readXlsx(bytes)
    expect(workbook.namedRanges).toEqual([{ name: "Total", range: "S!$B$1:$B$2" }])
    expect(workbook.workbookProtection?.lockStructure).toBe(true)
    expect(workbook.sheets[0]!.rows).toEqual([
      ["a", 1],
      ["b", 2],
    ])
    expect(workbook.sheets[0]!.images?.[0]?.data).toEqual(PNG)
    expect(workbook.sheets[0]!.charts?.[0]?.kinds).toEqual(["bar"])
    expect(new BufferedZipReader(bytes).has("xl/sharedStrings.xml")).toBe(false)
  })

  it("encrypts the output", async () => {
    const bytes = await WorkbookBuilder.create()
      .encrypt({ password: "secret", spinCount: 1000 })
      .addSheet("S")
      .row(["hidden"])
      .build()

    await expect(readXlsx(bytes)).rejects.toThrow()
    expect((await readXlsx(bytes, { password: "secret" })).sheets[0]!.rows).toEqual([["hidden"]])
  })

  it("embeds a VBA project", async () => {
    const project = Uint8Array.from([0xd0, 0xcf, 0x11, 0xe0])
    const bytes = await WorkbookBuilder.create().vbaProject(project).addSheet("S").row([1]).build()
    expect(await new BufferedZipReader(bytes).extract("xl/vbaProject.bin")).toEqual(project)
  })
})
