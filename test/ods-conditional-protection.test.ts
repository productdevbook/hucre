import { describe, expect, it } from "vitest"
import { readOds } from "../src/ods/reader"
import { writeOds } from "../src/ods/writer"
import { readXlsx } from "../src/xlsx/reader"
import { writeXlsx } from "../src/xlsx/writer"
import { ZipReader } from "../src/zip/reader"
import type { CellStyle, ConditionalRule, SheetProtection, WriteSheet } from "../src/_types"

const roundTrip = async (sheet: WriteSheet) =>
  (await readOds(await writeOds({ sheets: [sheet] }), { readStyles: true })).sheets[0]!

const content = async (sheet: WriteSheet) =>
  new TextDecoder().decode(
    await new ZipReader(await writeOds({ sheets: [sheet] })).extract("content.xml"),
  )

const style: CellStyle = { font: { bold: true } }

describe("ODS conditional formatting", () => {
  const rules: Array<Omit<ConditionalRule, "priority">> = [
    { type: "cellIs", operator: "greaterThan", formula: "5", style, range: "A1:A9" },
    { type: "cellIs", operator: "between", formula: ["1", "$B$1"], range: "A1:A9" },
    { type: "cellIs", operator: "notBetween", formula: ["B2", "9"], range: "C2:C5 E2:E5" },
    { type: "cellIs", operator: "notEqual", formula: '"a,b"', range: "C2:C5 E2:E5" },
    { type: "expression", formula: "ISODD(B1)", style, range: "B1:B9" },
    { type: "containsText", text: 'a"b', formula: 'NOT(ISERROR(SEARCH("a""b",D1)))', range: "D1" },
    { type: "notContainsText", text: "q", formula: 'ISERROR(SEARCH("q",D1))', range: "D1" },
    { type: "beginsWith", text: "q", formula: 'LEFT(D1,LEN("q"))="q"', range: "D1" },
    { type: "endsWith", text: "q", formula: 'RIGHT(D1,LEN("q"))="q"', range: "D1" },
    { type: "duplicateValues", range: "F1:F9" },
    { type: "uniqueValues", range: "F1:F9" },
    { type: "aboveAverage", range: "H1:H9" },
    { type: "containsBlanks", formula: "LEN(TRIM(I1))=0", range: "I1:I9" },
    { type: "notContainsBlanks", formula: "LEN(TRIM(I1))>0", range: "I1:I9" },
    {
      type: "colorScale",
      colorScale: {
        cfvo: [{ type: "min" }, { type: "percentile", value: "50" }, { type: "max" }],
        colors: ["FFF8696B", "FFFFEB84", "FF63BE7B"],
      },
      range: "K1:K9",
    },
    {
      type: "dataBar",
      dataBar: { cfvo: [{ type: "min" }, { type: "num", value: "$A$1" }], color: "FF638EC6" },
      range: "L1:L9",
    },
    {
      type: "iconSet",
      iconSet: {
        iconSet: "3Arrows",
        cfvo: [
          { type: "percent", value: "0" },
          { type: "percent", value: "33" },
          { type: "percent", value: "67" },
        ],
        showValue: false,
      },
      range: "M1:M9",
    },
  ]
  const conditionalRules = rules.map((rule, i) => ({ ...rule, priority: i + 1 }))

  it("keeps the rules Calc has a condition for", async () => {
    const sheet = await roundTrip({ name: "It's & S", rows: [[1]], conditionalRules })
    expect(sheet.conditionalRules).toEqual(conditionalRules)
  })

  it("leaves out what Calc cannot say", async () => {
    const sheet = await roundTrip({
      name: "S",
      rows: [[1]],
      conditionalRules: [
        { type: "top10", range: "A1", priority: 1 },
        {
          type: "iconSet",
          iconSet: { iconSet: "3Arrows", cfvo: [], reverse: true },
          range: "A1",
          priority: 2,
        },
        { type: "expression", formula: "Table1[x]>0", range: "A1", priority: 3 },
      ],
    })
    expect(sheet.conditionalRules).toBeUndefined()
  })
})

describe("ODS sheet protection", () => {
  const protect = async (protection: SheetProtection) =>
    (await roundTrip({ name: "S", rows: [[1]], protection })).protection

  it("keeps the allowed actions and hashes a password as Excel does", async () => {
    const protection: SheetProtection = {
      sheet: true,
      password: "secret",
      selectLockedCells: false,
      insertRows: true,
      deleteColumns: true,
    }
    expect(await protect(protection)).toEqual({
      sheet: true,
      digest: { hash: "DAA7" },
      selectLockedCells: false,
      insertRows: true,
      deleteColumns: true,
    })
    const xml = await content({ name: "S", rows: [], protection })
    expect(xml).toContain('table:protection-key="2qc="')
  })

  it("protects without a password when the sheet has none", async () => {
    expect(await protect({ sheet: true })).toEqual({ sheet: true })
    expect(await protect({ sheet: false, password: "x" })).toBeUndefined()
  })

  it("never drops a salted digest it cannot convert", async () => {
    const digest = {
      algorithmName: "SHA-512",
      hashValue: btoa("h".repeat(64)),
      saltValue: btoa("s".repeat(16)),
      spinCount: 100000,
    }
    const read = await protect({ sheet: true, digest })
    expect(read!.digest).toEqual({ algorithmName: "SHA-512", hashValue: digest.hashValue })
    const xlsx = await writeXlsx({ sheets: [{ name: "S", rows: [], protection: read }] })
    expect((await readXlsx(xlsx)).sheets[0]!.protection!.digest).toEqual(read!.digest)
  })

  it("keeps Calc's doubled legacy key as it is", async () => {
    const protection: SheetProtection = {
      digest: { algorithmName: "SHA-1(legacy-hash-excel)", hashValue: btoa("k".repeat(20)) },
    }
    const xml = await content({ name: "S", rows: [], protection })
    expect(xml).toContain(
      'loext:protection-key-digest-algorithm-2="http://www.w3.org/2000/09/xmldsig#sha1"',
    )
    expect((await protect(protection))!.digest).toEqual(protection.digest)
  })
})
