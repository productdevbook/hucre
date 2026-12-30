import { describe, expect, it } from "vitest"
import { odsFormulaToExcel } from "../src/ods/formula"
import { excelFormulaToOds } from "../src/ods/formula-writer"
import { readOds } from "../src/ods/reader"
import { writeOds, writeOdsStream } from "../src/ods"
import { ZipReader } from "../src/zip/reader"
import type { Cell, DataValidation } from "../src/_types"

// The OpenFormula spellings are the ones LibreOffice 25.8 writes when it saves
// the same Excel formula from an .xlsx as .ods.
const PAIRS: Array<[string, string]> = [
  ["SUM(A1,B1)", "of:=SUM([.A1];[.B1])"],
  ["SUM(A1:B2)", "of:=SUM([.A1:.B2])"],
  ["SUM(A:A)", "of:=SUM([.A:.A])"],
  ["SUM(2:3)", "of:=SUM([.2:.3])"],
  ["SUM($A:$B)", "of:=SUM([.$A:.$B])"],
  ["SUM(Data!A1:B2)", "of:=SUM([$Data.A1:.B2])"],
  ["SUM('My Sheet'!A1)", "of:=SUM([$'My Sheet'.A1])"],
  ["SUM('O''Brien'!$A$1)", "of:=SUM([$'O''Brien'.$A$1])"],
  ["SUM('Data:My Sheet'!A1)", "of:=SUM([$Data.A1:$'My Sheet'.A1])"],
  ["SUM((A1,B1))", "of:=SUM(([.A1]~[.B1]))"],
  ["SUM(A1:B2 B1:C3)", "of:=SUM([.A1:.B2]![.B1:.C3])"],
  ["SUM({1,2;3,4})", "of:=SUM({1;2|3;4})"],
  ['SUM({"a","b;c"})', 'of:=SUM({"a";"b;c"})'],
  ["50%", "of:=50%"],
  ["A1%+2", "of:=[.A1]%+2"],
  ["-A1^2", "of:=-[.A1]^2"],
  ['"a,b;c"&"q""x"', 'of:="a,b;c"&"q""x"'],
  ["#DIV/0!", "of:=#DIV/0!"],
  ["#N/A", "of:=#N/A"],
  ["total+1", "of:=total+1"],
  ["SUM(total,2)", "of:=SUM(total;2)"],
  ["IF(A1>=1,TRUE,FALSE)", "of:=IF([.A1]>=1;TRUE();FALSE())"],
  ["A1<>B1", "of:=[.A1]<>[.B1]"],
  ["IF(A1,,2)", "of:=IF([.A1];;2)"],
  ["SUM((A1:A2,B1):C3)", "of:=SUM(([.A1:.A2]~[.B1]):[.C3])"],
  ["A1:INDEX(B:B,2)", "of:=[.A1]:INDEX([.B:.B];2)"],
  ["SUM( A1 , B1 )", "of:=SUM( [.A1] ; [.B1] )"],
  ["CEILING(A1,B1)", "of:=COM.MICROSOFT.CEILING([.A1];[.B1])"],
  ["CONCAT(A1,B1)", "of:=COM.MICROSOFT.CONCAT([.A1];[.B1])"],
  ["IFS(A1>0,1)", "of:=COM.MICROSOFT.IFS([.A1]>0;1)"],
  ["TDIST(A1,2,1)", "of:=LEGACY.TDIST([.A1];2;1)"],
  ["F.DIST(A1,2,3,TRUE)", "of:=FDIST([.A1];2;3;TRUE())"],
  ["SKEW.P(A1:A3)", "of:=SKEWP([.A1:.A3])"],
  ["FORMULATEXT(A1)", "of:=FORMULA([.A1])"],
  ["LET(_xlpm.x,2,_xlpm.x*3)", "of:=COM.MICROSOFT.LET(_xlpm.x;2;_xlpm.x*3)"],
  ["MYFUNC(A1)", "of:=MYFUNC([.A1])"],
  ["SUM({TRUE,-1.5E+3,#N/A})", "of:=SUM({TRUE;-1.5E+3;#N/A})"],
]

const NO_ODF = [
  "Data!total",
  "Data!#REF!",
  "SUM(Table1[Qty])",
  "[1]Sheet1!A1",
  "A1#",
  "@A1:A3",
  "_xlfn.SINGLE(A1)",
  "_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)(3)",
  "GROUPBY(A1:A2,B1:B2,SUM)",
  "SUM(A1;B1)",
  "A1,B1",
  "SUM(A1",
  "SUM(A1))",
  "{1,A1}",
  '"open',
]

const NO_EXCEL = [
  "of:=CEILING([.A1];[.B1];1)",
  "of:=FLOOR([.A1];1)",
  "of:=ORG.OPENOFFICE.ERRORTYPE([.A1])",
  "of:=ORG.LIBREOFFICE.ROUNDSIG([.A1];2)",
  "of:=['file:///x.ods'#$Sheet1.A1]",
  "of:=[.A1]~[.B1]",
  "of:=[.A]",
  "of:=SUM([.A1]",
  "of:=[.A1]#",
  "of:=$$name",
  "of:={1;[.A1]}",
  "of:=SUM([.A1:.B])",
]

async function formulasOf(cells: Array<Partial<Cell>>, streaming = false): Promise<string[]> {
  const bytes = streaming
    ? new Uint8Array(await new Response(writeOdsStream([cells], { name: "S" })).arrayBuffer())
    : await writeOds({
        sheets: [
          {
            name: "S",
            rows: [cells.map((c) => c.value ?? null)],
            cells: new Map(cells.map((c, i) => [`0,${i}`, c])),
          },
        ],
      })
  const xml = new TextDecoder().decode(await new ZipReader(bytes).extract("content.xml"))
  return xml.match(/<table:table-cell[^>]*?(?:\/>|>.*?<\/table:table-cell>)/g)!
}

describe("formula translation", () => {
  it.each(PAIRS)("%s", (excel, ods) => {
    expect(excelFormulaToOds(excel)).toBe(ods)
    expect(odsFormulaToExcel(ods)).toBe(excel.replaceAll("_xlpm.", ""))
  })

  it.each([
    ["sum(a1:b2)", "of:=sum([.A1:.B2])"],
    ["SUM(Sheet2.A1:B2)", "of:=SUM([$Sheet2.A1:.B2])"],
    ["SUM(Data!A1:Data!B2)", "of:=SUM([$Data.A1:.B2])"],
    ["SUM('Data:My Sheet'!A1:B2)", "of:=SUM([$Data.A1:$'My Sheet'.B2])"],
    ["'Q1.2024'!A1", "of:=[$'Q1.2024'.A1]"],
    ["_xlfn.XLOOKUP(1,A:A,B:B)", "of:=COM.MICROSOFT.XLOOKUP(1;[.A:.A];[.B:.B])"],
    ["_xlfn._xlws.SORT(A1:A3)", "of:=COM.MICROSOFT.SORT([.A1:.A3])"],
    ["LOG10(A1)+ZZZ1", "of:=LOG10([.A1])+ZZZ1"],
    ["(A1) (B1)", "of:=([.A1])!([.B1])"],
  ])("writes %s", (excel, ods) => {
    expect(excelFormulaToOds(excel)).toBe(ods)
  })

  it.each([
    ["of:=[$Sheet2.A1:$Sheet2.B2]", "Sheet2!A1:B2"],
    ["of:=[$'My Sheet'.A1:$Data.B2]", "'My Sheet:Data'!A1:B2"],
    ["of:=[$One.A1:$Two.A1]", "One:Two!A1"],
    ["of:=[.#REF!#REF!]+[$Data.#REF!]", "#REF!+#REF!"],
    ["of:=SUM(([.A1] ~ [.B1]))", "SUM((A1 , B1))"],
    ["of:=[.A1:.B2] ! [.B1:.C3]", "A1:B2 B1:C3"],
    ["of:=SUM([.A1],[.B1])", "SUM(A1,B1)"],
    ["msoxl:=SUM(A1,B1)", "SUM(A1,B1)"],
    ["oooc:=TRUE()", "TRUE"],
  ])("reads %s", (ods, excel) => {
    expect(odsFormulaToExcel(ods)).toBe(excel)
  })

  it.each(NO_ODF)("has no OpenFormula for %s", (excel) => {
    expect(excelFormulaToOds(excel)).toBeUndefined()
  })

  it.each(NO_EXCEL)("has no Excel spelling for %s", (ods) => {
    expect(odsFormulaToExcel(ods)).toBeUndefined()
  })

  it("survives hostile sizes", () => {
    const deep = "(".repeat(100_000) + "1" + ")".repeat(100_000)
    expect(excelFormulaToOds(deep)).toBe(`of:=${deep}`)
    expect(odsFormulaToExcel(`of:=${deep}`)).toBe(deep)
    const wide = Array(50_000).fill("A1").join(",")
    expect(excelFormulaToOds(`SUM(${wide})`)!.length).toBeGreaterThan(wide.length)
    for (const text of ["a".repeat(100_000), "'".repeat(100_000), "[".repeat(100_000)]) {
      excelFormulaToOds(text)
      odsFormulaToExcel(text)
    }
  })
})

describe("a formula ODF cannot express keeps its cached value", () => {
  const cells = [
    { formula: "SUM(Table1[Qty])", formulaResult: 6 },
    { formula: "A1+1", value: 7 },
  ]

  it.each([false, true])("streaming: %s", async (streaming) => {
    const given = streaming
      ? cells.map((c) => ({ ...c, value: c.formulaResult ?? c.value }))
      : cells
    const [first, second] = await formulasOf(given, streaming)
    expect(first).not.toContain("table:formula")
    expect(first).toContain('office:value="6"')
    expect(second).toContain('table:formula="of:=[.A1]+1"')
  })

  it("reads an untranslatable formula as its value", async () => {
    const bytes = await writeOds({
      sheets: [{ name: "S", rows: [[3]], cells: new Map([["0,0", { formula: "ZZ_MARK()" }]]) }],
    })
    const zip = new ZipReader(bytes)
    const xml = new TextDecoder().decode(await zip.extract("content.xml"))
    const { ZipWriter } = await import("../src/zip/writer")
    const out = new ZipWriter()
    for (const path of zip.entries()) {
      out.add(
        path,
        path === "content.xml"
          ? new TextEncoder().encode(xml.replace("ZZ_MARK()", "ORG.OPENOFFICE.ROT13(1)"))
          : await zip.extract(path),
      )
    }
    const sheet = (await readOds(await out.build())).sheets[0]!
    expect(sheet.rows[0]).toEqual([3])
    expect(sheet.cells?.get("0,0")?.formula).toBeUndefined()
  })

  it("drops a validation whose formula cannot be expressed", async () => {
    const dataValidations: DataValidation[] = [
      { type: "custom", formula1: "SUM(Table1[Qty])>0", range: "A1" },
      { type: "whole", operator: "greaterThan", formula1: "B1", range: "A2" },
    ]
    const bytes = await writeOds({ sheets: [{ name: "S", rows: [[1], [2]], dataValidations }] })
    const sheet = (await readOds(bytes)).sheets[0]!
    expect(sheet.dataValidations?.map((dv) => dv.range)).toEqual(["A2"])
  })
})
