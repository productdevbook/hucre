import { describe, expect, it } from "vitest"
import { readOds } from "../src/ods/reader"
import { writeOds } from "../src/ods/writer"
import { readXlsx } from "../src/xlsx/reader"
import { writeXlsx } from "../src/xlsx/writer"
import { toWriteOptions } from "../src/write-model"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"
import type { DataValidation, WriteSheet } from "../src/_types"

const VALIDATIONS: DataValidation[] = [
  { type: "list", values: ["a", 'say "hi"'], allowBlank: true, range: "A1:A10" },
  { type: "list", formula1: "$A$1:$A$3", range: "B2" },
  {
    type: "whole",
    operator: "between",
    formula1: "1",
    formula2: "10",
    range: "C1:D2",
    showInputMessage: true,
    inputTitle: "Count",
    inputMessage: "One to ten\n<whole> & only",
    showErrorMessage: true,
    errorTitle: "No",
    errorMessage: "Out of range",
    errorStyle: "warning",
  },
  { type: "decimal", operator: "greaterThanOrEqual", formula1: "1.5", range: "E1" },
  { type: "date", operator: "lessThan", formula1: "DATE(2030,1,1)", range: "F1:F3 H5" },
  { type: "textLength", operator: "notBetween", formula1: "2", formula2: "4", range: "G1" },
  { type: "textLength", operator: "lessThanOrEqual", formula1: "8", range: "G2" },
  { type: "custom", formula1: 'AND(ISNUMBER(I3),I3<>"a,b;c")', range: "I3:I1048576" },
  { type: "none", showInputMessage: true, inputMessage: "note", range: "K20:L21" },
]

const sheets: WriteSheet[] = [
  { name: "My Sheet", rows: [["a", "b", 3]], dataValidations: VALIDATIONS },
]

const content = async (bytes: Uint8Array) =>
  new TextDecoder().decode(await new ZipReader(bytes).extract("content.xml"))

async function fixture(body: string) {
  const zip = new ZipWriter()
  const add = (path: string, text: string) => zip.add(path, new TextEncoder().encode(text))
  add("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
  add(
    "content.xml",
    '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0">' +
      `<office:body><office:spreadsheet>${body}</office:spreadsheet></office:body></office:document-content>`,
  )
  return zip.build()
}

const declare = (condition: string, base = "S.A1", name = "v") =>
  `<table:content-validations><table:content-validation table:name="${name}" table:condition="${condition}" table:base-cell-address="${base}"/></table:content-validations>`

describe("ODS data validation", () => {
  it("round trips every type, with messages, through ODS and XLSX", async () => {
    const bytes = await writeOds({ sheets })
    const book = await readOds(bytes)
    expect(book.sheets[0]!.dataValidations).toEqual(VALIDATIONS)
    expect(book.sheets[0]!.rows[0]!.slice(0, 3)).toEqual(["a", "b", 3])

    const xlsx = await readXlsx(await writeXlsx(toWriteOptions(book)))
    expect(xlsx.sheets[0]!.dataValidations!.map((dv) => dv.range)).toEqual(
      VALIDATIONS.map((dv) => dv.range),
    )
  })

  it("writes the OpenFormula conditions and keeps a million rows compressed", async () => {
    const xml = await content(await writeOds({ sheets }))
    for (const condition of [
      'of:cell-content-is-in-list("a";"say ""hi""")',
      "of:cell-content-is-in-list([.$A$1:.$A$3])",
      "of:cell-content-is-whole-number() and cell-content-is-between(1,10)",
      "of:cell-content-is-decimal-number() and cell-content()&gt;=1.5",
      "of:cell-content-text-length-is-not-between(2,4)",
      "of:cell-content-text-length()&lt;=8",
      'of:is-true-formula(AND(ISNUMBER([.I3]);[.I3]&lt;&gt;"a,b;c"))',
    ]) {
      expect(xml.replaceAll("&quot;", '"')).toContain(condition)
    }
    expect(xml.length).toBeLessThan(10_000)
  })

  it("rebuilds areas from repeated cells and rows", async () => {
    const cell = 'table:content-validation-name="v"'
    const bytes = await fixture(
      declare("of:cell-content()=1", "S.B1") +
        `<table:table table:name="S"><table:table-row table:number-rows-repeated="1048576">` +
        `<table:table-cell/><table:table-cell ${cell} table:number-columns-repeated="3"/></table:table-row></table:table>`,
    )
    expect((await readOds(bytes, { maxRows: 1 })).sheets[0]!.dataValidations).toBeUndefined()
    const whole = await fixture(
      declare("of:cell-content-is-whole-number() and cell-content()=1", "S.B1") +
        `<table:table table:name="S"><table:table-row table:number-rows-repeated="1e12">` +
        `<table:table-cell/><table:table-cell ${cell} table:number-columns-repeated="1e12"/></table:table-row></table:table>`,
    )
    expect((await readOds(whole)).sheets[0]!.dataValidations).toEqual([
      { type: "whole", operator: "equal", formula1: "1", allowBlank: true, range: "B1:XFD1048576" },
    ])
  })

  it("moves relative references onto the first cell of the area", async () => {
    const bytes = await fixture(
      declare("of:is-true-formula([.A1]&gt;[.$B$1])", "S.A1") +
        '<table:table table:name="S"><table:table-row/><table:table-row><table:table-cell/>' +
        '<table:table-cell table:content-validation-name="v"/></table:table-row></table:table>',
    )
    expect((await readOds(bytes)).sheets[0]!.dataValidations).toEqual([
      { type: "custom", formula1: "B2>$B$1", allowBlank: true, range: "B2" },
    ])
  })

  it("writes what Excel leaves implicit and skips what is not a range", async () => {
    const bytes = await writeOds({
      sheets: [
        {
          name: "S",
          dataValidations: [
            { type: "list", formula1: '"x,y"', range: "A:A" },
            { type: "whole", formula1: "1", formula2: "2", range: "2:3" },
            { type: "decimal", formula1: "5", range: "B1" },
            { type: "time", operator: "equal", formula1: "0.5", range: "$C$1", errorTitle: "t" },
            { type: "date", range: "D1", inputTitle: "only a title", errorStyle: "information" },
            { type: "list", range: "E1" },
            { type: "none", range: "F1" },
            { type: "custom", formula1: "1", range: "nonsense B5:A1 " },
          ],
        },
      ],
    })
    const found = (await readOds(bytes)).sheets[0]!.dataValidations!
    expect(found).toEqual([
      { type: "list", values: ["x", "y"], range: "A1:A1048576" },
      // The earlier rules win where areas overlap.
      { type: "whole", operator: "between", formula1: "1", formula2: "2", range: "B2:XFD3" },
      { type: "decimal", operator: "between", formula1: "5", formula2: "5", range: "B1" },
      { type: "time", operator: "equal", formula1: "0.5", range: "C1", errorTitle: "t" },
      { type: "none", range: "D1", inputTitle: "only a title", errorStyle: "information" },
      { type: "none", range: "E1" },
      { type: "none", range: "F1" },
    ])
  })

  it("reads conditions as other producers spell them", async () => {
    const read = async (condition: string, base?: string) => {
      const declaration = declare(condition, base ?? "")
      const bytes = await fixture(
        (base === undefined
          ? declaration.replace(' table:base-cell-address=""', "")
          : declaration) +
          '<table:table table:name="S"><table:table-row><table:table-cell table:content-validation-name="v"/></table:table-row></table:table>',
      )
      return (await readOds(bytes)).sheets[0]!.dataValidations?.[0]
    }
    const rest = { allowBlank: true, range: "A1" }
    expect(await read("")).toEqual({ type: "none", ...rest })
    expect(await read("oooc:cell-content-text-length()!=3")).toEqual({
      type: "textLength",
      operator: "notEqual",
      formula1: "3",
      ...rest,
    })
    expect(
      await read("of:cell-content-is-time() and cell-content-is-not-between(0.25;0.5)"),
    ).toEqual({ type: "time", operator: "notBetween", formula1: "0.25", formula2: "0.5", ...rest })
    // Written against B2, so relative references move up and left, or off the sheet.
    expect(await read("of:is-true-formula([.B2]+[.$C3]+[.D$4]+[.A1])", "S.B2")).toEqual({
      type: "custom",
      formula1: "A1+$C2+C$4+#REF!",
      ...rest,
    })
    for (const condition of [
      "of:cell-content-is-date() and cell-content-is-between(1)",
      "of:cell-content-is-date() and cell-content()?1",
      "of:cell-content()=1",
    ]) {
      expect(await read(condition)).toBeUndefined()
    }
  })

  it("drops a condition it cannot express", async () => {
    for (const condition of ["of:something-else()", "of:cell-content-is-date() and nothing"]) {
      const bytes = await fixture(
        declare(condition) +
          '<table:table table:name="S"><table:table-row><table:table-cell table:content-validation-name="v"/></table:table-row></table:table>',
      )
      expect((await readOds(bytes)).sheets[0]!.dataValidations).toBeUndefined()
    }
  })
})

const validationsOf = async (bytes: Uint8Array) => (await readOds(bytes)).sheets[0]!.dataValidations

describe("the cell a relative validation formula is written against", () => {
  it("stays the top-left of the first area, whatever order the areas lie in", async () => {
    const dataValidations: DataValidation[] = [
      { type: "custom", range: "C5:C6 A1:A2", formula1: "A5>0" },
    ]
    const bytes = await writeOds({ sheets: [{ name: "S", rows: [], dataValidations }] })
    expect(await validationsOf(bytes)).toEqual(dataValidations)
  })

  const area = '<table:table-cell table:content-validation-name="v"/>'
  const table = (rows: string) => `<table:table table:name="S">${rows}</table:table>`
  const read = async (base: string, formula: string) =>
    validationsOf(
      await fixture(
        declare(`of:is-true-formula(${formula})`, base) +
          table(`<table:table-row table:number-rows-repeated="2">${area}</table:table-row>`),
      ),
    )

  it.each([
    ["S.A3", "[.A3]&gt;0", "A1>0"],
    ["S.B3", "[.B3]+[.$B3]+[.B$3]+[.$B$3]&gt;0", "A1+$B1+A$3+$B$3>0"],
    ["S.A2", "SUM([.B:.B])+SUM([.$2:.3])&gt;0", "SUM(B:B)+SUM($2:2)>0"],
    ["S.B5", "[.B5]&gt;[.A1]", "A1>#REF!"],
  ])("moves references written against %s", async (base, ods, excel) => {
    expect((await read(base, ods))![0]).toMatchObject({ range: "A1:A2", formula1: excel })
  })
})

describe("merged cells", () => {
  it.each(["A1:B2", "B1", "A1:A4", "A2:C2"])("keep the validation over %s", async (range) => {
    const bytes = await writeOds({
      sheets: [
        {
          name: "S",
          rows: [["x"]],
          merges: [{ startRow: 0, startCol: 0, endRow: 1, endCol: 1 }],
          dataValidations: [{ type: "list", values: ["a"], range }],
        },
      ],
    })
    expect((await validationsOf(bytes))![0]!.range).toBe(range)
  })
})

describe("view state that cannot be parsed", () => {
  it.each(["", '<?xml version="1.0"?>', "<a><b></a>", "<a>"])("ignores %j", async (settings) => {
    const source = new ZipReader(await writeOds({ sheets: [{ name: "S", rows: [[1]] }] }))
    const zip = new ZipWriter()
    for (const path of source.entries()) {
      const bytes =
        path === "settings.xml" ? new TextEncoder().encode(settings) : await source.extract(path)
      zip.add(path, bytes)
    }
    if (!source.entries().includes("settings.xml")) {
      zip.add("settings.xml", new TextEncoder().encode(settings))
    }
    expect((await readOds(await zip.build())).sheets[0]!.rows).toEqual([[1]])
  })
})

describe("hostile formula text is read and written in linear time", () => {
  const n = 100_000
  const shapes: Array<[string, string]> = [
    ["braces", "{".repeat(n)],
    ["quotes inside an array", "{" + '"'.repeat(n)],
    ["apostrophes inside a reference", "[" + "'".repeat(n)],
    ["quotes", '"'.repeat(n + 1)],
    ["apostrophes", "'".repeat(n + 1)],
    ["intersections", "1" + "!".repeat(n)],
    ["intersecting references", "[.A1]!".repeat(n) + "[.A1]"],
    ["numbers run together", "1.".repeat(n)],
    ["brackets", "[".repeat(n)],
  ]
  const xmlText = (text: string) => text.replaceAll('"', "&quot;")

  it.each(shapes)(
    "%s",
    async (_, text) => {
      const started = performance.now()
      const bytes = await fixture(
        declare(`of:is-true-formula(${xmlText(text)})`) +
          `<table:table table:name="S"><table:table-row><table:table-cell table:content-validation-name="v" table:formula="of:=${xmlText(text)}"/></table:table-row></table:table>`,
      )
      await readOds(bytes)
      await writeOds({
        sheets: [
          {
            name: "S",
            rows: [[1]],
            cells: new Map([["0,0", { formula: text }]]),
            dataValidations: [{ type: "custom", formula1: text, range: "A1" }],
          },
        ],
      })
      expect(performance.now() - started).toBeLessThan(10_000)
    },
    20_000,
  )
})
