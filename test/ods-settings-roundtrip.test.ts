import { describe, expect, it } from "vitest"
import { readOds } from "../src/ods/reader"
import { OdsStreamWriter } from "../src/ods/incremental-writer"
import { writeOds } from "../src/ods/writer"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"
import type { AutoFilterColumn, ConditionalRule, PageSetup, WriteSheet } from "../src/_types"

const NS = [
  ["office", "office"],
  ["table", "table"],
  ["text", "text"],
  ["style", "style"],
  ["draw", "drawing"],
]
  .map(([prefix, name]) => `xmlns:${prefix}="urn:oasis:names:tc:opendocument:xmlns:${name}:1.0"`)
  .concat(
    'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"',
    'xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"',
    'xmlns:xlink="http://www.w3.org/1999/xlink"',
    'xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"',
    'xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"',
  )
  .join(" ")

async function readHandMade(body: string, automatic = "", styles = "") {
  const zip = new ZipWriter()
  const add = (path: string, text: string) => zip.add(path, new TextEncoder().encode(text))
  add("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
  add(
    "content.xml",
    `<office:document-content ${NS}><office:automatic-styles>${automatic}</office:automatic-styles><office:body><office:spreadsheet>${body}</office:spreadsheet></office:body></office:document-content>`,
  )
  if (styles) add("styles.xml", `<office:document-styles ${NS}>${styles}</office:document-styles>`)
  add("Pictures/a.png", "png")
  return readOds(await zip.build())
}

const row =
  '<table:table-row><table:table-cell office:value-type="float" office:value="1"/></table:table-row>'
const table = (rest: string, attrs = "") =>
  `<table:table table:name="S"${attrs}>${row}${rest}</table:table>`

const written = async (sheet: Partial<WriteSheet>) => {
  const bytes = await writeOds({ sheets: [{ name: "S", rows: [[1]], ...sheet }] })
  return {
    bytes,
    sheet: (await readOds(bytes)).sheets[0]!,
    xml: new TextDecoder().decode(await new ZipReader(bytes).extract("content.xml")),
  }
}

describe("conditional formats, each kind", () => {
  const rule = (over: Partial<ConditionalRule>): ConditionalRule =>
    ({ type: "expression", range: "A1:A3", priority: 1, ...over }) as ConditionalRule

  it.each<Partial<ConditionalRule>>([
    { type: "endsWith", text: 'x"y' },
    { type: "containsBlanks" },
    { type: "notContainsBlanks" },
    { type: "cellIs", operator: "notBetween", formula: ["1", "2"] },
    { type: "cellIs", operator: "lessThanOrEqual", formula: "1" },
    { type: "uniqueValues" },
  ])("round-trips $type $operator", async (over) => {
    const read = (await written({ conditionalRules: [rule(over)] })).sheet.conditionalRules!
    expect(read).toHaveLength(1)
    expect(read[0]).toMatchObject(over)
  })

  it.each<[string, Partial<ConditionalRule>]>([
    ["a comparison without a value", { type: "cellIs", operator: "equal" }],
    ["a comparison without an operator", { type: "cellIs", formula: "1" }],
    ["between with one bound", { type: "cellIs", operator: "between", formula: "1" }],
    ["a text rule without text", { type: "containsText" }],
    [
      "a reversed icon set",
      { type: "iconSet", iconSet: { iconSet: "3Arrows", reverse: true, cfvo: [] } },
    ],
    [
      "an icon set with a formula threshold without a formula",
      {
        type: "iconSet",
        iconSet: { iconSet: "3Arrows", cfvo: [{ type: "formula" as "num" }] },
      },
    ],
    ["a range that is not cells", { formula: "TRUE", range: "nonsense" }],
  ])("writes nothing for %s", async (_, over) => {
    expect((await written({ conditionalRules: [rule(over)] })).xml).not.toContain(
      "conditional-format",
    )
  })

  const formats = (conditions: string, range = "S.A1:S.A3") =>
    table(
      `<calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="${range}">${conditions}</calcext:conditional-format></calcext:conditional-formats>`,
    )
  const condition = (value: string) => `<calcext:condition calcext:value="${value}"/>`

  it.each([
    "between(1)",
    "between(,2)",
    "formula-is()",
    "contains-text(x)",
    "made-up(&quot;x&quot;)",
    "&gt;",
    "top-elements(3)",
    "",
  ])("reads no rule from the condition %j", async (value) => {
    const { sheets } = await readHandMade(formats(condition(value)))
    expect(sheets[0]!.conditionalRules).toBeUndefined()
  })

  it("reads rules that state no base cell, style or colour", async () => {
    const entry = (tag: string, type: string) =>
      `<calcext:${tag} calcext:type="${type}" calcext:value="5"/>`
    const { sheets } = await readHandMade(
      formats(
        condition("formula-is([.B1])") +
          `<calcext:color-scale>${entry("color-scale-entry", "minimum")}${entry("color-scale-entry", "unknown")}</calcext:color-scale>` +
          `<calcext:data-bar>${entry("formatting-entry", "maximum")}</calcext:data-bar>` +
          `<calcext:icon-set>${entry("formatting-entry", "percent")}</calcext:icon-set>` +
          "<calcext:date-is/>",
      ),
    )
    expect(sheets[0]!.conditionalRules).toEqual(
      [
        { type: "expression", formula: "B1" },
        {
          type: "colorScale",
          colorScale: {
            cfvo: [{ type: "min" }, { type: "num", value: "5" }],
            colors: ["FF000000", "FF000000"],
          },
        },
        { type: "dataBar", dataBar: { cfvo: [{ type: "max" }], color: "FF000000" } },
        {
          type: "iconSet",
          iconSet: { iconSet: "3Arrows", cfvo: [{ type: "percent", value: "5" }] },
        },
      ].map((read, i) => ({ ...read, priority: i + 1, range: "A1:A3" })),
    )
  })

  it("ignores a format that names no range", async () => {
    const body = table(
      `<calcext:conditional-formats><calcext:conditional-format>${condition("duplicate")}</calcext:conditional-format></calcext:conditional-formats>`,
    )
    expect((await readHandMade(body)).sheets[0]!.conditionalRules).toBeUndefined()
  })
})

describe("auto filter criteria", () => {
  const filtered = async (column: Omit<AutoFilterColumn, "colIndex">) =>
    (await written({ autoFilter: { range: "A1:B3", columns: [{ colIndex: 0, ...column }] } })).sheet
      .autoFilter!.columns

  it.each<Omit<AutoFilterColumn, "colIndex">>([
    { top10: { val: 5 } },
    { top10: { val: 5, bottom: true, percent: true } },
    { filters: ["a"], blank: true },
    { blank: true },
    {
      custom: {
        and: true,
        conditions: [
          { operator: "greaterThan", value: "1" },
          { operator: "lessThan", value: "9" },
        ],
      },
    },
  ])("round-trips %j", async (column) => {
    expect(await filtered(column)).toEqual([{ colIndex: 0, ...column }])
  })

  it("leaves a column of date groups unfiltered", async () => {
    expect(await filtered({ dateGroups: [{ grouping: "year", year: 2026 }] })).toBeUndefined()
  })

  const fromFile = async (
    filter: string,
    attrs = ' table:display-filter-buttons="true"',
    target = "S.A1:S.B3",
  ) =>
    (
      await readHandMade(
        table("") +
          `<table:database-ranges><table:database-range table:target-range-address="${target}"${attrs}><table:filter>${filter}</table:filter></table:database-range></table:database-ranges>`,
      )
    ).sheets[0]!.autoFilter

  const test = (operator: string, value = "1", items = "") =>
    `<table:filter-condition table:field-number="0" table:operator="${operator}" table:value="${value}">${items}</table:filter-condition>`
  const items = '<table:filter-set-item table:value="a"/><table:filter-set-item table:value="b"/>'

  it.each([
    ["a text operator", test("contains")],
    ["a condition that states nothing", '<table:filter-condition table:field-number="0"/>'],
    [
      "a top filter with a second test",
      `<table:filter-and>${test("top values")}${test("=")}</table:filter-and>`,
    ],
    [
      "three comparisons",
      `<table:filter-and>${test("&gt;")}${test("&lt;")}${test("!=")}</table:filter-and>`,
    ],
    ["a list under a comparison", test("!=", "a", items)],
  ])("keeps the range but drops %s", async (_, filter) => {
    expect(await fromFile(filter)).toEqual({ range: "A1:B3" })
  })

  it("takes no filter from a named data area or for an unknown sheet", async () => {
    expect(await fromFile(test("="), "")).toBeUndefined()
    expect(await fromFile(test("="), undefined, "Other.A1:Other.B3")).toBeUndefined()
  })
})

describe("page setup", () => {
  const round = async (pageSetup: PageSetup) => (await written({ pageSetup })).sheet.pageSetup!

  it.each<PageSetup>([
    { paperSize: "a3", orientation: "portrait" },
    { paperSize: "envelopeC5", orientation: "landscape" },
    { paperWidth: "100mm", paperHeight: "190mm", orientation: "landscape" },
    { horizontalCentered: true },
    { verticalCentered: true, pageOrder: "overThenDown", firstPageNumber: 3 },
  ])("round-trips %j", async (setup) => {
    expect(await round(setup)).toMatchObject(setup)
  })

  it("fits to one page in the direction not stated", async () => {
    expect(await round({ fitToPage: true })).toMatchObject({ fitToWidth: 1, fitToHeight: 1 })
  })

  it("names a paper given by its OOXML code and drops an unknown one", async () => {
    expect((await round({ paperSize: 8 as never })).paperSize).toBe("a3")
    expect(
      (await round({ paperSize: 999 as never, showGridLines: true })).paperSize,
    ).toBeUndefined()
  })

  it.each(["2:1", "rows", "$0:$1"])("drops the repeated rows %j", async (printTitlesRow) => {
    const { sheet } = await written({ pageSetup: { printTitlesRow } })
    expect(sheet.pageSetup?.printTitlesRow).toBeUndefined()
  })

  it.each(["even", "first"] as const)("keeps a header that only %s pages show", async (kind) => {
    const headerFooter =
      kind === "even"
        ? { differentOddEven: true, evenHeader: "&Cx", evenFooter: "&Cy" }
        : { differentFirst: true, firstHeader: "&Cx", firstFooter: "&Cy" }
    expect((await written({ headerFooter })).sheet.headerFooter).toEqual(headerFooter)
  })

  const fromStyles = async (layout: string, master: string, columns = "") => {
    const automatic =
      '<style:style style:name="ta" style:family="table" style:master-page-name="m"/>'
    const styles = `<office:automatic-styles><style:page-layout style:name="p">${layout}</style:page-layout></office:automatic-styles><office:master-styles><style:master-page style:name="m" style:page-layout-name="p">${master}</style:master-page></office:master-styles>`
    const body = table("", ' table:style-name="ta"').replace(row, columns + row)
    return (await readHandMade(body, automatic, styles)).sheets[0]!
  }

  it("reads header text given without regions, and its fields", async () => {
    const sheet = await fromStyles(
      "",
      '<style:header><text:p>a<text:tab/><text:s text:c="2"/><text:file-name text:display="path"/><text:sheet-name/><text:unknown/></text:p></style:header><style:footer style:display="false"><text:p>no</text:p></style:footer>',
    )
    expect(sheet.headerFooter).toEqual({ oddHeader: "&Ca\t  &Z&A" })
  })

  it("reads a layout that states little", async () => {
    const sheet = await fromStyles(
      '<style:page-layout-properties fo:margin-top="2.54cm" fo:margin-left="nonsense" style:scale-to-Y="2"/>',
      "<style:header><text:p>h</text:p></style:header>",
    )
    expect(sheet.pageSetup).toEqual({
      margins: { top: 1 },
      fitToPage: true,
      fitToWidth: 0,
      fitToHeight: 2,
    })
  })
})

describe("protection keys", () => {
  const protectedBy = async (attrs: string) =>
    (await readHandMade(table("", ` table:protected="true"${attrs}`))).sheets[0]!.protection

  it("takes SHA-1 where no algorithm is named, and keeps one it does not know by name", async () => {
    expect(await protectedBy(' table:protection-key="abcd"')).toEqual({
      sheet: true,
      digest: { algorithmName: "SHA-1", hashValue: "abcd" },
    })
    const uri = "urn:ecma-376:MD4"
    const read = await protectedBy(
      ` table:protection-key="abcd" table:protection-key-digest-algorithm="${uri}"`,
    )
    expect(read!.digest).toEqual({ algorithmName: "MD4", hashValue: "abcd" })
    expect((await written({ protection: read })).xml).toContain(uri)
  })

  it("writes a digest that names no algorithm as a key nothing opens", async () => {
    const { xml } = await written({ protection: { sheet: true, digest: { hashValue: "abcd" } } })
    expect(xml).toContain('table:protection-key-digest-algorithm="urn:ecma-376:"')
  })
})

describe("pictures", () => {
  const png = new Uint8Array([137, 80, 78, 71])

  it("gives a picture without a size the XLSX writer's, and skips one outside the grid", async () => {
    const at = (row: number, col: number) => ({
      data: png,
      type: "png" as const,
      anchor: { from: { row, col } },
    })
    const { sheet } = await written({ images: [at(0, 0), at(-1, 0), at(0, 20000)] })
    expect(sheet.images).toEqual([{ ...at(0, 0), width: 640, height: 480 }])
  })

  it("reads lengths it cannot measure as none", async () => {
    const frame = (size: string) =>
      `<draw:frame svg:width="${size}" svg:x="${size}"><draw:image xlink:href="Pictures/a.png"/></draw:frame>`
    const body = table("").replace(
      'office:value="1"/>',
      `office:value="1">${frame("wide")}${frame("xxpt")}<draw:frame><draw:image/></draw:frame></table:table-cell>`,
    )
    const { sheets } = await readHandMade(body)
    expect(sheets[0]!.images).toHaveLength(2)
    for (const image of sheets[0]!.images!) {
      expect(image.width).toBeUndefined()
      expect(image.anchor).toEqual({ from: { row: 0, col: 0 } })
    }
  })
})

describe("the incremental writer", () => {
  const read = async (writer: OdsStreamWriter) => (await readOds(await writer.finish())).sheets[0]!

  it("writes headers, objects by key and empty rows", async () => {
    const writer = new OdsStreamWriter({
      columns: [{ header: "a", key: "a" }, { key: "b" }, {}],
    })
    writer.addObject({ a: 1, b: null })
    writer.addRow([])
    writer.addObject({ a: 2 })
    expect((await read(writer)).rows).toEqual([["a"], [1], [], [2]])
  })

  it("writes a sheet that was given columns but no rows, or nothing at all", async () => {
    expect((await read(new OdsStreamWriter({ columns: [{ width: 20 }] }))).rows).toEqual([])
    expect((await read(new OdsStreamWriter())).rows).toEqual([])
  })
})
