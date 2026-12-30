import { describe, expect, it } from "vitest"
import { readOds } from "../src/ods/reader"
import { streamOdsRows } from "../src/ods/stream"
import { writeOds } from "../src/ods/writer"
import { OdsStreamWriter } from "../src/ods/incremental-writer"
import { writeOdsStream } from "../src/ods/stream-writer"
import { readXlsx } from "../src/xlsx/reader"
import { writeXlsx } from "../src/xlsx/writer"
import { toWriteOptions } from "../src/write-model"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"

const NS = [
  ["office", "urn:oasis:names:tc:opendocument:xmlns:office:1.0"],
  ["table", "urn:oasis:names:tc:opendocument:xmlns:table:1.0"],
  ["text", "urn:oasis:names:tc:opendocument:xmlns:text:1.0"],
  ["style", "urn:oasis:names:tc:opendocument:xmlns:style:1.0"],
  ["number", "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0"],
]
  .map(([prefix, uri]) => `xmlns:${prefix}="${uri}"`)
  .join(" ")

const part = (name: string) => `<number:${name} number:style="long"/>`
const timeStyle = (cell: string, data: string, parts: string[], elapsed = false) =>
  `<number:time-style style:name="${data}"${elapsed ? ' number:truncate-on-overflow="false"' : ""}>` +
  parts.map(part).join("<number:text>:</number:text>") +
  `</number:time-style><style:style style:name="${cell}" style:family="table-cell" style:data-style-name="${data}"/>`

async function ods(cells: Array<[value: string, style?: string]>, automatic = "") {
  const zip = new ZipWriter()
  const add = (path: string, text: string) => zip.add(path, new TextEncoder().encode(text))
  add("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
  const row = cells
    .map(
      ([value, style]) =>
        `<table:table-cell${style ? ` table:style-name="${style}"` : ""} office:value-type="time" office:time-value="${value}"/>`,
    )
    .join("")
  add(
    "content.xml",
    `<office:document-content ${NS}><office:automatic-styles>${automatic}</office:automatic-styles>` +
      `<office:body><office:spreadsheet><table:table table:name="S"><table:table-row>${row}</table:table-row></table:table></office:spreadsheet></office:body></office:document-content>`,
  )
  return zip.build()
}

const content = async (bytes: Uint8Array) =>
  new TextDecoder().decode(await new ZipReader(bytes).extract("content.xml"))
const timeValues = async (bytes: Uint8Array) =>
  [...(await content(bytes)).matchAll(/office:time-value="([^"]*)"/g)].map((m) => m[1])
const streamed = async (bytes: Uint8Array) => {
  const rows = []
  for await (const row of streamOdsRows(bytes)) rows.push(row.values)
  return rows
}

// Excel serials 0.5, 1.5, -0.25, 61 and 1.5 s past midnight.
const VALUES = ["PT12H00M00S", "PT36H", "-PT06H00M00S", "P61D", "PT00H00M01.5S"]
const DATES = [
  "1899-12-31T12:00:00.000Z",
  "1900-01-01T12:00:00.000Z",
  "1899-12-30T18:00:00.000Z",
  "1900-03-01T00:00:00.000Z",
  "1899-12-31T00:00:01.500Z",
].map((text) => new Date(text))

describe("ODS time cells", () => {
  it("reads durations as XLSX holds them, in both readers", async () => {
    const bytes = await ods(VALUES.map((value) => [value]))
    expect((await readOds(bytes)).sheets[0]!.rows).toEqual([DATES])
    expect(await streamed(bytes)).toEqual([DATES])
  })

  it("leaves what has no fixed length, or no bounded value, as text", async () => {
    const odd = ["P1Y", "P", "PT", "noon", `PT${"9".repeat(30)}H`, `PT${"0".repeat(60)}1H`]
    const bytes = await ods(odd.map((value) => [value]))
    expect((await readOds(bytes)).sheets[0]!.rows).toEqual([odd])
    expect(await streamed(bytes)).toEqual([odd])
  })

  it("converts to XLSX with the serial and the format, and back to time cells", async () => {
    const bytes = await ods(
      [
        ["PT12H30M00S", "clock"],
        ["PT36H00M00S", "span"],
        ["-PT06H00M00S", "span"],
      ],
      timeStyle("clock", "N1", ["hours", "minutes", "seconds"]) +
        timeStyle("span", "N2", ["hours", "minutes"], true),
    )
    const book = await readOds(bytes, { readStyles: true })
    const xlsx = await writeXlsx(toWriteOptions(book))
    const read = await readXlsx(xlsx, { readStyles: true, dates: "serial" })
    expect(read.sheets[0]!.rows).toEqual([[0.5208333333, 1.5, -0.25]])
    expect([0, 1, 2].map((c) => read.sheets[0]!.cells!.get(`0,${c}`)!.style!.numFmt)).toEqual([
      "hh:mm:ss",
      "[hh]:mm",
      "[hh]:mm",
    ])

    const back = await writeOds(toWriteOptions(await readXlsx(xlsx, { readStyles: true })))
    expect(await timeValues(back)).toEqual(["PT12H30M00S", "PT36H00M00S", "-PT06H00M00S"])
    expect((await readOds(back, { readStyles: true })).sheets[0]!.cells!.get("0,1")!.style).toEqual(
      {
        numFmt: "[hh]:mm",
      },
    )
  })

  it("writes a time of day as a time cell without styles, from every writer", async () => {
    const noon = DATES[0]!
    const day = new Date("2026-03-04T12:00:00Z")
    const incremental = new OdsStreamWriter()
    incremental.addRow([noon, day])
    const documents = [
      await writeOds({ sheets: [{ name: "S", rows: [[noon, day]] }] }),
      await incremental.finish(),
      new Uint8Array(await new Response(writeOdsStream([[noon, day]])).arrayBuffer()),
    ]
    for (const bytes of documents) {
      expect(await timeValues(bytes)).toEqual(["PT12H00M00S"])
      // Every prefix in use has to be declared; hucre's own parser does not mind.
      expect(await content(bytes)).toContain("xmlns:number=")
      expect((await readOds(bytes)).sheets[0]!.rows).toEqual([[noon, day]])
      expect(
        (await readOds(bytes, { readStyles: true })).sheets[0]!.cells!.get("0,0")!.style,
      ).toEqual({ numFmt: "hh:mm:ss" })
    }
  })

  it("writes elapsed formats and negative clock times as time cells", async () => {
    const serial = (text: string) => new Date(text)
    const bytes = await writeOds({
      sheets: [
        {
          name: "S",
          rows: [[serial("2026-03-04T00:00:00Z"), DATES[2]!, DATES[0]!]],
          cells: new Map([
            ["0,0", { style: { numFmt: "[h]:mm" } }],
            ["0,1", { style: { numFmt: "h:mm" } }],
            ["0,2", { style: { numFmt: "General", font: { bold: true } } }],
          ]),
        },
      ],
    })
    expect(await timeValues(bytes)).toHaveLength(3)
    expect((await timeValues(bytes)).slice(1)).toEqual(["-PT06H00M00S", "PT12H00M00S"])
  })

  it("keeps a full date shown with a clock format as a date", async () => {
    const bytes = await writeOds({
      sheets: [
        {
          name: "S",
          rows: [[new Date("2026-03-04T12:00:00Z")]],
          cells: new Map([["0,0", { style: { numFmt: "h:mm" } }]]),
        },
      ],
    })
    expect(await content(bytes)).toContain('office:date-value="2026-03-04T12:00:00"')
  })
})
