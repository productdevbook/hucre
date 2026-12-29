import { expect, it } from "vitest"
import { readXlsx } from "../src/xlsx/reader"
import { writeXlsx } from "../src/xlsx/writer"
import { streamXlsxRows } from "../src/xlsx/stream-reader"
import { writeXlsxStream, XlsxStreamWriter } from "../src/xlsx/stream-writer"

it("uses the same reversed range for the grid, sparse cells, links and stream", async () => {
  const bytes = await writeXlsx({
    sheets: [
      {
        name: "S",
        rows: [
          [0, 1, 2],
          [3, 4, 5],
          [6, 7, 8],
        ],
        cells: new Map([
          ["1,1", { hyperlink: { target: "https://inside.example" } }],
          ["0,0", { hyperlink: { target: "https://outside.example" } }],
        ]),
      },
    ],
  })
  const range = "C3:B2"
  const grid = (await readXlsx(bytes, { range })).sheets[0]
  const sparse = (await readXlsx(bytes, { range, sparse: true })).sheets[0]
  const streamed = await Array.fromAsync(streamXlsxRows(bytes, { range }))
  expect(streamed).toEqual([
    { index: 1, values: [null, 4, 5] },
    { index: 2, values: [null, 7, 8] },
  ])
  expect(grid.rows.slice(1)).toEqual(streamed.map((row) => row.values))
  expect([...sparse.cells!.keys()]).toEqual(["1,1", "1,2", "2,1", "2,2"])
  expect(sparse.cells!.get("1,1")!.hyperlink?.target).toBe("https://inside.example")
  expect(grid.cells?.has("0,0")).toBe(false)
})

it.each(["1900", "1904"] as const)(
  "preserves unformatted cached dates in all writers (%s)",
  async (dateSystem) => {
    const date = new Date("2025-01-03T00:00:00Z")
    const formula = "DATE(2025,1,3)"
    const row = [
      { formula, value: date },
      { formula, value: date, style: { numFmt: "0" } },
    ]
    const opts = { name: "S", dateSystem }
    const batch = await writeXlsx({
      dateSystem,
      sheets: [
        {
          name: "S",
          cells: new Map([
            ["0,0", { formula, formulaResult: date }],
            ["0,1", { formula, formulaResult: date, style: { numFmt: "0" } }],
          ]),
        },
      ],
    })
    const streamed = new Uint8Array(await new Response(writeXlsxStream([row], opts)).arrayBuffer())
    const writer = new XlsxStreamWriter(opts)
    writer.addRow(row)
    const serial = dateSystem === "1900" ? 45660 : 44198
    for (const bytes of [batch, streamed, await writer.finish()]) {
      const sheet = (await readXlsx(bytes, { sparse: true })).sheets[0]
      expect(sheet.cells!.get("0,0")!.formulaResult).toEqual(date)
      expect(sheet.cells!.get("0,1")!.formulaResult).toBe(serial)
      const rows = await Array.fromAsync(streamXlsxRows(bytes))
      expect(rows[0].values).toEqual([date, serial])
      const raw = (await readXlsx(bytes, { dates: "serial" })).sheets[0]
      expect(raw.rows[0]).toEqual([serial, serial])
    }
  },
)

it("keeps accounting underlines in both inline and shared rich text", async () => {
  const richText = [
    { text: "debit", font: { underline: "singleAccounting" as const } },
    { text: "credit", font: { underline: "doubleAccounting" as const } },
  ]
  for (const stringMode of ["shared", "inline"] as const) {
    const bytes = await writeXlsx({
      stringMode,
      sheets: [{ name: "S", cells: new Map([["0,0", { richText }]]) }],
    })
    const sheet = (await readXlsx(bytes, { sparse: true })).sheets[0]
    expect(sheet.cells!.get("0,0")!.richText).toEqual(richText)
  }
})
