import { describe, expect, it } from "vitest"
import { readXlsx } from "../src/xlsx/reader"
import { writeXlsx } from "../src/xlsx/writer"
import { openXlsx, saveXlsx } from "../src/xlsx/roundtrip"

// The README round trip passes no options. saveXlsx rebuilds styles.xml
// from the cells, so openXlsx has to read styles by default or every
// format in the file is dropped on save.

describe("openXlsx -> saveXlsx with no options", () => {
  it("keeps cell styles", async () => {
    const input = await writeXlsx({
      sheets: [
        {
          name: "S",
          rows: [["Title", 1234.5]],
          cells: new Map([
            ["0,0", { value: "Title", style: { font: { bold: true } } }],
            ["0,1", { value: 1234.5, style: { numFmt: '#,##0.00 "EUR"' } }],
          ]),
        },
      ],
    })

    const out = await saveXlsx(await openXlsx(input))
    const cells = (await readXlsx(out, { readStyles: true })).sheets[0].cells!

    expect(cells.get("0,0")?.style?.font?.bold).toBe(true)
    expect(cells.get("0,1")?.style?.numFmt).toBe('#,##0.00 "EUR"')
  })
})
