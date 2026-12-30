import { expect, it } from "vitest"
import { validatePackage } from "./_xlsx-package"
import { openXlsx, saveXlsx } from "../src/xlsx/roundtrip"
import { writeXlsx } from "../src/xlsx/writer"
import { createStylesCollector } from "../src/xlsx/styles-writer"
import {
  createSharedStrings,
  encodeSharedStrings,
  writeSharedStringsXml,
  writeWorksheetXml,
} from "../src/xlsx/worksheet-writer"
import type { WriteSheet } from "../src/_types"

function decode(parts: Uint8Array[]): string {
  const decoder = new TextDecoder()
  return parts.map((part) => decoder.decode(part, { stream: true })).join("") + decoder.decode()
}

it.each([0, 1, 3000])("encodes a worksheet of %i rows in pieces", (count) => {
  const sheet: WriteSheet = {
    name: "S",
    rows: Array.from({ length: count }, (_, i) => [`İ 東京 ${i}`, i, new Date(0)]),
    merges: ["A1:B1"],
  }
  const result = writeWorksheetXml(sheet, createStylesCollector(), createSharedStrings())

  expect(decode(result.xmlParts)).toBe(result.xml)
  expect(result.xml.match(/<row /g)?.length ?? 0).toBe(count)
  expect(decode(result.xmlParts.slice(-1))).toBe("</worksheet>")
  if (count > 1000) expect(result.xmlParts.length).toBeGreaterThan(4)
})

it("encodes shared strings in pieces as the same document", () => {
  const strings = createSharedStrings()
  for (let i = 0; i < 5000; i++) strings.add(` İ <東京> ${i}`)
  strings.addRich([{ text: "bold", font: { bold: true } }])

  const parts = encodeSharedStrings(strings)
  expect(parts.length).toBeGreaterThan(1)
  expect(decode(parts)).toBe(writeSharedStringsXml(strings))
})

it("saves a preserved drawing into a worksheet encoded in pieces", async () => {
  const input = await writeXlsx({
    sheets: [
      {
        name: "S",
        rows: Array.from({ length: 3000 }, (_, i) => [`İ 東京 ${i}`, i]),
        pageSetup: { orientation: "landscape" },
        charts: [
          { type: "column", series: [{ values: "B1:B3" }], anchor: { from: { row: 1, col: 3 } } },
        ],
      },
    ],
  })
  const zip = await validatePackage(await saveXlsx(await openXlsx(input)))
  const xml = new TextDecoder().decode(await zip.extract("xl/worksheets/sheet1.xml"))

  expect(xml.match(/<drawing /g)).toHaveLength(1)
  expect(xml.indexOf("<drawing ")).toBeGreaterThan(xml.indexOf("<pageSetup "))
  expect(xml.match(/<row /g)).toHaveLength(3000)
})
