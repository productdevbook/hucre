import { expect, it } from "vitest"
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
