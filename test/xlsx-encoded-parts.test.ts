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

it.each([0, 1, 3000])("encodes a worksheet of %i rows as the same document", (count) => {
  const sheet: WriteSheet = {
    name: "S",
    rows: Array.from({ length: count }, (_, i) => [`İ 東京 ${i}`, i, new Date(0)]),
    merges: ["A1:B1"],
  }
  const plain = writeWorksheetXml(sheet, createStylesCollector(), createSharedStrings())
  const encoded = writeWorksheetXml(
    sheet,
    createStylesCollector(),
    createSharedStrings(),
    undefined,
    undefined,
    undefined,
    undefined,
    undefined,
    undefined,
    true,
  )

  expect(encoded.xml).toBe("")
  expect(decode(encoded.xmlParts!)).toBe(plain.xml)
  if (count > 1000) expect(encoded.xmlParts!.length).toBeGreaterThan(3)
})

it("encodes shared strings in pieces as the same document", () => {
  const strings = createSharedStrings()
  for (let i = 0; i < 5000; i++) strings.add(` İ <東京> ${i}`)
  strings.addRich([{ text: "bold", font: { bold: true } }])

  const parts = encodeSharedStrings(strings)
  expect(parts.length).toBeGreaterThan(1)
  expect(decode(parts)).toBe(writeSharedStringsXml(strings))
})
