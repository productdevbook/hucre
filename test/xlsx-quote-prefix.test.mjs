import { readFileSync } from "node:fs"
import { expect, it } from "vitest"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"
import { openXlsx, saveXlsx } from "../src/xlsx/roundtrip"
import { writeXlsxStream, XlsxStreamWriter } from "../src/xlsx/stream-writer"
import { createStylesCollector } from "../src/xlsx/styles-writer"

// ECMA-376 Part 1 §18.8.45. The corpus contains explicit false flags
// only. Flip A1's flag on an openpyxl workbook without editing cell text.
it.each(["1", "true"])("keeps quotePrefix=%s on a styled cell through an edit", async (flag) => {
  const zip = new ZipReader(
    readFileSync(new URL("./fixtures/openpyxl-styled.xlsx", import.meta.url)),
  )
  const out = new ZipWriter()
  for (const path of zip.entries()) {
    let bytes = await zip.extract(path)
    if (path === "xl/styles.xml") {
      const xml = new TextDecoder().decode(bytes)
      bytes = new TextEncoder().encode(
        xml.replace(/(<xf [^>]*fontId="1"[^>]*quotePrefix=")0"/, `$1${flag}"`),
      )
    }
    out.add(path, bytes)
  }
  const book = await openXlsx(await out.build())
  const sheet = book.sheets[0]
  expect(sheet.rows[0][0]).toBe("bold")
  expect(sheet.cells.get("0,0").style.quotePrefix).toBe(true)
  expect(sheet.cells.get("0,1").style.quotePrefix).toBeUndefined()
  sheet.rows[0][0] = "00123"
  const saved = await saveXlsx(book)
  const xml = new TextDecoder().decode(await new ZipReader(saved).extract("xl/styles.xml"))
  expect(xml.match(/quotePrefix="(?:1|true)"/g)).toHaveLength(1)
  const reopened = (await openXlsx(saved)).sheets[0]
  expect(reopened.rows[0][0]).toBe("00123")
  expect(reopened.cells.get("0,0").style).toMatchObject({ quotePrefix: true, font: { bold: true } })
})

it("distinguishes a quote-only style from the default and snapshots the flag", () => {
  const styles = createStylesCollector()
  const style = { quotePrefix: true }
  const index = styles.addStyle(style)
  expect(index).not.toBe(0)
  style.quotePrefix = false
  expect(styles.addStyle(style)).toBe(0)
  expect(styles.addStyle({ quotePrefix: true })).toBe(index)
  expect(styles.toXml().match(/quotePrefix="(?:1|true)"/g)).toHaveLength(1)
})

it("keeps quoted and plain strings distinct in both streaming writers", async () => {
  const row = [{ value: "=1+1", style: { quotePrefix: true } }, "=1+1"]
  const writer = new XlsxStreamWriter({ name: "S" })
  writer.addRow(row)
  const stream = writeXlsxStream([row], { name: "S" })
  for (const bytes of [
    await writer.finish(),
    new Uint8Array(await new Response(stream).arrayBuffer()),
  ]) {
    const sheet = (await openXlsx(bytes)).sheets[0]
    expect(sheet.rows[0]).toEqual(["=1+1", "=1+1"])
    expect(sheet.cells.get("0,0")?.style?.quotePrefix).toBe(true)
    expect(sheet.cells.get("0,1")?.style?.quotePrefix).toBeUndefined()
  }
})
