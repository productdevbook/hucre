import { expect, it } from "vitest"
import { XmlError, ZipError } from "../src/errors"
import { parseSharedStrings, parseSharedStringsStream } from "../src/xlsx/shared-strings"
import { readXlsx } from "../src/xlsx/reader"
import { streamXlsxRows } from "../src/xlsx/stream-reader"
import { writeXlsx } from "../src/xlsx/writer"
import { ZipReader, ZipWriter } from "../src/zip"

const enc = new TextEncoder()
function source(bytes: Uint8Array, size = 1) {
  let at = 0
  return new ReadableStream<Uint8Array>({
    pull(c) {
      if (at >= bytes.length) c.close()
      else {
        c.enqueue(bytes.subarray(at, at + size))
        at += size
      }
    },
  })
}

it("reads SST entries split at every UTF-8 byte, including rich text and escapes", async () => {
  const xml =
    '\ufeff<?xml version="1.0"?><x:sst><x:si><x:t>𝄞İ&amp;東京_x000A_</x:t></x:si><x:si><x:r><x:rPr><x:b/></x:rPr><x:t>bold</x:t></x:r><x:r><x:t><![CDATA[<>]]></x:t></x:r></x:si><x:si/><ext><si/></ext></x:sst>'
  // ECMA-376 Part 1 §18.4.9 collects <si> items under <sst>. A single
  // item (§18.4.8) can contain plain text or multiple rich runs (§18.4.4).
  const entries = await parseSharedStringsStream(source(enc.encode(xml)))
  expect(entries).toEqual(["𝄞İ&東京\n", parseSharedStrings(xml)[1], ""])
  expect(entries.map((entry) => (typeof entry === "string" ? { text: entry } : entry))).toEqual(
    parseSharedStrings(xml),
  )
})

it.each(["<sst><si/>", "<sst><si/></sst><open", "<sst><si></sst>"])(
  "rejects incomplete or mismatched SST %s",
  async (xml) => {
    await expect(parseSharedStringsStream(source(enc.encode(xml)))).rejects.toThrow(XmlError)
  },
)

it("cancels the upstream on malformed records", async () => {
  let cancelled = false
  const stream = new ReadableStream<Uint8Array>({
    start(c) {
      c.enqueue(enc.encode("<sst><si></sst>"))
    },
    cancel() {
      cancelled = true
    },
  })
  await expect(parseSharedStringsStream(stream)).rejects.toThrow(XmlError)
  expect(cancelled).toBe(true)
  expect(stream.locked).toBe(false)
})

const path = "xl/sharedStrings.xml"
async function fixture(compress: boolean) {
  const base = await writeXlsx({ sheets: [{ name: "S", rows: [["value"]] }] })
  const entries = await new ZipReader(base).extractAll()
  const zip = new ZipWriter()
  // Before the relationships: the parser cannot yet tell if the part is used.
  zip.add(
    path,
    enc.encode("<sst><si><t>value</t></si>" + "<si><t>unused</t></si>".repeat(10000) + "</sst>"),
    { compress },
  )
  for (const [name, bytes] of entries) if (name !== path) zip.add(name, bytes)
  return zip.build()
}
async function readRows(
  bytes: Uint8Array | ReadableStream<Uint8Array>,
  maxDecompressedBytes?: number,
) {
  const rows = []
  for await (const row of streamXlsxRows(bytes, { maxDecompressedBytes })) rows.push(row.values)
  return rows
}
it.each([true, false])(
  "enforces SST limits in both readers and input modes (compress %s)",
  async (compress) => {
    const bytes = await fixture(compress)
    expect(await readRows(source(bytes, 4096))).toEqual([["value"]])
    await expect(readXlsx(bytes, { maxDecompressedBytes: 50000 })).rejects.toThrow(ZipError)
    await expect(readRows(bytes, 50000)).rejects.toThrow(ZipError)
    await expect(readRows(source(bytes, 4096), 50000)).rejects.toThrow(ZipError)
  },
)

it("keeps checking the central-directory CRC before publishing shared strings", async () => {
  const bytes = await fixture(true)
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const central = view.getUint32(bytes.length - 6, true)
  view.setUint32(central + 16, 42, true)
  await expect(readXlsx(bytes)).rejects.toThrow(/CRC-32 mismatch for xl\/sharedStrings/)
  await expect(readRows(bytes)).rejects.toThrow(/CRC-32 mismatch for xl\/sharedStrings/)
})

it("ignores an unused malformed SST and resolves a non-standard part on fallback", async () => {
  const zip = new ZipWriter()
  const original = await writeXlsx({ sheets: [{ name: "S", rows: [["actual"]] }] })
  const parts = await new ZipReader(original).extractAll()
  zip.add(path, enc.encode("<sst><si>unused"))
  for (const [name, bytes] of parts) {
    if (name === "xl/_rels/workbook.xml.rels") {
      const rels = new TextDecoder().decode(bytes).replace("sharedStrings.xml", "unusual.xml")
      zip.add(name, enc.encode(rels))
    } else {
      zip.add(name === path ? "xl/unusual.xml" : name, bytes)
    }
  }
  expect(await readRows(source(await zip.build(), 17))).toEqual([["actual"]])
})

it("checks local shared string CRC before yielding from sequential archives", async () => {
  const bytes = await fixture(true)
  new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).setUint32(14, 42, true)
  const stream = source(bytes, 4096)
  await expect(readRows(stream)).rejects.toThrow(/CRC-32 mismatch for xl\/sharedStrings/)
  expect(stream.locked).toBe(false)
})
