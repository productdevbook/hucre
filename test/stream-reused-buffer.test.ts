import { describe, expect, it } from "vitest"
import { ZipStreamReader } from "../src/zip/stream-reader"
import { ZipReader, ZipWriter } from "../src/zip"
import { streamXlsxRows } from "../src/xlsx/stream-reader"
import { writeXlsx } from "../src/xlsx/writer"

function reusing(bytes: Uint8Array, size: number) {
  const buffer = new Uint8Array(size)
  let at = 0
  return new ReadableStream<Uint8Array>(
    {
      pull(controller) {
        if (at >= bytes.length) return controller.close()
        const chunk = bytes.subarray(at, at + size)
        buffer.set(chunk)
        at += chunk.length
        controller.enqueue(buffer.subarray(0, chunk.length))
      },
    },
    { highWaterMark: 0 },
  )
}

async function reordered(rows: string[][], first: string, compress = true) {
  const parts = await new ZipReader(await writeXlsx({ sheets: [{ name: "S", rows }] })).extractAll()
  const zip = new ZipWriter()
  zip.add(first, parts.get(first)!, { compress })
  for (const [path, bytes] of parts) if (path !== first) zip.add(path, bytes, { compress })
  return zip.build()
}

describe("a source that reuses its chunk buffer", () => {
  const rows = Array.from({ length: 3000 }, (_, i) => [`name ${i}`, `code ${(i * 7919) % 3000}`])

  it.each([
    ["deferred shared strings", "xl/sharedStrings.xml", true],
    ["a buffered fallback", "xl/worksheets/sheet1.xml", true],
    ["stored entries", "xl/sharedStrings.xml", false],
  ])("reads %s", async (_, first, compress) => {
    const bytes = await reordered(rows, first, compress)
    for (const size of [7, 2048, 1 << 20]) {
      const read: unknown[] = []
      for await (const row of streamXlsxRows(reusing(bytes, size))) read.push(row.values)
      expect(read).toEqual(rows)
    }
  })

  it("streams an entry whose compressed bytes span many pulls", async () => {
    const body = new Uint8Array(200_000)
    for (let i = 0, seed = 1; i < body.length; i++) body[i] = seed = (seed * 75) % 65537
    for (const compress of [true, false]) {
      const zip = new ZipWriter()
      zip.add("data.bin", body, { compress })
      const reader = new ZipStreamReader(reusing(await zip.build(), 2048))
      const entry = (await reader.nextEntry())!
      const output = await new Response(reader.entryStream(entry)).arrayBuffer()
      expect(new Uint8Array(output)).toEqual(body)
      await reader.close()
    }
  })
})
