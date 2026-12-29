import { expect, it, vi } from "vitest"
import { ZipReader } from "../src/zip/reader"
import { ZipStreamReader } from "../src/zip/stream-reader"
import { ZipWriter } from "../src/zip/writer"
import { ZipError } from "../src/errors"

vi.mock("../src/zip/capability", async (original) => ({
  ...(await original<typeof import("../src/zip/capability")>()),
  canInflateRaw: () => false,
}))

it("uses the same fallback for immediate, deferred and seekable ZIP streams", async () => {
  const zip = new ZipWriter()
  const text = "İzmir & 東京".repeat(90000)
  const data = new TextEncoder().encode(text)
  zip.add("strings", data)
  const bytes = await zip.build()
  expect(bytes.length).toBeLessThan(data.length)
  const seekable = new ZipReader(bytes)
  expect(await new Response(seekable.extractStream("strings", { verifyCrc: true })).text()).toBe(
    text,
  )
  for (const defer of [false, true]) {
    const reader = new ZipStreamReader(new Response(bytes.slice()).body!)
    try {
      const entry = (await reader.nextEntry())!
      const stream = defer ? (await reader.deferEntry(entry))() : reader.entryStream(entry)
      expect(await new Response(stream).text()).toBe(text)
    } finally {
      await reader.close()
    }
  }
  expect(() => new ZipReader(bytes, 4096).extractStream("strings")).toThrow(ZipError)
})
