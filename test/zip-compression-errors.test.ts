import { expect, it, vi } from "vitest"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"

it.each(["transform", "flush"])(
  "falls back cleanly if native compression fails during %s",
  async (phase) => {
    const failure = vi.fn(() => {
      throw new TypeError("Native compression failed")
    })
    class BrokenCompressor extends TransformStream<Uint8Array, Uint8Array> {
      constructor() {
        super({ [phase]: failure })
      }
    }

    vi.stubGlobal("CompressionStream", BrokenCompressor)
    try {
      const input = new TextEncoder().encode("spreadsheet".repeat(256))
      const zip = new ZipWriter()
      zip.add("data", input)
      const result = await zip.build()
      expect(failure).toHaveBeenCalledOnce()
      expect(await new ZipReader(result).extract("data")).toEqual(input)
      // Let the runtime report any unhandled write/close promise rejections.
      await new Promise((resolve) => setTimeout(resolve, 0))
    } finally {
      vi.unstubAllGlobals()
    }
  },
)
