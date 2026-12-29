import { readdirSync, readFileSync } from "node:fs"
import { join } from "node:path"
import { fileURLToPath } from "node:url"
import { crc32 as nativeCrc32 } from "node:zlib"
import { expect, it } from "vitest"
import { streamOdsRows, streamXlsxRows } from "../src/index"
import { crc32 } from "../src/zip/deflate"

// Split the archive itself, including ZIP headers and compressed payloads.
// Worksheet-level chunk tests start after these boundaries have disappeared.
const root = fileURLToPath(new URL("./fixtures/", import.meta.url))
const fixtures = readdirSync(root, { recursive: true, encoding: "utf8" }).filter((name) =>
  /\.(xlsx|ods)$/.test(name),
)

it.each(fixtures)(
  "streams the same rows from sequential and buffered input for %s",
  async (name) => {
    const data = new Uint8Array(readFileSync(join(root, name)))
    expect(crc32(data)).toBe(nativeCrc32(data))
    const rows = name.endsWith(".ods") ? streamOdsRows : streamXlsxRows
    const expected = await Array.fromAsync(rows(data))
    for (const size of [37, 4096]) {
      let offset = 0
      const input = new ReadableStream<Uint8Array>({
        pull(controller) {
          if (offset >= data.length) return controller.close()
          controller.enqueue(data.subarray(offset, offset + size))
          offset += size
        },
      })
      expect(await Array.fromAsync(rows(input)), `chunk size ${size}`).toEqual(expected)
      expect(input.locked).toBe(false)
    }
  },
)
