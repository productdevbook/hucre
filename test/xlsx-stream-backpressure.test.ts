import { describe, expect, it } from "vitest"
import { writeXlsx } from "../src/xlsx/writer"
import { streamXlsxRows } from "../src/xlsx/stream-reader"
import type { CellValue } from "../src/_types"

// ═══════════════════════════════════════════════════════════════════════
// The parser stops pulling when the consumer is behind (#668).
//
// `streamXlsxRows` pushed every parsed row onto an unbounded queue, so a
// consumer slower than the parser — a database insert, a network write —
// had the whole sheet in memory as `StreamRow`s. The queue is now bounded
// and the source is not read while it is full.
// ═══════════════════════════════════════════════════════════════════════

const ROWS = 100_000

function sheetRows(count: number): CellValue[][] {
  let seed = 1
  const next = (): number => {
    seed = (seed * 1103515245 + 12345) % 2147483648
    return seed
  }
  return Array.from({ length: count }, (_, i) => [i, next() / 1000, next() / 7, next() / 13])
}

async function workbookBytes(count: number): Promise<Uint8Array> {
  return writeXlsx({ sheets: [{ name: "S", rows: sheetRows(count) }] })
}

function countingStream(
  data: Uint8Array,
  chunkSize: number,
): { stream: ReadableStream<Uint8Array>; pulled: () => number } {
  let offset = 0
  return {
    pulled: () => offset,
    stream: new ReadableStream<Uint8Array>({
      pull(controller) {
        if (offset >= data.length) {
          controller.close()
          return
        }
        const end = Math.min(offset + chunkSize, data.length)
        controller.enqueue(data.slice(offset, end))
        offset = end
      },
    }),
  }
}

describe("streamXlsxRows backpressure", () => {
  it("does not read the whole source while the consumer is idle", async () => {
    const bytes = await workbookBytes(ROWS)
    const { stream, pulled } = countingStream(bytes, 16 * 1024)

    const rows = streamXlsxRows(stream)[Symbol.asyncIterator]()
    const first = await rows.next()
    await new Promise<void>((r) => setTimeout(r, 300))
    const readWhileIdle = pulled()
    await rows.return?.(undefined)

    expect(first.value?.index).toBe(0)
    expect(readWhileIdle).toBeLessThan(bytes.length / 2)
  })

  it("still yields every row, in order, to a slow consumer", async () => {
    const bytes = await workbookBytes(5000)
    const indexes: number[] = []

    for await (const row of streamXlsxRows(countingStream(bytes, 4096).stream)) {
      indexes.push(row.index)
      if (row.index % 1000 === 0) await new Promise<void>((r) => setTimeout(r, 5))
    }

    expect(indexes).toEqual(Array.from({ length: 5000 }, (_, i) => i))
  })

  it("lets go of a paused parser when the consumer stops early", async () => {
    const bytes = await workbookBytes(ROWS)

    const seen: number[] = []
    for await (const row of streamXlsxRows(bytes)) {
      seen.push(row.index)
      if (seen.length === 3) break
    }

    expect(seen).toEqual([0, 1, 2])
  })
})
