import { describe, expect, it } from "vitest"
import { readInputToUint8Array } from "../src/_input"
import { streamOdsRows } from "../src/ods/stream"
import { writeOds } from "../src/ods/writer"
import { parseSaxStream } from "../src/xml/parser"
import { streamXlsxRows } from "../src/xlsx/stream-reader"
import { writeXlsx } from "../src/xlsx/writer"

function teed(bytes: Uint8Array) {
  let at = 0
  let cancelled = false
  const source = new ReadableStream<Uint8Array>({
    pull(controller) {
      if (at >= bytes.length) controller.close()
      else controller.enqueue(bytes.subarray(at, (at += 64)))
    },
    cancel() {
      cancelled = true
    },
  })
  const [preview, sibling] = source.tee()
  return { preview, sibling, cancelled: () => cancelled }
}

const settled = <T>(promise: Promise<T>) =>
  Promise.race([
    promise,
    new Promise<"pending">((resolve) => setTimeout(() => resolve("pending"), 500)),
  ])

async function expectCancelReachesSource(input: ReturnType<typeof teed>) {
  expect(input.preview.locked).toBe(false)
  expect(input.cancelled()).toBe(false)
  await input.sibling.cancel()
  expect(input.cancelled()).toBe(true)
}

describe("abandoning one branch of a tee'd input", () => {
  const sheets = [{ name: "S", rows: [[1], [2]] }]

  it.each([
    ["XLSX", writeXlsx, streamXlsxRows],
    ["ODS", writeOds, streamOdsRows],
  ])("ends a %s row preview without reading the sibling", async (_, write, stream) => {
    const input = teed(await write({ sheets }))
    const rows = stream(input.preview, { maxRows: 1 })

    expect((await rows.next()).done).toBe(false)
    expect(await settled(rows.next())).toEqual({ done: true, value: undefined })
    await expectCancelReachesSource(input)
  })

  it("rejects an oversized buffered input without reading the sibling", async () => {
    const input = teed(new Uint8Array(256))
    const read = readInputToUint8Array(input.preview, 100).catch((error: Error) => error.name)

    expect(await settled(read)).toBe("ParseError")
    await expectCancelReachesSource(input)
  })

  it("propagates a SAX handler error without reading the sibling", async () => {
    const input = teed(new TextEncoder().encode(`<a>${"<b/>".repeat(100)}</a>`))
    const parse = parseSaxStream(input.preview, {
      onOpenTag() {
        throw new Error("stop")
      },
    }).catch((error: Error) => error.message)

    expect(await settled(parse)).toBe("stop")
    await expectCancelReachesSource(input)
  })
})
