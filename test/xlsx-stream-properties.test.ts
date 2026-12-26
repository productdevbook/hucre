import { afterEach, describe, expect, it, vi } from "vitest"
import type { WorkbookProperties } from "../src/_types"
import {
  XlsxStreamWriter,
  writeXlsxStream,
  writeXlsxStreamSheets,
  type XlsxWriteStreamOptions,
} from "../src/xlsx/stream-writer"
import { readXlsx } from "../src/xlsx/reader"
import { writeXlsx } from "../src/xlsx/writer"
import { ZipReader } from "../src/zip/reader"

async function drain(stream: ReadableStream<Uint8Array>): Promise<Uint8Array> {
  return new Uint8Array(await new Response(stream).arrayBuffer())
}

async function part(bytes: Uint8Array, path: string): Promise<string> {
  return new TextDecoder().decode(await new ZipReader(bytes).extract(path))
}

const writers = [
  {
    name: "writeXlsxStream",
    write: (rows: string[][], options: XlsxWriteStreamOptions) =>
      drain(writeXlsxStream(rows, options)),
  },
  {
    name: "writeXlsxStreamSheets",
    write: (rows: string[][], { name, properties }: XlsxWriteStreamOptions) =>
      drain(writeXlsxStreamSheets([{ name, rows }], { properties })),
  },
  {
    name: "XlsxStreamWriter",
    write: (rows: string[][], options: XlsxWriteStreamOptions) => {
      const writer = new XlsxStreamWriter(options)
      for (const row of rows) writer.addRow(row)
      return writer.finish()
    },
  },
]

const properties: WorkbookProperties = {
  title: "Q3 Report",
  creator: "Jane <Doe> & Co",
  lastModifiedBy: "Jane Doe",
  created: new Date("2026-01-02T03:04:05Z"),
  modified: new Date("2026-02-03T04:05:06Z"),
  company: "Acme",
  custom: { Region: "EMEA", Revision: 3 },
}

const DOC_PROPS = ["docProps/core.xml", "docProps/app.xml", "docProps/custom.xml"]

// writeXlsx took properties and the streaming writers did not, so moving an
// export to a stream lost its author.
describe.each(writers)("$name document properties", ({ write }) => {
  it("writes an integer past 32 bits as a double, as writeXlsx does", async () => {
    // vt:i4 is a signed 32-bit integer, so a larger one there is invalid XML.
    const large = { custom: { Max: 2147483647, Over: 2147483648, Under: -2147483649 } }
    const streamed = await write([["a"]], { name: "S", properties: large })
    const buffered = await writeXlsx({
      sheets: [{ name: "S", rows: [["a"]] }],
      properties: large,
    })

    const custom = await part(streamed, "docProps/custom.xml")
    expect(custom).toContain("<vt:i4>2147483647</vt:i4>")
    expect(custom).toContain("<vt:r8>2147483648</vt:r8>")
    expect(custom).toContain("<vt:r8>-2147483649</vt:r8>")
    expect(custom).toBe(await part(buffered, "docProps/custom.xml"))
    expect((await readXlsx(streamed)).properties?.custom).toEqual(large.custom)
  })

  it("writes the same parts as writeXlsx", async () => {
    const streamed = await write([["a"]], { name: "S", properties })
    const buffered = await writeXlsx({ sheets: [{ name: "S", rows: [["a"]] }], properties })

    for (const path of DOC_PROPS) {
      expect(await part(streamed, path)).toBe(await part(buffered, path))
    }
    expect((await readXlsx(streamed)).properties).toEqual((await readXlsx(buffered)).properties)
  })

  it("declares every part it writes", async () => {
    const bytes = await write([["a"]], { name: "S", properties })
    const contentTypes = await part(bytes, "[Content_Types].xml")
    const rels = await part(bytes, "_rels/.rels")

    for (const path of DOC_PROPS) {
      expect(contentTypes).toContain(`PartName="/${path}"`)
      expect(rels).toContain(`Target="${path}"`)
    }
  })

  it("writes no custom part without custom properties", async () => {
    const bytes = await write([["a"]], { name: "S", properties: { creator: "Jane" } })

    expect(new ZipReader(bytes).entries()).not.toContain("docProps/custom.xml")
    expect(await part(bytes, "[Content_Types].xml")).not.toContain("custom.xml")
    expect(await part(bytes, "_rels/.rels")).not.toContain("custom.xml")
    expect((await readXlsx(bytes)).properties?.creator).toBe("Jane")
  })

  it("keeps writing no docProps when properties are omitted", async () => {
    const bytes = await write([["a"]], { name: "S" })

    expect(new ZipReader(bytes).entries().filter((path) => path.startsWith("docProps/"))).toEqual(
      [],
    )
    expect(await part(bytes, "_rels/.rels")).not.toContain("docProps")
  })
})

describe("when document properties are built", () => {
  afterEach(() => {
    vi.useRealTimers()
  })

  it("keeps the default modified time when finish() runs again", async () => {
    vi.useFakeTimers({ toFake: ["Date"], now: new Date("2026-01-01T00:00:00Z") })
    const writer = new XlsxStreamWriter({ name: "S", properties: { creator: "Jane" } })
    writer.addRow(["a"])
    const first = await writer.finish()
    vi.setSystemTime(new Date("2026-01-01T01:00:00Z"))

    expect(await part(await writer.finish(), "docProps/core.xml")).toBe(
      await part(first, "docProps/core.xml"),
    )
    expect(await part(await drain(writer.toStream()), "docProps/core.xml")).toBe(
      await part(first, "docProps/core.xml"),
    )
  })

  it.each<[string, WorkbookProperties]>([
    ["created", { created: new Date("nope") }],
    ["modified", { modified: new Date("nope") }],
    ["custom", { custom: { Signed: new Date("nope") } }],
  ])("throws on an invalid %s date before reading a row", (_name, invalid) => {
    let pulled = 0
    function* rows(): Generator<string[]> {
      pulled++
      yield ["a"]
    }

    expect(() => writeXlsxStream(rows(), { name: "S", properties: invalid })).toThrow(RangeError)
    expect(() =>
      writeXlsxStreamSheets([{ name: "S", rows: rows() }], { properties: invalid }),
    ).toThrow(RangeError)
    expect(() => new XlsxStreamWriter({ name: "S", properties: invalid })).toThrow(RangeError)
    expect(pulled).toBe(0)
  })
})
