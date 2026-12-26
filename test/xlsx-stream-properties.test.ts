import { describe, expect, it } from "vitest"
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
