import { describe, expect, it } from "vitest"
import { readOds } from "../src/ods/reader"
import { writeOds } from "../src/ods/writer"
import { readXlsx } from "../src/xlsx/reader"
import { writeXlsx } from "../src/xlsx/writer"
import { ZipReader } from "../src/zip/reader"
import type { DataValidation } from "../src/_types"

const values = ['say "hi"', "b", '"']
const literal = '"say ""hi"",b,"""'

const sheets = (dataValidations: DataValidation[]) => [{ name: "S", rows: [], dataValidations }]

const part = async (bytes: Uint8Array, path: string) =>
  new TextDecoder().decode(await new ZipReader(bytes).extract(path))

describe("quotes in the values of a list validation", () => {
  it.each([
    ["values", { type: "list", values, range: "A1" }],
    ["a literal formula1", { type: "list", formula1: literal, range: "A1" }],
  ] satisfies Array<[string, DataValidation]>)("are written from %s", async (_, validation) => {
    const ods = await writeOds({ sheets: sheets([validation]) })
    expect(await part(ods, "content.xml")).toContain(
      "of:cell-content-is-in-list(&quot;say &quot;&quot;hi&quot;&quot;&quot;;&quot;b&quot;;&quot;&quot;&quot;&quot;)",
    )
    expect((await readOds(ods)).sheets[0]!.dataValidations![0]!.values).toEqual(values)

    const xlsx = await writeXlsx({ sheets: sheets([validation]) })
    const xml = await part(xlsx, "xl/worksheets/sheet1.xml")
    expect(xml.match(/<formula1>(.*)<\/formula1>/)![1]!.replaceAll("&quot;", '"')).toBe(literal)
    expect((await readXlsx(xlsx)).sheets[0]!.dataValidations![0]!.values).toEqual(values)
  })
})
