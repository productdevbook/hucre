import { expect, it } from "vitest"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"
import { readXlsx } from "../src/xlsx/reader"
import { streamXlsxRows } from "../src/xlsx/stream-reader"
import { writeXlsx } from "../src/xlsx/writer"

const mc = "http://schemas.openxmlformats.org/markup-compatibility/2006"
const main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
const strict = "http://purl.oclc.org/ooxml/spreadsheetml/main"
const row = (n: number) => `<row><c><v>${n}</v></c></row>`

async function check(body: string, values: number[]) {
  const zip = new ZipReader(await writeXlsx({ sheets: [{ name: "S", rows: [[0]] }] }))
  const modified = new ZipWriter()
  const xml = `<worksheet xmlns="${main}" xmlns:m="${mc}" xmlns:s="${main}" xmlns:u="urn:future">
    <sheetData>${body}</sheetData>
  </worksheet>`
  for (const path of zip.entries()) {
    modified.add(
      path,
      path === "xl/worksheets/sheet1.xml" ? new TextEncoder().encode(xml) : await zip.extract(path),
    )
  }
  const bytes = await modified.build()
  const expected = values.map((value) => [value])
  expect.soft((await readXlsx(bytes)).sheets[0]!.rows).toEqual(expected)
  for (const input of [bytes, new Blob([bytes.slice()]).stream()]) {
    const rows = []
    for await (const r of streamXlsxRows(input)) rows.push(r.values)
    expect.soft(rows).toEqual(expected)
  }
}

it("selects only the first choice with every required namespace understood", async () => {
  await check(
    `<m:AlternateContent>
    <m:Choice Requires="s u">${row(1)}</m:Choice>
    <m:Choice xmlns:t="${strict}" Requires="s  t">${row(2)}</m:Choice>
    <m:Choice Requires="s">${row(3)}</m:Choice>
    <m:Fallback>${row(4)}</m:Fallback>
  </m:AlternateContent>${row(5)}`,
    [2, 5],
  )
})

it("takes the fallback or omits all choices when none applies", async () => {
  await check(
    `<m:AlternateContent>
    <m:Choice Requires="u">${row(1)}</m:Choice>
    <m:Fallback>${row(2)}</m:Fallback>
  </m:AlternateContent>
  <m:AlternateContent><m:Choice Requires="u">${row(3)}</m:Choice></m:AlternateContent>${row(4)}`,
    [2, 4],
  )
})

it("tracks nested namespace declarations and restores shadowed prefixes", async () => {
  await check(
    `<m:AlternateContent>
    <m:Choice Requires="s">
      <AlternateContent xmlns="${mc}" xmlns:s="urn:unknown">
        <Choice Requires="s"><row xmlns="${main}"><c><v>1</v></c></row></Choice>
        <Fallback><row xmlns="${main}"><c><v>2</v></c></row></Fallback>
      </AlternateContent>
    </m:Choice>
  </m:AlternateContent>
  <m:AlternateContent><m:Choice Requires="s">${row(3)}</m:Choice></m:AlternateContent>`,
    [2, 3],
  )
})

it("keeps skipped rows out of cell limits and rejects a locally shadowed namespace", async () => {
  await check(
    `<m:AlternateContent>
    <m:Choice xmlns:s="urn:future" Requires="s">
      <row r="2000000"><c r="XFE2000000"><v>9</v></c></row>
    </m:Choice>
    <m:Fallback>${row(1)}</m:Fallback>
  </m:AlternateContent>`,
    [1],
  )
})

it("applies a locally declared MC prefix inside a row and keeps the following cell", async () => {
  await check(
    `<row><x:AlternateContent xmlns:x="${mc}">
    <x:Choice Requires="u"><c r="A1"><v>7</v></c></x:Choice>
  </x:AlternateContent><c><v>4</v></c></row>`,
    [4],
  )
})
