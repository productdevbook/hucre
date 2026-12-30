import { readFileSync } from "node:fs"
import { describe, expect, it } from "vitest"
import {
  openXlsx,
  removeSheet,
  saveXlsx,
  writeXlsx,
  type RoundtripWorkbook,
  type SheetChart,
} from "../src/index"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"
import { objectsWorkbook } from "./_xlsx-objects"
import { validatePackage } from "./_xlsx-package"

const decoder = new TextDecoder()
const encoder = new TextEncoder()
const office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
const png = Uint8Array.of(137, 80, 78, 71)
const sheet1 = "xl/worksheets/sheet1.xml"
const sheetRels = "xl/worksheets/_rels/sheet1.xml.rels"

type Parts = Map<string, string>

async function parts(bytes: Uint8Array) {
  const zip = new ZipReader(bytes)
  const out: Parts = new Map()
  for (const path of zip.entries()) out.set(path, decoder.decode(await zip.extract(path)))
  return out
}

async function pack(map: Parts) {
  const zip = new ZipWriter()
  for (const [path, data] of map) zip.add(path, encoder.encode(data))
  return zip.build()
}

function change(map: Parts, path: string, from: string | RegExp, to: string) {
  const xml = map.get(path)!
  const changed = xml.replace(from, () => to)
  expect(changed, path + " " + String(from)).not.toBe(xml)
  map.set(path, changed)
}

async function save(book: RoundtripWorkbook) {
  const bytes = await saveXlsx(book)
  await validatePackage(bytes)
  return parts(bytes)
}

const link = (id: string, type: string, target: string, external = false) =>
  `<Relationship Id="${id}" Type="${office}/${type}" Target="${target}"${external ? ' TargetMode="External"' : ""}/>`

const at = (row: number): SheetChart["anchor"] => ({
  from: { row, col: 2 },
  to: { row: row + 8, col: 8 },
})

async function charts(...list: SheetChart[]) {
  return parts(
    await writeXlsx({
      sheets: [
        {
          name: "Data",
          rows: [
            ["x", "y"],
            [1, 10],
            [2, 20],
          ],
          images: [{ data: png, type: "png", anchor: { from: { row: 0, col: 10 } } }],
          charts: list,
        },
      ],
    }),
  )
}

const line = (title: string, values: string, row: number): SheetChart => ({
  type: "line",
  title,
  anchor: at(row),
  series: [{ values }],
})

const drawingXml = (map: Parts) =>
  [...map].find(([path]) => /drawings\/drawing\d+\.xml$/.test(path))!

const chartXml = (map: Parts) =>
  [...map].filter(([path]) => /charts\/chart\d+\.xml$/.test(path)).map(([, xml]) => xml)

describe("relationships of preserved objects", { timeout: 30_000 }, () => {
  it("keeps a linked object of a sheet stored elsewhere in the package", async () => {
    const map = await parts(await objectsWorkbook(false))
    change(
      map,
      sheetRels,
      /<Relationship Id="rIdOle"[^>]*\/>/,
      link("rIdOle", "oleObject", "file:///C:/report.docx", true),
    )
    map.delete("xl/embeddings/oleObject1.bin")
    for (const [from, to] of [
      [sheet1, "xl/tabs/first.xml"],
      [sheetRels, "xl/tabs/_rels/first.xml.rels"],
    ]) {
      map.set(to, map.get(from)!.replaceAll('Target="../', 'Target="/xl/'))
      map.delete(from)
    }
    change(map, "xl/_rels/workbook.xml.rels", "worksheets/sheet1.xml", "tabs/first.xml")
    change(map, "[Content_Types].xml", "/xl/worksheets/sheet1.xml", "/xl/tabs/first.xml")

    const out = await save(await openXlsx(await pack(map)))
    expect(out.get(sheet1)).toContain("<oleObject ")
    expect(out.get(sheetRels)).toContain('Target="file:///C:/report.docx" TargetMode="External"')
    expect(out.has("xl/activeX/activeX1.bin")).toBe(true)
    expect(out.has("xl/customProperty1.bin")).toBe(true)
  })

  it("drops what a removed sheet linked to, and tolerates links to nothing", async () => {
    const map = await parts(await objectsWorkbook(false))
    change(
      map,
      sheetRels,
      "</Relationships>",
      link("rIdGone", "image", "../media/missing.png") + "</Relationships>",
    )
    map.set(
      "xl/activeX/_rels/activeX1.xml.rels",
      map
        .get("xl/activeX/_rels/activeX1.xml.rels")!
        .replace(
          "</Relationships>",
          link("rId9", "hyperlink", "https://example.com/", true) + "</Relationships>",
        ),
    )
    map.set("xl/threadedComments/threadedComment2.xml", "<ThreadedComments/>")
    change(
      map,
      "[Content_Types].xml",
      "</Types>",
      '<Override PartName="/xl/threadedComments/threadedComment2.xml" ContentType="application/vnd.ms-excel.threadedcomments+xml"/></Types>',
    )
    const source = await pack(map)

    const kept = await save(await openXlsx(source))
    expect(kept.get("xl/activeX/_rels/activeX1.xml.rels")).toContain("https://example.com/")

    const book = await openXlsx(source)
    removeSheet(book, 1)
    const out = await save(book)
    expect([...out.keys()].filter((path) => path.includes("threadedComment"))).toEqual([])
  })

  it("skips pivot cache entries the workbook cannot resolve", async () => {
    const map = await parts(await writeXlsx({ sheets: [{ name: "S", rows: [[1]] }] }))
    const cache = "xl/pivotCache/pivotCacheDefinition1.xml"
    map.set(
      cache,
      `<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>`,
    )
    change(
      map,
      "xl/_rels/workbook.xml.rels",
      "</Relationships>",
      link("rIdCache", "pivotCacheDefinition", "pivotCache/pivotCacheDefinition1.xml") +
        link("rIdLost", "pivotCacheDefinition", "pivotCache/pivotCacheDefinition9.xml") +
        "</Relationships>",
    )
    change(
      map,
      "xl/workbook.xml",
      "</workbook>",
      `<pivotCaches xmlns:r="${office}"><pivotCache r:id="rIdCache"/><pivotCache cacheId="2" r:id="rIdNone"/><pivotCache cacheId="3" r:id="rIdLost"/><pivotCache cacheId="4" r:id="rIdCache"/></pivotCaches></workbook>`,
    )
    change(
      map,
      "[Content_Types].xml",
      "</Types>",
      '<Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/></Types>',
    )
    const out = await save(await openXlsx(await pack(map)))
    expect(out.get("xl/workbook.xml")!.match(/<pivotCache /g)).toHaveLength(1)
    expect(out.get("xl/workbook.xml")).toContain('cacheId="4"')
  })

  it("keeps links shared by drawing shapes, and leaves unknown ids alone", async () => {
    const map = await charts(line("A", "Data!A2:A3", 3), line("A", "Data!A2:A3", 3))
    const drawing = "xl/drawings/drawing1.xml"
    const shape = (id: string, rel: string) =>
      `<xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="1" cy="1"/><xdr:sp><xdr:nvSpPr><xdr:cNvPr ${id} name="s"><a:hlinkClick xmlns:r="${office}" r:id="${rel}"/></xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:oneCellAnchor>`
    const frame =
      /<xdr:twoCellAnchor(?:(?!<\/xdr:twoCellAnchor>).)*?<c:chart .*?<\/xdr:twoCellAnchor>/s.exec(
        map.get(drawing)!,
      )![0]
    change(
      map,
      drawing,
      "</xdr:wsDr>",
      shape('id="40"', "rIdWeb") +
        shape("", "rIdWeb") +
        shape('id="41"', "rIdNone") +
        frame +
        "</xdr:wsDr>",
    )
    change(
      map,
      "xl/drawings/_rels/drawing1.xml.rels",
      "</Relationships>",
      link("rIdWeb", "hyperlink", "https://example.com/", true) + "</Relationships>",
    )
    const book = await openXlsx(await pack(map))
    ;(book.sheets[0].charts as unknown as SheetChart[]).push(line("B", "Data!B2:B3", 30))
    const bytes = await saveXlsx(book)
    const out = await parts(bytes)
    const [path, xml] = drawingXml(out)
    const ids = [...xml.matchAll(/<a:hlinkClick[^>]*?r:id="(rIdKept\d+)"/g)].map((m) => m[1])
    expect(ids).toEqual([ids[0], ids[0]])
    expect(xml).toContain('r:id="rIdNone"')
    expect(
      out.get(path.replace("drawings/", "drawings/_rels/") + ".rels")!.match(/example\.com/g),
    ).toHaveLength(1)
    expect(chartXml(out)).toHaveLength(3)
  })
})

describe("preserved charts", () => {
  it.each(["worksheet", "chartsheet"])(
    "keeps the shapes drawn on a chart of a %s apart from new drawings",
    async (kind) => {
      const map =
        kind === "worksheet"
          ? await parts(
              await writeXlsx({
                sheets: [
                  { name: "Data", rows: [[1], [2]], charts: [line("T", "Data!A1:A2", 0)] },
                  { name: "Other", rows: [[1]] },
                ],
              }),
            )
          : await parts(
              new Uint8Array(
                readFileSync(new URL("fixtures/excel-chartsheet.xlsx", import.meta.url)),
              ),
            )
      const shapes = "xl/drawings/drawing2.xml"
      const type = "application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml"
      map.set(
        shapes,
        '<c:userShapes xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>',
      )
      map.set(
        "xl/charts/_rels/chart1.xml.rels",
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${link("rId1", "chartUserShapes", "../drawings/drawing2.xml")}</Relationships>`,
      )
      change(
        map,
        "xl/charts/chart1.xml",
        "</c:chartSpace>",
        '<c:userShapes r:id="rId1"/></c:chartSpace>',
      )
      change(
        map,
        "[Content_Types].xml",
        "</Types>",
        `<Override PartName="/${shapes}" ContentType="${type}"/></Types>`,
      )
      const book = await openXlsx(await pack(map))
      book.sheets[1].images = [{ data: png, type: "png", anchor: { from: { row: 0, col: 0 } } }]
      const out = await save(book)
      expect(out.get(shapes)).toBe(map.get(shapes))
      const overrides = out
        .get("[Content_Types].xml")!
        .match(/<Override [^>]*drawing2\.xml"[^>]*>/g)
      expect(overrides).toHaveLength(1)
      expect(overrides![0]).toContain(type)
    },
  )

  it("removes a description that was cleared", async () => {
    const map = await charts({ ...line("T", "Data!A2:A3", 3), altText: "words" })
    const book = await openXlsx(await pack(map))
    expect(book.sheets[0].charts![0].altText).toBe("words")
    delete book.sheets[0].charts![0].altText
    expect(drawingXml(await save(book))[1]).not.toContain("words")
  })
})

describe("preserved worksheet XML", () => {
  it("declares the ignorable prefixes a kept element uses", async () => {
    const map = await parts(await writeXlsx({ sheets: [{ name: "S", rows: [] }] }))
    change(
      map,
      sheet1,
      "<worksheet ",
      '<worksheet xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:q="urn:q" mc:Ignorable="q" ',
    )
    change(
      map,
      sheet1,
      "</worksheet>",
      '<phoneticPr fontId="1" q:mark="1" z:other="2"/></worksheet>',
    )
    const out = await parts(await saveXlsx(await openXlsx(await pack(map))))
    expect(out.get(sheet1)).toContain('mc:Ignorable="q"')
    expect(out.get(sheet1)).toContain('xmlns:q="urn:q"')
    expect(out.get(sheet1)).toContain('q:mark="1"')
  })

  it("keeps a query table whose table was taken off the sheet out of the package", async () => {
    const book = await openXlsx(await objectsWorkbook(false))
    delete book.sheets[0].tables
    const out = await save(book)
    expect([...out.keys()].filter((path) => path.includes("queryTable"))).toEqual([])
  })

  it("drops the differential styles of a query table", async () => {
    const map = await parts(await objectsWorkbook(false))
    const table = [...map.keys()].find((path) => /tables\/table\d+\.xml$/.test(path))!
    change(map, table, "<tableColumn ", '<tableColumn dataDxfId="3" dataCellStyle="Normal" ')
    const out = await save(await openXlsx(await pack(map)))
    const written = [...out].find(([path]) => /tables\/table\d+\.xml$/.test(path))![1]
    expect(written).toContain("queryTable")
    expect(written).not.toMatch(/DxfId|CellStyle/i)
  })
})
