import { describe, expect, it } from "vitest"
import { openXlsx, readXlsx, saveXlsx, writeXlsx, type SheetChart } from "../src/index"
import { encryptAgile } from "../src/xlsx/crypto/agile"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"
import { chart, objectsWorkbook } from "./_xlsx-objects"
import { validatePackage } from "./_xlsx-package"

const decoder = new TextDecoder()
const rels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
const png = Uint8Array.of(137, 80, 78, 71, 13, 10, 26, 10)

async function parts(bytes: Uint8Array) {
  const zip = new ZipReader(bytes)
  const out = new Map<string, string>()
  for (const path of zip.entries()) out.set(path, decoder.decode(await zip.extract(path)))
  return out
}

async function pack(map: Map<string, string>) {
  const zip = new ZipWriter()
  for (const [path, data] of map) zip.add(path, new TextEncoder().encode(data))
  return zip.build()
}

async function edit(bytes: Uint8Array, path: string, change: (xml: string) => string) {
  const map = await parts(bytes)
  map.set(path, change(map.get(path)!))
  return pack(map)
}

const added: SheetChart = { ...chart, anchor: { from: { row: 20, col: 0 } } }

async function drawingSource() {
  return writeXlsx({
    sheets: [
      {
        name: "S",
        rows: [["a"], [1], [2]],
        images: [{ data: png, type: "png", anchor: { from: { row: 0, col: 0 } } }],
        charts: [chart],
      },
    ],
  })
}

const drawing = "xl/drawings/drawing1.xml"

describe("preserved XML is read as XML", () => {
  it.each<[string, (xml: string) => string]>([
    ["single quotes", (x) => x.replace(/(r:(?:id|embed))="([^"]*)"/g, "$1='$2'")],
    [
      "another relationship prefix",
      (x) => x.replace(/\br:(id|embed)=/g, "rel:$1=").replace(/xmlns:r=/g, "xmlns:rel="),
    ],
    [
      "name before id",
      (x) => x.replace(/cNvPr id="(\d+)" name="([^"]*)"/g, 'cNvPr name="$2" id="$1"'),
    ],
    [
      "a Strict relationships namespace",
      (x) => x.replaceAll(rels, "http://purl.oclc.org/ooxml/officeDocument/relationships"),
    ],
  ])("rebuilds a drawing written with %s", async (_, change) => {
    const book = await openXlsx(await edit(await drawingSource(), drawing, change))
    ;(book.sheets[0].charts as unknown as SheetChart[]).push(added)
    const out = await saveXlsx(book)
    await validatePackage(out)
    const sheet = (await readXlsx(out)).sheets[0]
    expect(sheet.images).toHaveLength(1)
    expect(sheet.charts).toHaveLength(2)
    const xml = [...(await parts(out))].find(([p]) => /drawings\/drawing\d+\.xml$/.test(p))![1]
    const ids = [...xml.matchAll(/cNvPr\b[^>]*?\sid="(\d+)"/g)].map((m) => m[1])
    expect(new Set(ids).size).toBe(3)
  })

  it("places a wrapped controls element after legacyDrawing", async () => {
    const source = await edit(await objectsWorkbook(false), "xl/worksheets/sheet1.xml", (x) =>
      x.replace(
        /<oleObjects>.*?<\/oleObjects>|<legacyDrawingHF [^>]*>|<webPublishItems.*?<\/webPublishItems>/g,
        "",
      ),
    )
    const book = await openXlsx(source)
    // A generated <picture> would hide the wrong position.
    book.sheets[0].backgroundImage = undefined
    const xml = (await parts(await saveXlsx(book))).get("xl/worksheets/sheet1.xml")!
    const order = ["<legacyDrawing ", "<controls", "<tableParts"].map((tag) => xml.indexOf(tag))
    expect(order).not.toContain(-1)
    expect(order).toEqual(order.toSorted((a, b) => a - b))
  })

  it.each(["<v:shape ", "<o:idmap "])("stays linear on unclosed %s tags", async (tag) => {
    const source = await edit(await objectsWorkbook(false), "xl/drawings/vmlDrawing9.vml", () =>
      "<xml>".concat(tag.repeat(80_000), "></xml>"),
    )
    const book = await openXlsx(source)
    const started = performance.now()
    await validatePackage(await saveXlsx(book))
    expect(performance.now() - started).toBeLessThan(5000)
  })

  const unclosed = (x: string) => x.replace("<x:Row>", "<font>Line<br></font><x:Row>")

  it("copies control VML that is not well-formed", async () => {
    const source = await edit(await objectsWorkbook(false), "xl/drawings/vmlDrawing9.vml", unclosed)
    const out = await saveXlsx(await openXlsx(source))
    await validatePackage(out)
    const map = await parts(out)
    expect(map.get("xl/drawings/vmlDrawing1.vml")).toBe(
      (await parts(source)).get("xl/drawings/vmlDrawing9.vml"),
    )
    expect(map.get("xl/worksheets/sheet1.xml")).toContain("<control ")
  })

  it("drops controls whose VML cannot take the sheet's comments", async () => {
    const source = await edit(await objectsWorkbook(), "xl/drawings/vmlDrawing9.vml", unclosed)
    const out = await saveXlsx(await openXlsx(source))
    await validatePackage(out)
    const xml = (await parts(out)).get("xl/worksheets/sheet1.xml")!
    expect(xml).not.toMatch(/<control |<oleObject /)
    expect((await readXlsx(out)).sheets[0].cells?.get("0,0")?.comment?.text).toBe("note")
  })

  it("keeps linked objects of an encrypted workbook", async () => {
    const source = await encryptAgile(await objectsWorkbook(), "secret", { spinCount: 1000 })
    const out = await saveXlsx(await openXlsx(source, { password: "secret" }))
    const map = await parts(out)
    await validatePackage(out)
    expect(map.get("xl/worksheets/sheet1.xml")).toContain("<oleObject ")
    expect(map.has("xl/queryTables/queryTable1.xml")).toBe(true)
  })

  it.each(["name", "range"] as const)("unlinks the query of a table with a new %s", async (key) => {
    const book = await openXlsx(await objectsWorkbook())
    const table = book.sheets[0].tables![0]
    table[key] = key === "name" ? "Renamed" : "A1:B3"
    const out = await saveXlsx(book)
    await validatePackage(out)
    expect((await parts(out)).has("xl/queryTables/queryTable1.xml")).toBe(false)
    expect((await readXlsx(out)).sheets[0].tables![0][key]).toBe(table[key])
  })

  it("writes the same package when a workbook is saved twice", async () => {
    const book = await openXlsx(await objectsWorkbook())
    ;(book.sheets[0] as unknown as { charts: SheetChart[] }).charts = [added]
    const first = await parts(await saveXlsx(book))
    const second = await parts(await saveXlsx(book))
    for (const map of [first, second]) map.delete("docProps/core.xml")
    expect(second).toEqual(first)
  })
})
