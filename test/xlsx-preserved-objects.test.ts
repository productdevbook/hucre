import { describe, expect, it } from "vitest"
import {
  cloneSheet,
  moveSheet,
  openXlsx,
  removeSheet,
  saveXlsx,
  writeXlsx,
  type RoundtripWorkbook,
} from "../src/index"
import { parseRelationships, resolvePath } from "../src/xlsx/relationships"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"
import { binaries, chart, objectsWorkbook } from "./_xlsx-objects"
import { validatePackage } from "./_xlsx-package"

const decoder = new TextDecoder()
const png = Uint8Array.of(137, 80, 78, 71)
const text = async (zip: ZipReader, path: string) => decoder.decode(await zip.extract(path))
const matching = (zip: ZipReader, pattern: RegExp) => zip.entries().filter((p) => pattern.test(p))

async function sheetLinks(zip: ZipReader, index: number) {
  const xml = await text(zip, `xl/worksheets/sheet${index}.xml`)
  const links = parseRelationships(await text(zip, `xl/worksheets/_rels/sheet${index}.xml.rels`))
  const target = (element: string) => {
    const id = new RegExp(`<${element}\\b[^>]*?r:id="([^"]+)"`).exec(xml)?.[1]
    const found = links.find((link) => link.id === id)
    return found && resolvePath("xl/worksheets", found.target)
  }
  return { xml, links, target }
}

async function expectObjects(bytes: Uint8Array, index = 1) {
  const zip = await validatePackage(bytes)
  const { xml, links, target } = await sheetLinks(zip, index)
  for (const path of binaries) expect(zip.has(path), path).toBe(true)
  expect(target("customPr")).toBe("xl/customProperty1.bin")
  expect(target("oleObject")).toBe("xl/embeddings/oleObject1.bin")
  expect(target("objectPr")).toBe("xl/media/image7.png")
  expect(target("control")).toBe("xl/activeX/activeX1.xml")
  expect(xml).toContain('<mc:Choice Requires="x14"')
  expect(xml).toContain("<webPublishItem ")
  expect(xml).toContain("x14:ignoredError ")
  expect(xml).toContain("x14:sparklineGroups")
  expect(xml.match(/<extLst/g)).toHaveLength(1)
  const order = [
    "<customProperties",
    "<legacyDrawing ",
    "<legacyDrawingHF",
    "<oleObjects",
    "<controls",
    "<webPublishItems",
    "<tableParts",
    "<extLst",
  ].map((tag) => xml.indexOf(tag))
  expect(order).not.toContain(-1)
  expect(order).toEqual(order.toSorted((a, b) => a - b))

  const header = target("legacyDrawingHF")!
  expect(await text(zip, header)).toContain("_x0000_s3073")
  const controls = await text(zip, target("legacyDrawing")!)
  expect(controls).toContain('ObjectType="Button"')
  expect(controls).toContain("_x0000_s1025")
  expect(controls).toContain("_x0000_s1026")

  const table = links.find((link) => link.type.endsWith("/table"))!
  const tablePath = resolvePath("xl/worksheets", table.target)
  expect(await text(zip, tablePath)).toContain('tableType="queryTable"')
  expect(await text(zip, tablePath.replace("tables/", "tables/_rels/") + ".rels")).toContain(
    "queryTable1.xml",
  )

  const ids: string[] = []
  for (const path of matching(zip, /\.vml$/))
    for (const [, id] of (await text(zip, path)).matchAll(/<v:shape id="(_x0000_s\d+)"/g))
      ids.push(id)
  expect(new Set(ids).size).toBe(ids.length)
  return zip
}

const edits: [string, (book: RoundtripWorkbook) => number][] = [
  ["nothing", () => 1],
  ["a cell", (b) => ((b.sheets[0].rows[1][1] = 5), 1)],
  ["sheet order", (b) => (moveSheet(b, 1, 0), 2)],
  ["an inserted sheet", (b) => (b.sheets.unshift({ name: "New", rows: [] }), 2)],
  ["a removed sheet", (b) => (removeSheet(b, 1), 1)],
]

describe("unmodeled worksheet objects", () => {
  for (const comment of [true, false])
    it.each(edits)(`survive %s${comment ? " with comments" : ""}`, async (_, edit) => {
      const book = await openXlsx(await objectsWorkbook(comment))
      const index = edit(book)
      const first = await saveXlsx(book)
      const zip = await expectObjects(first, index)
      const controls = await text(zip, (await sheetLinks(zip, index)).target("legacyDrawing")!)
      expect(controls.match(/ObjectType="Note"/g)?.length ?? 0).toBe(comment ? 1 : 0)
      await expectObjects(await saveXlsx(book), index)
      await expectObjects(await saveXlsx(await openXlsx(first)), index)
    })

  it("adds comments beside controls and removes them again", async () => {
    const book = await openXlsx(await objectsWorkbook(false))
    book.sheets[0].cells ??= new Map()
    book.sheets[0].cells.set("1,0", { value: "A", type: "string", comment: { text: "added" } })
    const added = await saveXlsx(book)
    await expectObjects(added)
    const reopened = await openXlsx(added)
    expect(reopened.sheets[0].cells?.get("1,0")?.comment?.text).toBe("added")
    delete reopened.sheets[0].cells!.get("1,0")!.comment
    await expectObjects(await saveXlsx(reopened))
  })

  it("drops them with their sheet and does not copy them to a clone", async () => {
    const book = await openXlsx(await objectsWorkbook())
    book.sheets.push(cloneSheet(book.sheets[1], "Copy"))
    removeSheet(book, 0)
    const zip = await validatePackage(await saveXlsx(book))
    for (const path of binaries) expect(zip.has(path), path).toBe(false)
    expect(matching(zip, /queryTable|activeX|vmlDrawingHF/)).toEqual([])
  })

  it("releases a query table when its table is edited", async () => {
    const book = await openXlsx(await objectsWorkbook())
    book.sheets[0].tables![0].name = "Renamed"
    const zip = await validatePackage(await saveXlsx(book))
    expect(matching(zip, /queryTable/)).toEqual([])
  })
})

async function charted(extra: object = {}) {
  return writeXlsx({
    sheets: [
      {
        name: "Charts",
        rows: [
          ["a", "b"],
          [1, 2],
          [3, 4],
        ],
        charts: [chart],
        ...extra,
      },
    ],
  })
}
const bar = { ...chart, type: "bar" as const, anchor: { from: { row: 20, col: 0 } } }
const chartParts = (zip: ZipReader) => matching(zip, /^xl\/charts\/chart\d+\.xml$/)

describe("charts on an opened sheet", () => {
  for (const images of [undefined, [{ data: png, type: "png", anchor: chart.anchor }]]) {
    const suffix = images ? " beside a picture" : ""

    it(`keeps the original bytes when a chart is added${suffix}`, async () => {
      const data = await charted({ images })
      const original = await new ZipReader(data).extract("xl/charts/chart1.xml")
      const book = await openXlsx(data)
      book.sheets[0].charts!.push(bar as never)
      const bytes = await saveXlsx(book)
      const zip = await validatePackage(bytes)
      expect(chartParts(zip)).toHaveLength(2)
      expect(await zip.extract("xl/charts/chart1.xml")).toEqual(original)
      expect((await openXlsx(bytes)).sheets[0].charts).toHaveLength(2)
      expect(await saveXlsx(book)).toHaveProperty("length", bytes.length)
    })

    it(`removes deleted charts${suffix}`, async () => {
      const book = await openXlsx(await charted({ images }))
      book.sheets[0].charts = []
      const bytes = await saveXlsx(book)
      expect(chartParts(await validatePackage(bytes))).toEqual([])
      const reopened = await openXlsx(bytes)
      expect(reopened.sheets[0].charts).toBeUndefined()
      expect(reopened.sheets[0].images?.length).toBe(images?.length)
    })

    it(`rewrites an edited chart${suffix}`, async () => {
      const book = await openXlsx(await charted({ images }))
      book.sheets[0].charts![0].title = "Edited"
      const bytes = await saveXlsx(book)
      expect(chartParts(await validatePackage(bytes))).toHaveLength(1)
      expect((await openXlsx(bytes)).sheets[0].charts![0].title).toBe("Edited")
    })
  }

  it("removes deleted pictures from a drawing that also holds a chart", async () => {
    const book = await openXlsx(
      await charted({ images: [{ data: png, type: "png", anchor: chart.anchor }] }),
    )
    delete book.sheets[0].images
    const zip = await validatePackage(await saveXlsx(book))
    expect(chartParts(zip)).toHaveLength(1)
    expect(matching(zip, /media/)).toEqual([])
  })

  it("keeps a chart the writer cannot express when another is added", async () => {
    const source = new ZipReader(await charted())
    const zip = new ZipWriter()
    for (const path of source.entries()) {
      let data = await source.extract(path)
      if (path === "xl/charts/chart1.xml")
        data = new TextEncoder().encode(
          decoder.decode(data).replaceAll("c:lineChart", "c:surfaceChart"),
        )
      zip.add(path, data)
    }
    const book = await openXlsx(await zip.build())
    const original = await source.entries()
    expect(original).toContain("xl/charts/chart1.xml")
    book.sheets[0].charts!.push(bar as never)
    book.sheets[0].charts![0].title = "Not expressible"
    const saved = await validatePackage(await saveXlsx(book))
    expect(chartParts(saved)).toHaveLength(2)
    expect(await text(saved, "xl/charts/chart1.xml")).toContain("c:surfaceChart")
  })

  it("adds a chart to a sheet whose drawing had none", async () => {
    const book = await openXlsx(
      await writeXlsx({
        sheets: [
          {
            name: "Pictures",
            rows: [[1]],
            images: [{ data: png, type: "png", anchor: chart.anchor }],
          },
        ],
      }),
    )
    delete book.sheets[0].images
    book.sheets[0].charts = [bar as never]
    const zip = await validatePackage(await saveXlsx(book))
    expect(chartParts(zip)).toHaveLength(1)
  })
})
