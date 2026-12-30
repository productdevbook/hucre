import { expect, it } from "vitest"
import {
  cloneChart,
  cloneSheet,
  moveSheet,
  openXlsx,
  removeSheet,
  saveXlsx,
  writeXlsx,
  type Cell,
  type SheetChart,
  type WriteSheet,
} from "../src/index"
import { workbookLinks, writeWorkbookRels } from "../src/xlsx/workbook-writer"
import { parseRelationships } from "../src/xlsx/relationships"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"
import { validatePackage } from "./_xlsx-package"

const decoder = new TextDecoder()
const encoder = new TextEncoder()
const anchor = { from: { row: 4, col: 0 } }
const chart: SheetChart = {
  type: "line",
  anchor,
  series: [{ values: "B2:B3" }],
  axes: {
    x: {
      title: "Axis",
      axisTitleBorderColor: "000000",
      axisTitleBorderCap: "rnd",
      axisTitleBorderCompound: "dbl",
    },
  },
}
const report: WriteSheet = {
  name: "Report",
  rows: [
    ["Item", "Qty"],
    ["A", 2],
    ["B", 3],
  ],
  pivotTables: [{ name: "Sales", rows: ["Item"], values: [{ field: "Qty" }] }],
}
async function text(zip: ZipReader, path: string) {
  return decoder.decode(await zip.extract(path))
}

it("resolves the pivot cache after a checkbox on save", async () => {
  const data = await writeXlsx({
    sheets: [{ ...report, cells: new Map([["1,2", { value: true, checkbox: true }]]) }],
  })
  const zip = await validatePackage(await saveXlsx(await openXlsx(data)))
  const id = /<pivotCache cacheId="0" r:id="([^"]+)"/.exec(await text(zip, "xl/workbook.xml"))![1]
  expect(
    parseRelationships(await text(zip, "xl/_rels/workbook.xml.rels")).find((link) => link.id === id)
      ?.target,
  ).toBe("pivotCache/pivotCacheDefinition1.xml")
})

it("allocates workbook relationships across every optional part combination", () => {
  for (let mask = 0; mask < 2048; mask++) {
    const flags = {
      sheetCount: 2,
      hasSharedStrings: !!(mask & 1),
      hasMacros: !!(mask & 2),
      hasFeaturePropertyBag: !!(mask & 4),
      hasMetadata: !!(mask & 8),
      hasPersons: !!(mask & 16),
      hasCellImages: !!(mask & 32),
      slicerCacheIndices: mask & 64 ? [1, 3] : [],
      timelineCacheIndices: mask & 128 ? [2] : [],
      externalLinkIndices: mask & 256 ? [1, 2] : [],
      hasTheme: !!(mask & 512),
    }
    const caches =
      mask & 1024 ? [{ cacheId: 7, target: "pivotCache/pivotCacheDefinition1.xml" }] : []
    const links = workbookLinks(flags, caches)
    const rels = parseRelationships(links.xml)
    const targets = new Map(rels.map((r) => [r.id, r.target]))
    expect(targets.size, String(mask)).toBe(rels.length)
    const expected = [
      "worksheets/sheet1.xml",
      "worksheets/sheet2.xml",
      "styles.xml",
      flags.hasSharedStrings && "sharedStrings.xml",
      flags.hasTheme && "theme/theme1.xml",
      flags.hasMetadata && "metadata.xml",
      flags.hasMacros && "vbaProject.bin",
      flags.hasFeaturePropertyBag && "featurePropertyBag/featurePropertyBag.xml",
      flags.hasPersons && "persons/person.xml",
      ...flags.externalLinkIndices.map((n) => `externalLinks/externalLink${n}.xml`),
      flags.hasCellImages && "cellimages.xml",
      ...caches.map((c) => c.target),
      ...flags.slicerCacheIndices.map((n) => `slicerCaches/slicerCache${n}.xml`),
      ...flags.timelineCacheIndices.map((n) => `timelineCaches/timelineCache${n}.xml`),
    ].filter(Boolean)
    expect([...targets.values()]).toEqual(expected)
    for (const link of [...links.external, ...links.slicers, ...links.timelines])
      expect(targets.get(link.rId)).toBe(link.target)
    if (caches.length) expect(targets.get(links.pivots[0].rId)).toBe(caches[0].target)
  }
})

const ownerRels = "xl/worksheets/_rels/sheet2.xml.rels"
const parts = [
  "xl/slicers/slicer5.xml",
  "xl/timelines/timeline4.xml",
  "xl/threadedComments/threadedComment7.xml",
]
async function withParts() {
  const source = new ZipReader(
    await writeXlsx({
      sheets: [
        { name: "First", rows: [] },
        { ...report, charts: [chart] },
      ],
    }),
  )
  const zip = new ZipWriter()
  for (const path of source.entries()) {
    if (path === "xl/theme/theme1.xml") continue
    let bytes = await source.extract(path)
    if (path === ownerRels) {
      const links = parts.map(
        (p, i) =>
          `<Relationship Id="extra${i}" Type="http://schemas.microsoft.com/office/${["2007", "2011", "2017/10"][i]}/relationships/${["slicer", "timeline", "threadedComment"][i]}" Target="../${p.slice(3)}"/>`,
      )
      bytes = encoder.encode(
        decoder.decode(bytes).replace("</Relationships>", links.join("") + "</Relationships>"),
      )
    }
    if (path === "xl/_rels/workbook.xml.rels" || path === "[Content_Types].xml")
      bytes = encoder.encode(
        decoder.decode(bytes).replace(/<(?:Relationship|Override) [^>]*theme1\.xml[^>]*\/>/g, ""),
      )
    zip.add(path, bytes)
  }
  for (const path of parts) zip.add(path, encoder.encode("<part/>"))
  return zip.build()
}

it.each(["insert", "remove before", "move", "clone", "remove owner", "filter"])(
  "keeps opaque parts with the owning sheet on %s",
  async (edit) => {
    const bytes = await withParts()
    const book = await openXlsx(bytes, edit === "filter" ? { sheets: ["Report"] } : undefined)
    const owner = book.sheets.at(-1)!
    if (edit === "insert")
      book.sheets.splice(1, 0, {
        name: "Picture",
        rows: [],
        images: [{ anchor, type: "png", data: Uint8Array.of(137, 80, 78, 71) }],
      })
    if (edit === "remove before") removeSheet(book, 0)
    if (edit === "remove owner") removeSheet(book, 1)
    if (edit === "move") moveSheet(book, 1, 0)
    if (edit === "clone") book.sheets.splice(1, 0, cloneSheet(owner, "Copy"))
    const zip = await validatePackage(await saveXlsx(book))
    const original = new ZipReader(bytes)
    if (edit === "remove owner")
      expect(zip.entries().filter((p) => p.startsWith("xl/pivotCache/"))).toEqual([])
    if (edit === "clone")
      expect(zip.entries().filter((p) => /^xl\/charts\/chart\d+\.xml$/.test(p))).toHaveLength(2)
    for (const path of [
      ...parts,
      "xl/pivotTables/pivotTable1.xml",
      "xl/drawings/drawing2.xml",
      "xl/charts/chart1.xml",
    ]) {
      if (edit === "remove owner") expect(zip.has(path)).toBe(false)
      else expect(await zip.extract(path)).toEqual(await original.extract(path))
    }
    for (const [i, sheet] of book.sheets.entries()) {
      const rels = `xl/worksheets/_rels/sheet${i + 1}.xml.rels`
      const links = zip.has(rels) ? await text(zip, rels) : ""
      for (const path of [...parts, "xl/pivotTables/pivotTable1.xml", "xl/drawings/drawing2.xml"])
        expect(links.includes("../" + path.slice(3)), path).toBe(sheet === owner)
    }
  },
)

it("drops replaced chart parts when rebuilding an image drawing", async () => {
  const bytes = await writeXlsx({
    sheets: [
      {
        ...report,
        charts: [chart],
        images: [{ anchor, type: "png", data: Uint8Array.of(137, 80, 78, 71) }],
      },
    ],
  })
  const zip = await validatePackage(await saveXlsx(await openXlsx(bytes)))
  expect(zip.entries().filter((path) => /^xl\/charts\/chart\d+\.xml$/.test(path))).toHaveLength(1)
})

it("keeps, edits and removes custom properties and their root link", async () => {
  const bytes = await writeXlsx({
    sheets: [report],
    properties: { custom: { Project: "Original", Count: 1 } },
  })
  const book = await openXlsx(bytes)
  const path = "docProps/custom.xml"
  const first = await validatePackage(await saveXlsx(book))
  expect(await first.extract(path)).toEqual(await new ZipReader(bytes).extract(path))
  book.properties!.custom = { Project: "Edited & saved", Active: true }
  const edited = await validatePackage(await saveXlsx(book))
  expect(await text(edited, "_rels/.rels")).toContain(
    '/custom-properties" Target="docProps/custom.xml"',
  )
  expect(await text(edited, "[Content_Types].xml")).toContain("custom-properties+xml")
  expect(await text(edited, path)).toContain("Edited &amp; saved")
  expect(await text(edited, path)).not.toContain('name="Count"')
  delete book.properties!.custom
  expect((await validatePackage(await saveXlsx(book))).has(path)).toBe(false)
})

it("inherits, overrides and clears both axis title border styles on clone", async () => {
  const book = await openXlsx(await writeXlsx({ sheets: [{ ...report, charts: [chart] }] }))
  const source = book.sheets[0].charts![0]
  const charts = [
    cloneChart(source, { anchor }),
    cloneChart(source, {
      anchor,
      axes: { x: { axisTitleBorderCap: "sq", axisTitleBorderCompound: "tri" } },
    }),
    cloneChart(source, {
      anchor,
      axes: { x: { axisTitleBorderCap: null, axisTitleBorderCompound: null } },
    }),
  ]
  const zip = await validatePackage(await writeXlsx({ sheets: [{ ...report, charts }] }))
  for (const [i, expected] of [["rnd", "dbl"], ["sq", "tri"], []].entries()) {
    const xml = await text(zip, `xl/charts/chart${i + 1}.xml`)
    const title = /<c:catAx>.*?<c:title>(.*?)<\/c:title>/.exec(xml)![1]
    expect(/cap="([^"]+)"/.exec(title)?.[1]).toBe(expected[0])
    expect(/cmpd="([^"]+)"/.exec(title)?.[1]).toBe(expected[1])
  }
})

it("removes unused checkbox and dynamic-array parts with their sheet", async () => {
  const bytes = await writeXlsx({
    sheets: [
      { name: "Other", rows: [] },
      {
        name: "Features",
        rows: [[true, 1]],
        cells: new Map<string, Partial<Cell>>([
          ["0,0", { value: true, checkbox: true }],
          ["0,1", { formula: "UNIQUE(C1:C2)", formulaDynamic: true, value: 1 }],
        ]),
      },
    ],
  })
  const book = await openXlsx(bytes)
  removeSheet(book, 1)
  await validatePackage(await saveXlsx(book))
})

it("moves links off the old index even when both sheets remain", async () => {
  const book = await openXlsx(
    await writeXlsx({
      sheets: [
        { name: "Other", rows: [] },
        { ...report, charts: [chart] },
      ],
    }),
  )
  moveSheet(book, 1, 0)
  const zip = await validatePackage(await saveXlsx(book))
  expect(zip.has(ownerRels)).toBe(false)
  const links = await text(zip, "xl/worksheets/_rels/sheet1.xml.rels")
  expect(links).toContain("../pivotTables/pivotTable1.xml")
  expect(links).toContain("../drawings/drawing2.xml")
})

it("retains producer-specific property markup on an untouched save", async () => {
  const data = await writeXlsx({ sheets: [report], properties: { custom: { Count: 5 } } })
  const src = new ZipReader(data)
  const zip = new ZipWriter()
  const path = "docProps/custom.xml"
  const custom = (await text(src, path)).replaceAll("vt:i4", "vt:i8").replace('pid="2"', 'pid="42"')
  for (const entry of src.entries())
    zip.add(entry, entry === path ? encoder.encode(custom) : await src.extract(entry))
  const saved = await validatePackage(await saveXlsx(await openXlsx(await zip.build())))
  expect(await text(saved, path)).toBe(custom)
})

it("keeps the original owner for legacy numbered threads without a sheet link", async () => {
  const data = await writeXlsx({ sheets: [{ name: "First", rows: [] }, report] })
  const src = new ZipReader(data)
  const zip = new ZipWriter()
  for (const path of src.entries()) zip.add(path, await src.extract(path))
  zip.add("xl/threadedComments/threadedComment2.xml", encoder.encode("<ThreadedComments/>"))
  const book = await openXlsx(await zip.build())
  moveSheet(book, 1, 0)
  const saved = await validatePackage(await saveXlsx(book))
  expect(await text(saved, "xl/worksheets/_rels/sheet1.xml.rels")).toContain("threadedComment2.xml")
})

it("reports broken package links, unreachable cycles and invalid type declarations", async () => {
  const zip = new ZipWriter()
  function add(path: string, xml: string) {
    zip.add(path, encoder.encode(xml))
  }
  add(
    "[Content_Types].xml",
    `<Types>
    <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Default Extension="xml" ContentType="application/xml"/>
    <Override PartName="/stale.xml" ContentType=""/>
    <Override PartName="/stale.xml" ContentType="application/xml"/>
  </Types>`,
  )
  add(
    "_rels/.rels",
    `<Relationships>
    <Relationship Id="one" Type="officeDocument" Target="book.xml"/>
    <Relationship Id="one" Type="other" Target="gone.xml"/>
    <Relationship Id="two" Target="other.bin"/>
  </Relationships>`,
  )
  add("book.xml", '<book xmlns:r="urn:rels" r:id="missing"/>')
  add("other.bin", "opaque")
  for (const [from, to] of [
    ["a", "b"],
    ["b", "a"],
  ]) {
    add(from + ".xml", "<part/>")
    add(
      "_rels/" + from + ".xml.rels",
      `<Relationships><Relationship Id="one" Type="other" Target="${to}.xml"/></Relationships>`,
    )
  }
  const check = validatePackage(await zip.build())
  for (const problem of [
    "duplicate one",
    "invalid relationship _rels/.rels",
    "missing target gone.xml",
    "empty content type",
    "duplicate override stale.xml",
    "stale override stale.xml",
    "missing content type other.bin",
    "unreachable a.xml",
    "unreachable b.xml",
    "book.xml unresolved missing",
  ])
    await expect(check).rejects.toThrow(problem)
})

it("reassigns conflicting caller IDs in the workbook relationship writer", () => {
  const xml = writeWorkbookRels(
    1,
    false,
    false,
    true,
    false,
    [{ rId: "rId1", target: "externalLinks/externalLink1.xml" }],
    [{ rId: "rId1", target: "pivotCache/pivotCacheDefinition1.xml" }],
  )
  const rels = parseRelationships(xml)
  expect(rels.map((r) => r.id)).toEqual(["rId1", "rId2", "rId3", "rId4", "rId5", "rId6"])
})

it("keeps a shared pivot cache until its last referencing sheet is removed", async () => {
  const bytes = await writeXlsx({
    sheets: [report, { name: "Other", rows: [] }, { name: "Empty", rows: [] }],
  })
  const src = new ZipReader(bytes)
  const zip = new ZipWriter()
  for (const path of src.entries()) zip.add(path, await src.extract(path))
  const table = "xl/pivotTables/pivotTable1.xml"
  const tableRels = "xl/pivotTables/_rels/pivotTable1.xml.rels"
  zip.add(
    "xl/pivotTables/pivotTable2.xml",
    encoder.encode((await text(src, table)).replace("Sales", "Another")),
  )
  zip.add("xl/pivotTables/_rels/pivotTable2.xml.rels", await src.extract(tableRels))
  zip.add(
    ownerRels,
    encoder.encode(
      (await text(src, "xl/worksheets/_rels/sheet1.xml.rels")).replace(
        "pivotTable1.xml",
        "pivotTable2.xml",
      ),
    ),
  )
  const book = await openXlsx(await zip.build())
  removeSheet(book, 0)
  const saved = await validatePackage(await saveXlsx(book))
  expect(saved.has(table)).toBe(false)
  const cache = "xl/pivotCache/pivotCacheDefinition1.xml"
  expect(await saved.extract(cache)).toEqual(await src.extract(cache))
  removeSheet(book, 0)
  expect((await validatePackage(await saveXlsx(book))).has(cache)).toBe(false)
})
