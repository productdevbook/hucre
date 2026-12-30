import { describe, expect, it } from "vitest"
import { moveSheet, removeSheet } from "../src/sheet-ops"
import { openXlsx, saveXlsx } from "../src/xlsx/roundtrip"
import { writeXlsx } from "../src/xlsx/writer"
import { ZipReader, ZipWriter } from "../src/zip"

async function open(...views: string[]) {
  const sheets = ["A", "B", "C"].map((name) => ({ name, rows: [[name]] }))
  const zip = new ZipReader(await writeXlsx({ sheets }))
  const output = new ZipWriter()
  for (const [path, bytes] of await zip.extractAll()) {
    if (path !== "xl/workbook.xml") output.add(path, bytes)
    else {
      const bookViews = views.map((view) => `<workbookView ${view}/>`).join("")
      const xml = new TextDecoder()
        .decode(bytes)
        .replace(/<bookViews>.*<\/bookViews>/, `<bookViews>${bookViews}</bookViews>`)
      output.add(path, new TextEncoder().encode(xml))
    }
  }
  return openXlsx(await output.build())
}

async function savedViews(workbook: Awaited<ReturnType<typeof open>>) {
  const zip = new ZipReader(await saveXlsx(workbook))
  const xml = new TextDecoder().decode(await zip.extract("xl/workbook.xml"))
  return [...xml.matchAll(/<workbookView([^>]*)\/>/g)].map(([, attrs]) => ({
    first: Number(/firstSheet="(\d+)"/.exec(attrs!)?.[1] ?? 0),
    active: Number(/activeTab="(\d+)"/.exec(attrs!)?.[1] ?? 0),
  }))
}

const windows = ['firstSheet="1"', 'activeTab="1" firstSheet="1"', 'activeTab="2"']

describe("workbook window tab indexes after sheet changes", () => {
  it.each([
    ["before", 0, [0, 0, 0], [0, 1]],
    ["at", 1, [1, 1, 0], [1, 1]],
    ["after", 2, [1, 1, 0], [1, 1]],
  ])("follows the sheets when one is removed %s them", async (_, index, first, active) => {
    const workbook = await open(...windows)
    removeSheet(workbook, index)
    const views = await savedViews(workbook)

    expect(views.map((view) => view.first)).toEqual(first)
    expect(views.slice(1).map((view) => view.active)).toEqual(active)
  })

  it("clamps to the last sheet when the referenced last sheet is removed", async () => {
    const workbook = await open('firstSheet="2"', 'activeTab="2" firstSheet="2"')
    removeSheet(workbook, 2)

    expect(await savedViews(workbook)).toEqual([
      { first: 1, active: 0 },
      { first: 1, active: 1 },
    ])
  })

  it("follows a moved sheet and clamps for a replaced one", async () => {
    const moved = await open("", 'activeTab="2" firstSheet="2"')
    moveSheet(moved, 2, 0)
    expect((await savedViews(moved))[1]).toEqual({ first: 0, active: 0 })

    const replaced = await open("", 'activeTab="2"')
    replaced.sheets = [{ name: "New", rows: [] }]
    expect((await savedViews(replaced))[1]).toEqual({ first: 0, active: 0 })
  })
})
