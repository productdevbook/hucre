import { expect, it } from "vitest"
import { openXlsx, saveXlsx } from "../src/xlsx/roundtrip"
import { writeXlsx } from "../src/xlsx/writer"
import { ZipReader, ZipWriter } from "../src/zip"

const decoder = new TextDecoder()
const encoder = new TextEncoder()
const selection = '<selection pane="bottomLeft" activeCell="D8" activeCellId="1" sqref="B3 D8:E9"/>'
const pane = '<pane ySplit="1" topLeftCell="A7" activePane="bottomLeft" state="frozen"/>'

async function fixture(secondWindow = false, paneXml = pane) {
  const zip = new ZipReader(
    await writeXlsx({
      sheets: [
        { name: "First", rows: [[1]] },
        { name: "Second", rows: [[2]] },
      ],
      activeSheet: secondWindow ? 0 : 1,
    }),
  )
  const output = new ZipWriter()
  for (const [path, bytes] of await zip.extractAll()) {
    if (path === "xl/workbook.xml" && secondWindow) {
      output.add(
        path,
        encoder.encode(
          decoder
            .decode(bytes)
            .replace("</bookViews>", '<workbookView activeTab="1"/></bookViews>'),
        ),
      )
    } else if (path === "xl/worksheets/sheet2.xml") {
      const first =
        `<sheetView workbookViewId="0" tabSelected="${secondWindow ? 0 : 1}" zoomScale="110">` +
        paneXml +
        '<selection pane="topLeft" activeCell="B1" sqref="B1"/>' +
        selection +
        "</sheetView>"
      const other = secondWindow
        ? '<sheetView workbookViewId="1" tabSelected="1" zoomScale="80" topLeftCell="G9"><selection activeCell="H9" sqref="H9"/></sheetView>'
        : ""
      output.add(
        path,
        encoder.encode(
          decoder
            .decode(bytes)
            .replace(
              /<sheetViews>.*?<\/sheetViews>/,
              "<sheetViews>" + first + other + "</sheetViews>",
            ),
        ),
      )
    } else output.add(path, bytes)
  }
  return openXlsx(await output.build())
}

async function part(zip: ZipReader, path = "worksheets/sheet2") {
  return decoder.decode(await zip.extract("xl/" + path + ".xml"))
}

// ECMA-376 Part 1 §18.3.1.66, §18.3.1.78 and §18.3.1.87 distinguish
// the scrolled pane, its active cell and the selected sheet tab.
it("retains each pane selection and the selected tab across unrelated edits", async () => {
  const book = await fixture()
  book.sheets[1]!.rows[0]![0] = 42
  const bytes = await saveXlsx(book)
  const xml = await part(new ZipReader(bytes))
  expect(xml).toContain('tabSelected="1"')
  expect(xml).toContain(pane)
  expect(xml).toContain('<selection pane="topLeft" activeCell="B1" sqref="B1"/>')
  expect(xml).toContain(selection)
  const reopened = await openXlsx(bytes)
  expect(reopened.activeSheet).toBe(1)
  expect(reopened.sheets[1]!.rows).toEqual([[42]])
})

it("applies explicit tab, zoom and pane changes without restoring stale selection state", async () => {
  const book = await fixture()
  book.activeSheet = 0
  book.sheets[1]!.view!.zoomScale = 125
  delete book.sheets[1]!.freezePane
  const zip = new ZipReader(await saveXlsx(book))
  const xml = await part(zip)
  expect(xml).toContain('zoomScale="125"')
  expect(xml).not.toContain('tabSelected="1"')
  expect(xml).not.toContain("<pane")
  expect(xml).not.toContain('pane="bottomLeft"')
  expect(await part(zip, "worksheets/sheet1")).toContain('tabSelected="1"')
  expect(await part(zip, "workbook")).toContain('activeTab="0"')
})

// ECMA-376 Part 1 §18.2.30 and §18.3.1.87 link worksheet views to
// workbook windows by index. Each window has its own active tab.
it("keeps the first window on tab zero and selections in their own views", async () => {
  const book = await fixture(true)
  expect(book.activeSheet).toBeUndefined()
  expect(book.sheets[1]!.view!.zoomScale).toBe(110)
  const zip = new ZipReader(await saveXlsx(book))
  expect((await part(zip, "workbook")).match(/activeTab="\d+"/g)).toEqual([
    'activeTab="0"',
    'activeTab="1"',
  ])
  const xml = await part(zip)
  expect(xml).toContain(selection)
  expect(xml).toContain('workbookViewId="1"')
  expect(xml).toContain('topLeftCell="G9"')
  expect(xml).toContain('<selection activeCell="H9" sqref="H9"/>')
})

// ECMA-376 Part 1 §A.2 specifies split as the default state of CT_Pane.
it("keeps implicit split panes and selections when only the zoom changes", async () => {
  const split = '<pane ySplit="900" topLeftCell="A7" activePane="bottomLeft"/>'
  const book = await fixture(false, split)
  const sheet = book.sheets[1]!
  expect(sheet.splitPane).toEqual({ ySplit: 900 })
  sheet.view!.zoomScale = 135
  const xml = await part(new ZipReader(await saveXlsx(book)))
  expect(xml).toContain('zoomScale="135"')
  expect(xml).toContain(split)
  expect(xml).toContain(selection)
})
