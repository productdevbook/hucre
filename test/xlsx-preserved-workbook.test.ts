import { describe, expect, it } from "vitest"
import { openXlsx, readXlsx, saveXlsx, writeXlsx, type WriteOptions } from "../src/index"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"
import { chart } from "./_xlsx-objects"
import { validatePackage } from "./_xlsx-package"

const decoder = new TextDecoder()
const encoder = new TextEncoder()
const office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
const main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
const sheet = "xl/worksheets/sheet1.xml"

type Change = (parts: Map<string, string>) => void

async function parts(bytes: Uint8Array) {
  const zip = new ZipReader(bytes)
  const out = new Map<string, string>()
  for (const path of zip.entries()) out.set(path, decoder.decode(await zip.extract(path)))
  return out
}

const replace = (path: string, from: string | RegExp, to: string): Change => {
  return (map) => {
    const xml = map.get(path)!
    const changed = xml.replace(from, () => to)
    expect(changed).not.toBe(xml)
    map.set(path, changed)
  }
}

async function source(...changes: Change[]) {
  return build({}, ...changes)
}

async function build(options: Partial<WriteOptions>, ...changes: Change[]) {
  const map = await parts(
    await writeXlsx({ sheets: [{ name: "S", rows: [["a"], [1]] }], ...options }),
  )
  for (const change of changes) change(map)
  const zip = new ZipWriter()
  for (const [path, data] of map) zip.add(path, encoder.encode(data))
  return zip.build()
}

async function saved(bytes: Uint8Array) {
  const out = await saveXlsx(await openXlsx(bytes))
  await validatePackage(out)
  return parts(out)
}

describe("saving keeps what no cell carries", () => {
  it("keeps the pictures a theme uses", async () => {
    const map = await saved(
      await source(
        (m) => {
          m.set("xl/media/image1.png", "png")
          m.set(
            "xl/theme/_rels/theme1.xml.rels",
            `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${office}/image" Target="../media/image1.png"/></Relationships>`,
          )
        },
        replace(
          "[Content_Types].xml",
          "</Types>",
          '<Default Extension="png" ContentType="image/png"/></Types>',
        ),
      ),
    )
    expect(map.get("xl/media/image1.png")).toBe("png")
  })

  it("keeps code names, workbook settings and calculation settings", async () => {
    const map = await saved(
      await build(
        { vbaProject: new Uint8Array([1, 2, 3]) },
        replace(
          "xl/workbook.xml",
          "<bookViews>",
          '<workbookPr codeName="ThisWorkbook" autoCompressPictures="0"/><bookViews>',
        ),
        replace(
          "xl/workbook.xml",
          /<calcPr[^>]*>/,
          '<calcPr calcId="1" calcMode="manual" iterate="1"/>',
        ),
        replace(
          sheet,
          "<dimension",
          '<sheetPr codeName="Sheet1" enableFormatConditionsCalculation="0"><pageSetUpPr autoPageBreaks="0"/></sheetPr><dimension',
        ),
      ),
    )
    const workbook = map.get("xl/workbook.xml")!
    expect(workbook).toMatch(/<workbookPr[^>]* codeName="ThisWorkbook"/)
    expect(workbook).toContain('autoCompressPictures="0"')
    expect(workbook).toContain('calcMode="manual"')
    expect(workbook).toContain('iterate="1"')
    expect(workbook).toContain('fullCalcOnLoad="1"')
    expect(map.get(sheet)).toContain('codeName="Sheet1"')
    expect(map.get(sheet)).toContain('enableFormatConditionsCalculation="0"')
    expect(map.get(sheet)).toContain('<pageSetUpPr autoPageBreaks="0"/>')
  })

  it("keeps custom views with their sheets", async () => {
    const guid = "{11111111-2222-3333-4444-555555555555}"
    const map = await saved(
      await source(
        replace(
          "xl/workbook.xml",
          /<calcPr[^>]*>/,
          `<calcPr calcId="1"/><customWorkbookViews><customWorkbookView name="Mine" guid="${guid}" windowWidth="1" windowHeight="1" activeSheetId="1"/></customWorkbookViews>`,
        ),
        replace(
          sheet,
          "</sheetData>",
          `</sheetData><customSheetViews><customSheetView guid="${guid}" scale="75"/></customSheetViews>`,
        ),
      ),
    )
    expect(map.get("xl/workbook.xml")).toContain(`name="Mine" guid="${guid}"`)
    expect(map.get("xl/workbook.xml")).toContain('activeSheetId="1"')
    expect(map.get(sheet)).toContain(`<customSheetView guid="${guid}" scale="75"/>`)
  })

  it("keeps the default alignment, custom table styles and their formats", async () => {
    const styles = "xl/styles.xml"
    const bytes = await source(
      replace(
        styles,
        /<cellXfs.*<\/cellXfs>/,
        '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="center"/></xf></cellXfs>',
      ),
      replace(
        styles,
        /<dxfs.*<\/styleSheet>/,
        '<dxfs count="1"><dxf><font><color indexed="1"/></font></dxf></dxfs><tableStyles count="1"><tableStyle name="Mine" pivot="0" count="1"><tableStyleElement type="wholeTable" dxfId="0"/></tableStyle></tableStyles><colors><indexedColors><rgbColor rgb="FF000000"/><rgbColor rgb="FF123456"/></indexedColors></colors></styleSheet>',
      ),
    )
    const once = await saveXlsx(await openXlsx(bytes))
    const xml = (await saved(once)).get(styles)!
    expect(xml).toContain('<alignment vertical="center"/>')
    expect(xml).toContain('<tableStyle name="Mine"')
    expect(xml).toContain('<dxfs count="1">')
    expect(xml).toContain('rgb="FF123456"')
  })

  it("keeps a chart sheet a chart sheet", async () => {
    const written = await parts(
      await writeXlsx({
        sheets: [
          { name: "Data", rows: [["a"], [1], [2]] },
          { name: "Chart", rows: [], charts: [chart] },
        ],
      }),
    )
    const drawingRels = written.get("xl/worksheets/_rels/sheet2.xml.rels")!
    written.delete("xl/worksheets/_rels/sheet2.xml.rels")
    written.delete("xl/worksheets/sheet2.xml")
    const part = "xl/chartsheets/sheet1.xml"
    written.set(
      part,
      `<chartsheet xmlns="${main}" xmlns:r="${office}"><sheetViews><sheetView workbookViewId="0" zoomToFit="1"/></sheetViews><drawing r:id="rId1"/></chartsheet>`,
    )
    written.set("xl/chartsheets/_rels/sheet1.xml.rels", drawingRels)
    replace(
      "xl/_rels/workbook.xml.rels",
      /relationships\/worksheet" Target="worksheets\/sheet2.xml"/,
      'relationships/chartsheet" Target="chartsheets/sheet1.xml"',
    )(written)
    replace(
      "[Content_Types].xml",
      /PartName="\/xl\/worksheets\/sheet2.xml" ContentType="[^"]*"/,
      'PartName="/xl/chartsheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"',
    )(written)
    const zip = new ZipWriter()
    for (const [path, data] of written) zip.add(path, encoder.encode(data))
    const bytes = await zip.build()

    const map = await saved(bytes)
    expect(map.get(part)).toBe(written.get(part))
    expect(map.has("xl/worksheets/sheet2.xml")).toBe(false)
    expect([...map.keys()].filter((p) => /charts\/chart\d+\.xml$/.test(p))).toHaveLength(1)

    const book = await openXlsx(bytes)
    book.sheets[1].rows = [["typed"]]
    const edited = await saveXlsx(book)
    await validatePackage(edited)
    expect((await readXlsx(edited)).sheets[1].rows).toEqual([["typed"]])

    book.sheets.splice(1, 1)
    await validatePackage(await saveXlsx(book))
  })

  it("keeps the formatting of comments, unless their text was replaced", async () => {
    const bytes = await writeXlsx({
      sheets: [
        {
          name: "S",
          cells: new Map([
            [
              "0,0",
              {
                value: "a",
                comment: {
                  text: "bold plain",
                  richText: [{ text: "bold", font: { bold: true } }, { text: " plain" }],
                },
              },
            ],
          ]),
        },
      ],
    })
    const book = await openXlsx(bytes)
    const comment = book.sheets[0].cells!.get("0,0")!.comment!
    expect(comment.text).toBe("bold plain")
    expect(comment.richText?.[0].font?.bold).toBe(true)
    const kept = (await saved(bytes)).get("xl/comments1.xml")!
    expect(kept).toContain("<b/>")
    comment.text = "replaced"
    const map = await parts(await saveXlsx(book))
    expect(map.get("xl/comments1.xml")).toContain("replaced")
    expect(map.get("xl/comments1.xml")).not.toContain("<b/>")
  })

  it("leaves a print area that is a formula as it was", async () => {
    const name =
      '<definedName name="_xlnm.Print_Area" localSheetId="0">OFFSET(Full_Print,0,0,Last_Row)</definedName>'
    const map = await saved(
      await source(
        replace("xl/workbook.xml", "</sheets>", `</sheets><definedNames>${name}</definedNames>`),
      ),
    )
    expect(map.get("xl/workbook.xml")).toContain(name)
  })
})
