import { describe, expect, it } from "vitest"
import {
  copySheetToWorkbook,
  insertRows,
  openXlsx,
  readXlsx,
  saveXlsx,
  writeXlsx,
  type WriteOptions,
} from "../src/index"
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

describe("saving keeps what belongs to a cell format or a row", () => {
  const styles = "xl/styles.xml"
  const ids = (xml: string, block: string) =>
    xml
      .split(`<${block} `)[1]!
      .split(`</${block}>`)[0]!
      .match(/<xf [^>]*>/g)!

  const named = () =>
    build(
      {
        sheets: [
          { name: "S", cells: new Map([["0,0", { value: "a", style: { numFmt: "0.00" } }]]) },
        ],
      },
      replace(
        styles,
        /<cellStyleXfs[\s\S]*<\/cellStyleXfs>/,
        '<cellStyleXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="10" fontId="1" fillId="0" borderId="0" applyFont="1"/></cellStyleXfs>',
      ),
      replace(styles, /<fonts count="1">/, '<fonts count="2">'),
      replace(styles, "</fonts>", '<font><i/><sz val="11"/><name val="Arial"/></font></fonts>'),
      (m) =>
        m.set(
          styles,
          m
            .get(styles)!
            .replace(/<xf numFmtId="164"[^>]*?xfId="0"/, (xf) =>
              xf.replace('xfId="0"', 'xfId="1" pivotButton="1"'),
            )
            .replace(
              /<cellStyles[\s\S]*<\/cellStyles>/,
              '<cellStyles count="2"><cellStyle name="Normal" xfId="0" builtinId="0"/><cellStyle name="Mine" xfId="1"/></cellStyles>',
            ),
        ),
    )

  const cellXf = (map: Map<string, string>, address: string) => {
    const s = Number(new RegExp(`<c r="${address}"[^>]*? s="(\\d+)"`).exec(map.get(sheet)!)![1])
    return ids(map.get(styles)!, "cellXfs")[s]!
  }

  it("keeps named styles, the format's parent and its pivot button", async () => {
    const map = await saved(await named())
    expect(map.get(styles)).toContain('<cellStyle name="Mine" xfId="1"/>')
    const parent = ids(map.get(styles)!, "cellStyleXfs")[1]!
    expect(parent).toContain('numFmtId="10"')
    expect(parent).not.toContain('fontId="0"')
    const xf = cellXf(map, "A1")
    expect(xf).toContain('xfId="1"')
    expect(xf).toContain('pivotButton="true"')
    // The cell has the default font, not the named style's italic one.
    expect(xf).toContain('applyFont="true"')
  })

  it("keeps the named style of a cell whose formatting was edited", async () => {
    const workbook = await openXlsx(await named())
    const cell = workbook.sheets[0]!.cells!.get("0,0")!
    cell.style = { ...cell.style, font: { bold: true } }
    const out = await saveXlsx(workbook)
    await validatePackage(out)
    const xf = cellXf(await parts(out), "A1")
    expect(xf).toContain('xfId="1"')
    expect(xf).toContain('applyFont="true"')
  })

  it("saves a cell format whose named style does not exist", async () => {
    const map = await parts(await named())
    const zip = new ZipWriter()
    for (const [path, xml] of map)
      zip.add(
        path,
        new TextEncoder().encode(
          path === styles ? xml.replace(/(<cellXfs.*?)xfId="1"/s, '$1xfId="99"') : xml,
        ),
      )
    const xf = cellXf(await saved(await zip.build()), "A1")
    expect(xf).toContain('xfId="0"')
  })

  it("drops the named style link of a cell copied into another workbook", async () => {
    const source = await openXlsx(await named())
    const target = await openXlsx(await named())
    copySheetToWorkbook(source.sheets[0]!, target, "Copy")
    const out = await saveXlsx(target)
    await validatePackage(out)
    const map = await parts(out)
    const xfOf = (path: string) =>
      ids(map.get(styles)!, "cellXfs")[Number(/ s="(\d+)"/.exec(map.get(path)!)![1])]!
    expect(xfOf(sheet)).toContain('xfId="1"')
    const copied = xfOf("xl/worksheets/sheet2.xml")
    expect(copied).toContain('xfId="0"')
    expect(copied).toContain('pivotButton="true"')
  })

  it("keeps a formula that always recalculates, also after rows move", async () => {
    const bytes = await build(
      { sheets: [{ name: "S", cells: new Map([["0,0", { formula: "NOW()" }]]) }] },
      replace(sheet, "<f>", '<f ca="1">'),
    )
    expect((await saved(bytes)).get(sheet)).toContain('<f ca="1">NOW()</f>')
    const workbook = await openXlsx(bytes)
    insertRows(workbook.sheets[0]!, 0, 1)
    expect((await parts(await saveXlsx(workbook))).get(sheet)).toContain('<f ca="1">NOW()</f>')
  })

  it("keeps a measured row height without making it a custom one", async () => {
    const bytes = await source(replace(sheet, '<row r="2"', '<row r="2" ht="31.5"'))
    const map = await saved(bytes)
    expect(map.get(sheet)).toContain('<row r="2" ht="31.5">')
    expect(map.get(sheet)).not.toContain("customHeight")
    expect((await readXlsx(bytes)).sheets[0]!.rowDefs).toBeUndefined()
  })
})
