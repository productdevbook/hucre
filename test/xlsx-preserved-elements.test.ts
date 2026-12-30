import { describe, expect, it } from "vitest"
import { openXlsx, saveXlsx, writeXlsx } from "../src/index"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"
import { validatePackage } from "./_xlsx-package"

const x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
const xm = "http://schemas.microsoft.com/office/excel/2006/main"
const paired = "{11111111-1111-1111-1111-111111111111}"
const alone = "{22222222-2222-2222-2222-222222222222}"
const icons = (id: string, range: string) =>
  `<x14:conditionalFormatting xmlns:xm="${xm}"><x14:cfRule type="iconSet" priority="9" id="${id}"><x14:iconSet iconSet="3Triangles"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo></x14:iconSet></x14:cfRule><xm:sqref>${range}</xm:sqref></x14:conditionalFormatting>`

async function source() {
  const book = new ZipReader(
    await writeXlsx({
      sheets: [
        {
          name: "S",
          rows: [[1], [2]],
          merges: ["B1:C1"],
          protection: { sheet: true },
          conditionalRules: [
            { type: "cellIs", range: "A1:A2", operator: "greaterThan", formula: "1", priority: 1 },
          ],
          pageSetup: { orientation: "landscape" },
        },
      ],
    }),
  )
  const zip = new ZipWriter()
  for (const path of book.entries()) {
    let data = await book.extract(path)
    if (path === "xl/worksheets/sheet1.xml")
      data = new TextEncoder().encode(
        new TextDecoder()
          .decode(data)
          .replace("</sheetData>", '</sheetData><sheetCalcPr fullCalcOnLoad="1"/>')
          .replace(
            "<mergeCells",
            '<protectedRanges><protectedRange sqref="A1" name="r"/></protectedRanges><scenarios><scenario name="s"><inputCells r="A1" val="1" numFmtId="180"/></scenario></scenarios><sortState ref="A1:A2"><sortCondition ref="A1:A2"/></sortState><dataConsolidate function="sum"/><mergeCells',
          )
          .replace("</mergeCells>", '</mergeCells><phoneticPr fontId="7" type="noConversion"/>')
          .replace(
            "</cfRule>",
            `<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="${x14}"><x14:id>${paired}</x14:id></ext></extLst></cfRule>`,
          )
          .replace(
            "</worksheet>",
            `<extLst><ext uri="{78C0D931-6437-407D-A8EE-F0AAD7539E65}" xmlns:x14="${x14}"><x14:conditionalFormattings>${icons(paired, "A1:A2")}${icons(alone, "D1:D2")}</x14:conditionalFormattings></ext></extLst></worksheet>`,
          )
          .replace("</pageMargins>", "</pageMargins>")
          .replace(
            /(<pageSetup [^>]*\/>)/,
            '$1<cellWatches><cellWatch r="A1"/></cellWatches><ignoredErrors><ignoredError sqref="A1" numberStoredAsText="1"/></ignoredErrors>',
          ),
      )
    zip.add(path, data)
  }
  return zip.build()
}

async function sheet(bytes: Uint8Array) {
  const zip = await validatePackage(bytes)
  return new TextDecoder().decode(await zip.extract("xl/worksheets/sheet1.xml"))
}

describe("unmodeled worksheet elements", () => {
  it("keeps them in schema order on every save", async () => {
    const book = await openXlsx(await source())
    const first = await saveXlsx(book)
    for (const bytes of [first, await saveXlsx(await openXlsx(first))]) {
      const xml = await sheet(bytes)
      const order = [
        "<sheetData",
        "<sheetCalcPr",
        "<sheetProtection",
        "<protectedRanges",
        "<scenarios",
        "<sortState",
        "<dataConsolidate",
        "<mergeCells",
        "<phoneticPr",
        "<conditionalFormatting",
        "<pageSetup",
        "<cellWatches",
        "<ignoredErrors",
        "<extLst",
      ].map((tag) => xml.lastIndexOf(tag))
      expect(order).not.toContain(-1)
      // The rule's own extLst precedes the sheet's.
      expect(order).toEqual(order.toSorted((a, b) => a - b))
      expect(xml).toContain('fontId="0"')
      expect(xml).not.toContain('numFmtId="180"')
      expect(xml).toContain(`<x14:id>${paired}</x14:id>`)
      expect(xml.match(/<x14:conditionalFormatting[ >]/g)).toHaveLength(2)
    }
  })

  it.each(["changed", "removed"])("drops the x14 half of a %s rule only", async (edit) => {
    const book = await openXlsx(await source())
    if (edit === "changed") book.sheets[0].conditionalRules![0].formula = "5"
    else book.sheets[0].conditionalRules = []
    const xml = await sheet(await saveXlsx(book))
    expect(xml).not.toContain(paired)
    expect(xml).toContain(alone)
  })

  /** `count` rules on one range, all paired, the last two sharing a priority. */
  async function manyRules(count: number) {
    const book = new ZipReader(await writeXlsx({ sheets: [{ name: "S", rows: [[1]] }] }))
    const zip = new ZipWriter()
    const id = (i: number) => "{00000000-0000-0000-0000-" + String(i).padStart(12, "0") + "}"
    const main = Array.from(
      { length: count },
      (_, i) =>
        `<cfRule type="cellIs" priority="${Math.min(i + 1, count - 1)}" operator="greaterThan"><formula>${i}</formula><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="${x14}"><x14:id>${id(i)}</x14:id></ext></extLst></cfRule>`,
    ).join("")
    const halves = Array.from({ length: count }, (_, i) => icons(id(i), "A1")).join("")
    const before = `</sheetData><conditionalFormatting sqref="A1">${main}</conditionalFormatting>`
    const after = `<extLst><ext uri="{78C0D931-6437-407D-A8EE-F0AAD7539E65}" xmlns:x14="${x14}"><x14:conditionalFormattings>${halves}</x14:conditionalFormattings></ext></extLst></worksheet>`
    for (const path of book.entries()) {
      let data = await book.extract(path)
      if (path === "xl/worksheets/sheet1.xml")
        data = new TextEncoder().encode(
          new TextDecoder()
            .decode(data)
            .replace("</sheetData>", () => before)
            .replace("</worksheet>", () => after),
        )
      zip.add(path, data)
    }
    return { bytes: await zip.build(), id }
  }

  it("tells apart rules that share a priority", async () => {
    const { bytes, id } = await manyRules(3)
    const book = await openXlsx(bytes)
    book.sheets[0].conditionalRules![2].formula = "9"
    const xml = await sheet(await saveXlsx(book))
    for (const kept of [id(0), id(1)])
      expect(xml.split("<x14:id>" + kept + "</x14:id>")).toHaveLength(2)
    expect(xml).not.toContain(id(2))
  })

  it("reads each rule a fixed number of times when pairing", async () => {
    const { bytes } = await manyRules(1000)
    const book = await openXlsx(bytes)
    let reads = 0
    book.sheets[0].conditionalRules = book.sheets[0].conditionalRules!.map(
      (rule) =>
        new Proxy(rule, {
          get(target, key, receiver) {
            if (key === "priority") reads++
            return Reflect.get(target, key, receiver)
          },
        }),
    )
    const xml = await sheet(await saveXlsx(book))
    expect(xml.split("<x14:id>")).toHaveLength(1001)
    expect(reads).toBeLessThan(10_000)
  })
})
