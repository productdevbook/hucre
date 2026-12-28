import { describe, expect, it } from "vitest"
import { cloneSheet } from "../src/sheet-ops"
import type { ConditionalRule, WriteSheet } from "../src/_types"
import { readXlsx } from "../src/xlsx/reader"
import { openXlsx, saveXlsx } from "../src/xlsx/roundtrip"
import { writeXlsxStream } from "../src/xlsx/stream-writer"
import { writeXlsx } from "../src/xlsx/writer"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"

const SHEET_PATH = "xl/worksheets/sheet1.xml"

function dataBar(range: string, gradient?: boolean): ConditionalRule {
  return {
    type: "dataBar",
    priority: 1,
    range,
    dataBar: {
      cfvo: [{ type: "num", value: "0" }, { type: "max" }],
      color: "FF87BE73",
      ...(gradient === undefined ? {} : { gradient }),
    },
  }
}

function sheetWith(rules: ConditionalRule[], extra: Partial<WriteSheet> = {}): WriteSheet {
  return { name: "Sheet1", rows: [[1], [2], [3]], conditionalRules: rules, ...extra }
}

async function sheetXml(data: Uint8Array): Promise<string> {
  return new TextDecoder().decode(await new ZipReader(data).extract(SHEET_PATH))
}

/** Rewrite the worksheet part, to read a spelling the writer does not use. */
async function editSheet(data: Uint8Array, edit: (xml: string) => string): Promise<Uint8Array> {
  const zip = new ZipReader(data)
  const out = new ZipWriter()
  for (const path of zip.entries()) {
    const bytes = await zip.extract(path)
    out.add(
      path,
      path === SHEET_PATH ? new TextEncoder().encode(edit(new TextDecoder().decode(bytes))) : bytes,
    )
  }
  return out.build()
}

const gradients = (sheet: { conditionalRules?: ConditionalRule[] }) =>
  sheet.conditionalRules!.map((rule) => rule.dataBar!.gradient)

describe("data bar solid fill (#696)", () => {
  it("links the rule to an x14 data bar with gradient off", async () => {
    const xml = await sheetXml(await writeXlsx({ sheets: [sheetWith([dataBar("F2:F20", false)])] }))

    const id = /<cfRule [^>]*>.*?<x14:id>([^<]+)<\/x14:id>.*?<\/cfRule>/.exec(xml)![1]
    expect(xml).toContain('<ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"')
    expect(xml).toContain('<ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"')
    expect(xml).toContain(
      `<x14:cfRule type="dataBar" id="${id}">` +
        '<x14:dataBar minLength="0" maxLength="100" gradient="0">' +
        '<x14:cfvo type="num"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="max"/>' +
        '<x14:axisColor rgb="FF000000"/>' +
        "</x14:dataBar></x14:cfRule><xm:sqref>F2:F20</xm:sqref>",
    )
  })

  it("escapes the range in the extension", async () => {
    const rule = dataBar('A1:A3</xm:sqref><x y="&', false)
    const xml = await sheetXml(await writeXlsx({ sheets: [sheetWith([rule])] }))

    expect(xml).toContain('<xm:sqref>A1:A3&lt;/xm:sqref&gt;&lt;x y="&amp;</xm:sqref>')
  })

  it("writes no formula for min and max thresholds that carry a value", async () => {
    const rule = dataBar("A1:A3", false)
    rule.dataBar!.cfvo = [
      { type: "min", value: "0" },
      { type: "max", value: "0" },
    ]
    const xml = await sheetXml(await writeXlsx({ sheets: [sheetWith([rule])] }))

    expect(xml).toContain('<x14:cfvo type="min"/><x14:cfvo type="max"/>')
  })

  it("writes no extension when gradient is left out or true", async () => {
    const unset = await sheetXml(await writeXlsx({ sheets: [sheetWith([dataBar("A1:A3")])] }))
    const on = await sheetXml(await writeXlsx({ sheets: [sheetWith([dataBar("A1:A3", true)])] }))

    expect(unset).not.toContain("extLst")
    expect(on).toBe(unset)
  })

  it("gives each solid bar its own id and reads each one back on its own rule", async () => {
    const data = await writeXlsx({
      sheets: [
        sheetWith([
          dataBar("A1:A3", false),
          dataBar("B1:B3"),
          dataBar("A1:A3", false),
          dataBar("C1:C3", false),
        ]),
      ],
    })
    const ids = [...(await sheetXml(data)).matchAll(/<x14:id>([^<]+)</g)].map((m) => m[1])
    expect(new Set(ids).size).toBe(3)

    // Rules sharing a range are written into one block, so they read back together.
    const { sheets } = await readXlsx(data)
    expect(sheets[0].conditionalRules!.map((r) => [r.range, r.dataBar!.gradient])).toEqual([
      ["A1:A3", false],
      ["A1:A3", false],
      ["B1:B3", undefined],
      ["C1:C3", false],
    ])
  })

  it("shares one extLst with sparklines", async () => {
    const data = await writeXlsx({
      sheets: [
        sheetWith([dataBar("A1:A3", false)], {
          sparklines: [{ location: "B1", dataRange: "Sheet1!A1:A3" }],
        }),
      ],
    })
    const xml = await sheetXml(data)
    expect(xml.slice(xml.lastIndexOf("</conditionalFormatting>")).match(/<extLst>/g)).toHaveLength(
      1,
    )
    expect(xml).toMatch(/<\/extLst><\/worksheet>$/)

    const { sheets } = await readXlsx(data)
    expect(gradients(sheets[0])).toEqual([false])
    expect(sheets[0].sparklines).toHaveLength(1)
  })

  it("survives openXlsx → saveXlsx and cloneSheet", async () => {
    const data = await writeXlsx({ sheets: [sheetWith([dataBar("A1:A3", false)])] })
    const workbook = await openXlsx(data)
    expect(gradients(cloneSheet(workbook.sheets[0], "Copy"))).toEqual([false])

    const { sheets } = await readXlsx(await saveXlsx(workbook))
    expect(gradients(sheets[0])).toEqual([false])
  })

  it("is written by the streaming writer", async () => {
    const stream = writeXlsxStream([[1], [2], [3]], {
      name: "Sheet1",
      conditionalRules: [dataBar("A1:A3", false)],
    })
    const data = new Uint8Array(await new Response(stream).arrayBuffer())
    expect(await sheetXml(data)).toMatch(
      /<\/x14:conditionalFormattings><\/ext><\/extLst><\/worksheet>$/,
    )

    const { sheets } = await readXlsx(data)
    expect(gradients(sheets[0])).toEqual([false])
  })

  it.each([
    ['gradient="1"', undefined],
    ["", undefined],
    ['gradient="false"', false],
  ])("reads an x14 data bar with %j", async (attribute, expected) => {
    const data = await writeXlsx({ sheets: [sheetWith([dataBar("A1:A3", false)])] })
    const edited = await editSheet(data, (xml) => xml.replace('gradient="0"', attribute))

    const { sheets } = await readXlsx(edited)
    expect(sheets[0].conditionalRules).toHaveLength(1)
    expect(gradients(sheets[0])).toEqual([expected])
  })
})
