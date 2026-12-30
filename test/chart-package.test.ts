import { expect, it } from "vitest"
import type { SheetChart } from "../src/_types"
import { getCharts } from "../src/xlsx/chart-helpers"
import { parseChart } from "../src/xlsx/chart-reader"
import { writeChart } from "../src/xlsx/chart-writer"
import { readXlsx } from "../src/xlsx/reader"
import { openXlsx, saveXlsx } from "../src/xlsx/roundtrip"
import { writeXlsx } from "../src/xlsx/writer"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"

function lineChart(): SheetChart {
  return {
    type: "line",
    anchor: { from: { row: 4, col: 5 } },
    series: [{ values: "A1:A2", stroke: { dash: "solid" } }],
  }
}

const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
const drawing = "xl/drawings/drawing1.xml"
const drawingLinks = "xl/drawings/_rels/drawing1.xml.rels"

async function chartPackage(changes: Record<string, (xml: string) => string>) {
  const bytes = await writeXlsx({
    sheets: [{ name: "Data", rows: [[1], [2]], charts: [lineChart()] }],
  })
  const input = new ZipReader(bytes)
  const output = new ZipWriter()
  const decoder = new TextDecoder()
  const encoder = new TextEncoder()
  for (const path of input.entries()) {
    const data = await input.extract(path)
    const change = changes[path]
    output.add(path, change ? encoder.encode(change(decoder.decode(data))) : data)
  }
  return output.build()
}

it("retains explicit solid series strokes and omits unrecognized legend positions", () => {
  const chart = lineChart()
  Reflect.set(chart, "legend", "sideways")
  const { chartXml } = writeChart(chart, "Data")
  expect(chartXml).not.toContain("<c:legend>")
  expect(parseChart(chartXml)?.series?.[0].stroke).toEqual({ dash: "solid" })
})

it("rejects an unsupported chart family before emitting a plot", () => {
  const chart = lineChart()
  Reflect.set(chart, "type", "radar")
  expect(() => writeChart(chart, "Data")).toThrow("Unsupported chart type: radar")
})

it("finds the first usable unqualified chart ID in a group and ignores duplicate anchors", async () => {
  const bytes = await chartPackage({
    [drawing]: (xml) =>
      xml.replace(
        "<xdr:twoCellAnchor",
        `<xdr:extLst/>
      <xdr:absoluteAnchor><xdr:grpSp xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
        <c:chart/><c:chart id="rId1"/>
      </xdr:grpSp></xdr:absoluteAnchor><xdr:twoCellAnchor`,
      ),
  })
  const charts = getCharts(await readXlsx(bytes))
  expect(charts).toHaveLength(1)
  expect(charts[0].chart.anchor).toBeUndefined()
  expect(charts[0].chart.series?.[0].valuesRef).toBe("Data!A1:A2")
})

it("keeps chart sheet visibility and worksheet chart indexes across hidden tabs", async () => {
  const bytes = await chartPackage({
    "xl/workbook.xml": (xml) =>
      xml.replace(
        "<sheets>",
        `<sheets>
      <sheet name="History" state="hidden" sheetId="2" r:id="chartA"/>
      <sheet name="Archive" state="veryHidden" sheetId="3" r:id="chartB"/>`,
      ),
    "xl/_rels/workbook.xml.rels": (xml) =>
      xml.replace(
        "</Relationships>",
        `
      <Relationship Id="chartA" Type="${rel}/chartsheet" Target="chartsheets/sheet1.xml"/>
      <Relationship Id="chartB" Type="${rel}/chartsheet" Target="chartsheets/sheet2.xml"/>
      </Relationships>`,
      ),
  })
  const workbook = await readXlsx(bytes)
  expect(workbook.sheets[0]).toMatchObject({ kind: "chartsheet", hidden: true })
  expect(workbook.sheets[1]).toMatchObject({ kind: "chartsheet", veryHidden: true })
  expect(getCharts(workbook)).toMatchObject([{ sheetIndex: 2, sheetName: "Data" }])
})

it("preserves chart links when a filtered workbook has a missing tab and a dangling drawing", async () => {
  const bytes = await chartPackage({
    "xl/workbook.xml": (xml) =>
      xml.replace("<sheets>", '<sheets><sheet name="Missing" sheetId="2" r:id="missing"/>'),
    "xl/worksheets/_rels/sheet1.xml.rels": (xml) =>
      xml.replace(
        "</Relationships>",
        `<Relationship Id="missing" Type="${rel}/drawing" Target="../drawings/missing.xml"/></Relationships>`,
      ),
    [drawingLinks]: (xml) =>
      xml.replace(
        "</Relationships>",
        `<Relationship Id="external" Type="${rel}/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>`,
      ),
  })
  const opened = await openXlsx(bytes, { sheets: ["Data"] })
  opened.sheets[0].rows[0][0] = 77
  const saved = await saveXlsx(opened)
  const workbook = await readXlsx(saved)
  expect(workbook.sheets[0].rows[0][0]).toBe(77)
  expect(getCharts(workbook)).toMatchObject([{ sheetIndex: 0, chart: { kinds: ["line"] } }])
  const links = await new ZipReader(saved).extract(drawingLinks)
  expect(new TextDecoder().decode(links)).toContain('TargetMode="External"')
})
