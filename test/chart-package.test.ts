import { expect, it } from "vitest"
import { cloneChart } from "../src/xlsx/chart-clone"
import type { Chart, ChartSeries, SheetChart } from "../src/_types"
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

it("inherits shape and bubble size for undefined overrides and removes them for null", () => {
  const source: Chart = {
    kinds: ["bar3D", "bubble"],
    seriesCount: 2,
    series: [
      { kind: "bar3D", index: 0, valuesRef: "B1:B2", shape3D: "cone" },
      { kind: "bubble", index: 0, valuesRef: "C1:C2", bubbleSizeRef: "D1:D2" },
    ],
  }
  const { anchor } = lineChart()
  const inherited = cloneChart(source, {
    anchor,
    seriesOverrides: [{ shape3D: undefined }, { bubbleSize: undefined }],
  })
  expect(inherited.series).toEqual([
    { values: "B1:B2", shape3D: "cone" },
    { values: "C1:C2", bubbleSize: "D1:D2" },
  ])
  const removed = cloneChart(source, {
    anchor,
    seriesOverrides: [{ shape3D: null }, { bubbleSize: null }],
  })
  expect(removed.series).toStrictEqual([{ values: "B1:B2" }, { values: "C1:C2" }])
})

it.each(["ABCDEF", { theme: "accent1", lumMod: 75000, alpha: 40000 }] as const)(
  "writes, reads and clones chart colors including %j",
  (color) => {
    const marker = { fill: color, line: color }
    const dataLabels = { fontColor: color, fillColor: color, borderColor: color }
    const series: ChartSeries = {
      values: "Data!A1:A2",
      color,
      marker,
      dataLabels,
      dataPoints: [{ idx: 0, fillColor: color, borderColor: color, marker }],
      trendlines: [{ type: "linear", lineColor: color }],
      errorBars: [{ direction: "y", type: "plus", valType: "stdErr", lineColor: color }],
    }
    const chart: SheetChart = {
      ...lineChart(),
      series: [series],
      title: "Sales",
      titleColor: color,
      titleFillColor: color,
      titleBorderColor: color,
      legendFontColor: color,
      legendFillColor: color,
      legendBorderColor: color,
      legendEntries: [{ idx: 0, color }],
      chartSpaceFillColor: color,
      chartSpaceBorderColor: color,
      plotAreaFillColor: color,
      plotAreaBorderColor: color,
      dataTable: dataLabels,
      dataLabels,
      axes: {
        x: {
          title: "Month",
          labelColor: color,
          axisTitleColor: color,
          axisTitleFillColor: color,
          axisTitleBorderColor: color,
        },
      },
    }
    const xml = writeChart(chart, "Data").chartXml
    const parsed = parseChart(xml)!
    expect(cloneChart(parsed, { anchor: chart.anchor })).toMatchObject(chart)
  },
)

function chartWithText(extra: string): SheetChart {
  const text = "A" + extra + 'B<&"📊'
  const numberFormat = { formatCode: "0" + extra + ".00" }
  return {
    ...lineChart(),
    lang: "en" + extra + "US",
    title: text,
    titleFontFamily: text,
    legendEntries: [{ idx: 0, fontFamily: text }],
    dataLabels: { separator: text, numberFormat, fontFamily: text },
    series: [
      {
        name: text,
        values: "A1:" + extra + "A2",
        categories: "Data!B1:" + extra + "B2",
        trendlines: [{ type: "linear", name: text }],
      },
    ],
    axes: { y: { title: text, numberFormat, dispUnits: { unit: "millions", customLabel: text } } },
  }
}

const illegal = "\0\u0001\u000b\u001f\ufffe\uffff\ud800-\udfff"

it("drops illegal XML characters from chart text, formulas and attributes", () => {
  const clean = writeChart(chartWithText("-"), "Data")
  const dirty = writeChart(chartWithText(illegal), "Data")
  expect(dirty.chartXml).toEqual(clean.chartXml)
})

it("writes an untyped number where a chart takes text", () => {
  const untyped = { ...lineChart(), title: 2026 as unknown as string }
  expect(writeChart(untyped, "Data")).toEqual(writeChart({ ...lineChart(), title: "2026" }, "Data"))
})

it("drops illegal XML characters from the descriptions of drawings", async () => {
  const altText = "A\0\u0001B"
  const from = { row: 0, col: 0 }
  const image = {
    data: new Uint8Array([1]),
    type: "png" as const,
    anchor: { from },
    altText,
    title: altText,
  }
  const bytes = await writeXlsx({
    sheets: [
      {
        name: "Data",
        rows: [[1], [2]],
        images: [image],
        textBoxes: [{ text: "T", anchor: { from }, altText, title: altText }],
        charts: [{ ...lineChart(), altText, frameTitle: altText }],
      },
    ],
  })
  const xml = new TextDecoder().decode(
    await new ZipReader(bytes).extract("xl/drawings/drawing1.xml"),
  )
  expect(xml.match(/(?:descr|title)="AB"/g)).toHaveLength(6)
})

it("drops illegal XML characters before quoting a sheet name", () => {
  expect(writeChart(lineChart(), "Da\0ta")).toEqual(writeChart(lineChart(), "Data"))
})
