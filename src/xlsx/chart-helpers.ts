import type { Chart, Sheet, SheetChart, WriteSheet, Workbook } from "../_types"

/** An anchored chart and its position in the workbook. */
export interface ChartLocation {
  /** Reference to the sheet that owns the chart. Same identity as `workbook.sheets[sheetIndex]`. */
  sheet: Sheet
  /** Sheet name as declared in `xl/workbook.xml`. */
  sheetName: string
  /** 0-based position of the sheet inside `workbook.sheets`. */
  sheetIndex: number
  /** The parsed chart record. Same identity as `sheet.charts[chartIndex]`. */
  chart: Chart
  /** 0-based position of the chart inside `sheet.charts`. */
  chartIndex: number
}

/** List charts in workbook order, preserving each sheet's drawing order. */
export function getCharts(workbook: Workbook): ChartLocation[] {
  const out: ChartLocation[] = []
  for (let sheetIndex = 0; sheetIndex < workbook.sheets.length; sheetIndex++) {
    const sheet = workbook.sheets[sheetIndex]
    const charts = sheet.charts
    if (!charts || charts.length === 0) continue
    for (let chartIndex = 0; chartIndex < charts.length; chartIndex++) {
      out.push({
        sheet,
        sheetName: sheet.name,
        sheetIndex,
        chart: charts[chartIndex],
        chartIndex,
      })
    }
  }
  return out
}

/** Append a chart to a writable sheet and return the same chart object. */
export function addChart(sheet: WriteSheet, chart: SheetChart): SheetChart {
  if (!chart || typeof chart !== "object") {
    throw new TypeError("addChart: chart is required")
  }
  if (!chart.type) {
    throw new TypeError("addChart: chart.type is required")
  }
  if (!Array.isArray(chart.series) || chart.series.length === 0) {
    throw new TypeError("addChart: chart.series must contain at least one entry")
  }
  if (!chart.anchor || !chart.anchor.from) {
    throw new TypeError("addChart: chart.anchor.from is required")
  }
  const list = sheet.charts ?? (sheet.charts = [])
  list.push(chart)
  return chart
}
