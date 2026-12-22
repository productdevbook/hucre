import {
  addChart,
  type Chart,
  type ChartColor,
  chartKindToWriteKind,
  type ChartLocation,
  cloneChart,
  getCharts,
  readXlsx,
  type Sheet,
  toWriteOptions,
  type Workbook,
  type WriteChartKind,
  writeXlsx,
} from "../../../src/index.ts"
import { fill, find, findAll, pressed, saveFile } from "#app/scripts/dom"
import { markup } from "#shared/html"
import { drawChart, type DrawnSeries, palette } from "./drawing.ts"
import { sales } from "./samples.ts"

const reference = /^(?:(?:'((?:[^']|'')+)'|([^!]+))!)?\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/

const columnIndex = (letters: string) =>
  [...letters].reduce((index, letter) => index * 26 + letter.charCodeAt(0) - 64, 0) - 1

function valuesAt(ref: string | undefined, workbook: Workbook, home: Sheet): unknown[] {
  const match = reference.exec(ref ?? "")
  if (!match) return []
  const [, quoted, bare, firstColumn, firstRow, lastColumn = firstColumn, lastRow = firstRow] =
    match
  const name = quoted?.replaceAll("''", "'") ?? bare
  const sheet = workbook.sheets.find((candidate) => candidate.name === name) ?? home
  return sheet.rows
    .slice(Number(firstRow) - 1, Number(lastRow))
    .slice(0, 60)
    .flatMap((row) =>
      Array.from(
        { length: columnIndex(lastColumn) - columnIndex(firstColumn) + 1 },
        (_, i) => row[columnIndex(firstColumn) + i] ?? null,
      ),
    )
}

const hexOf = (color: ChartColor | undefined) => (typeof color === "string" ? color : undefined)

const anchorOf = (chart: Chart) => ({ from: chart.anchor?.from ?? { row: 1, col: 1 } })

function writableKind(chart: Chart): WriteChartKind | undefined {
  if (!chart.kinds.some((kind) => chartKindToWriteKind(kind))) return undefined
  try {
    return cloneChart(chart, { anchor: anchorOf(chart) }).type
  } catch {
    return undefined
  }
}

interface Draft {
  title: string
  color: string
  kind: WriteChartKind
  edited: boolean
}

export function startCharts() {
  const title = find<HTMLInputElement>("#chart-title")
  const color = find<HTMLInputElement>("#chart-color")
  const kinds = find("#chart-kinds")
  const list = find("#chart-list")
  const status = find("#chart-status")
  let workbook: Workbook = { sheets: [] }
  let charts: ChartLocation[] = []
  let index = 0
  let drafts: Draft[] = []
  let fileName = ""
  let reads = 0

  const seriesOf = ({ chart, sheet }: ChartLocation, firstColor?: string): DrawnSeries[] =>
    (chart.series ?? []).map((series, i) => ({
      name: series.name ?? `Series ${i + 1}`,
      values: valuesAt(series.valuesRef, workbook, sheet),
      categories: valuesAt(series.categoriesRef, workbook, sheet),
      color: (i === 0 && firstColor) || hexOf(series.color) || palette[i % palette.length],
    }))

  const drawCopy = () => {
    const { kind, title, color } = drafts[index]
    fill(find("#chart-copy"), drawChart(kind, title, seriesOf(charts[index], color)))
    for (const button of findAll("button", kinds)) {
      button.setAttribute("aria-pressed", String(button.dataset.value === kind))
    }
  }

  const show = () => {
    const location = charts[index]
    const { chart } = location
    const own = writableKind(chart)
    title.value = drafts[index].title
    color.value = `#${drafts[index].color.toLowerCase()}`
    fill(find("#chart-source"), drawChart(own ?? "column", chart.title ?? "", seriesOf(location)))
    status.textContent = own
      ? ""
      : `The writer cannot make a ${chart.kinds.join(", ")} chart. It is drawn here as columns; pick another kind for your copy.`
    list.hidden = charts.length < 2
    fill(
      list,
      markup`${charts.map(
        (other, i) =>
          markup`<button type="button" data-index="${i}" aria-pressed="${i === index}">${other.chart.title || `Chart ${i + 1}`}</button>`,
      )}`,
    )
    drawCopy()
  }

  const change = (values: Partial<Draft>) => {
    Object.assign(drafts[index], values, { edited: true })
    drawCopy()
  }

  const use = async (name: string, bytes: () => Promise<Uint8Array>) => {
    const mine = ++reads
    try {
      const opened = await readXlsx(await bytes(), { readStyles: true })
      if (mine !== reads) return
      const found = getCharts(opened).filter(({ chart }) => chart.series?.length)
      if (!found.length) {
        status.textContent = `${name} has no charts.`
        return
      }
      workbook = opened
      charts = found
      drafts = found.map(({ chart }) => ({
        title: chart.title ?? "",
        color: hexOf(chart.series?.[0]?.color) ?? palette[0],
        kind: writableKind(chart) ?? "column",
        edited: false,
      }))
      index = 0
      fileName = name
      find("#chart-file").textContent = name
      show()
    } catch (error) {
      if (mine !== reads) return
      status.textContent = `${name} could not be read. ${error instanceof Error ? error.message : error}`
    }
  }

  const save = async () => {
    try {
      const options = toWriteOptions(workbook)
      charts.forEach(({ chart, sheetIndex }, i) => {
        const { title, color, kind, edited } = drafts[i]
        const chosen = i === index || edited
        if (!chosen && !writableKind(chart)) return
        addChart(
          options.sheets[sheetIndex],
          cloneChart(chart, {
            anchor: anchorOf(chart),
            ...(chosen
              ? {
                  type: kind,
                  title: title || null,
                  seriesOverrides: [{ color }],
                }
              : {}),
          }),
        )
      })
      saveFile(`${fileName.replace(/\.[^.]+$/, "")}-copy.xlsx`, await writeXlsx(options))
    } catch (error) {
      status.textContent = error instanceof Error ? error.message : String(error)
    }
  }

  kinds.addEventListener("click", (event) => {
    const button = pressed(event)
    if (!button) return
    change({ kind: button.dataset.value as WriteChartKind })
  })
  list.addEventListener("click", (event) => {
    const button = pressed(event)
    if (!button) return
    index = Number(button.dataset.index)
    show()
  })
  title.addEventListener("input", () => change({ title: title.value }))
  color.addEventListener("input", () => change({ color: color.value.slice(1).toUpperCase() }))
  const picker = find<HTMLInputElement>("#chart-open")
  picker.addEventListener("change", () => {
    const file = picker.files?.[0]
    if (file) void use(file.name, async () => new Uint8Array(await file.arrayBuffer()))
    picker.value = ""
  })
  find("#chart-save").addEventListener("click", save)
  void use("sales.xlsx", sales)
}
