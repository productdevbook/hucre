import type { WriteChartKind } from "../../../src/index.ts"
import { number } from "#shared/format"
import { markup, type Markup, when } from "#shared/html"

export interface DrawnSeries {
  name: string
  values: unknown[]
  categories: unknown[]
  color: string
}

export const palette = ["04704E", "F4B93A", "3F73E0", "B23A6C", "E2673A", "8D9A94"]

const left = 52
const right = 580
const top = 66
const bottom = 270
const ticks = [0, 1, 2, 3, 4]

const amount = (value: unknown) => Number(value) || 0

const text = (
  x: number,
  y: number,
  value: string,
  anchor: "start" | "middle" | "end" = "middle",
  size = 14,
  weight = 400,
) =>
  markup`<text x="${x}" y="${y}" text-anchor="${anchor}" font-size="${size}" font-weight="${weight}" fill="#14211c">${value}</text>`

const swatch = (x: number, y: number, color: string) =>
  markup`<rect x="${x}" y="${y}" width="14" height="14" fill="#${color}"/>`

const nameAt = (series: DrawnSeries[], i: number) =>
  String(series[0]?.categories[i] ?? i + 1).slice(0, 12)

interface Axis {
  low: number
  high: number
}

function axisFor(least: number, most: number): Axis {
  const unit = 10 ** Math.floor(Math.log10((most - least || 1) / 4))
  const step = [1, 2, 2.5, 5, 10, 20]
    .map((size) => size * unit)
    .find((size) => (Math.floor(least / size) + 4) * size >= most)!
  const low = Math.floor(least / step) * step
  return { low, high: low + 4 * step }
}

function axisOf(series: DrawnSeries[]): Axis {
  const values = series.flatMap((one) => one.values.map(amount))
  const least = Math.min(0, ...values)
  return axisFor(least, Math.max(least < 0 ? 0 : 1, ...values))
}

function scatterAxis(series: DrawnSeries[]): Axis | undefined {
  const values = series.flatMap(({ categories }) => categories)
  if (!values.length || !values.every((value) => typeof value === "number")) return undefined
  return axisFor(Math.min(...values), Math.max(...values))
}

const tickValue = ({ low, high }: Axis, tick: number) => low + ((high - low) * tick) / 4

function pie(series: DrawnSeries[], hole: boolean): Markup {
  const [first] = series
  if (!first) return markup``
  const values = first.values.map((value) => Math.max(0, amount(value)))
  const sum = values.reduce((total, value) => total + value, 0) || 1
  const others = palette.filter((color) => color !== first.color)
  const point = (angle: number) => `${230 + Math.cos(angle) * 112} ${186 + Math.sin(angle) * 112}`
  let start = -Math.PI / 2
  const slices = values.map((value, i) => {
    const end = start + Math.min(value / sum, 0.9999) * 2 * Math.PI
    const color = i ? others[(i - 1) % others.length] : first.color
    const slice = markup`<path d="M230 186L${point(start)}A112 112 0 ${end - start > Math.PI ? 1 : 0} 1 ${point(end)}Z" fill="#${color}"/>${when(i < 8, markup`${swatch(400, 92 + i * 25, color)}${text(423, 104 + i * 25, nameAt(series, i), "start")}`)}`
    start = end
    return slice
  })
  return markup`${slices}${when(hole, markup`<circle cx="230" cy="186" r="58" fill="#fff"/>`)}`
}

function bars(series: DrawnSeries[], count: number, axis: Axis): Markup {
  const from = 110
  const room = right - from
  const band = (bottom - top) / count
  const thickness = (band * 0.7) / series.length
  const x = (value: number) => from + ((value - axis.low) / (axis.high - axis.low)) * room
  return markup`${ticks.map((tick) => {
    const value = tickValue(axis, tick)
    return markup`<path d="M${x(value)} ${top}V${bottom}" stroke="#dfe5e2"/>${text(x(value), bottom + 20, number(value), "middle", 13)}`
  })}${Array.from({ length: count }, (_, i) => [
    text(from - 10, top + band * (i + 0.5) + 5, nameAt(series, i), "end"),
    ...series.map(
      ({ values, color }, j) =>
        markup`<rect x="${x(Math.min(0, amount(values[i])))}" y="${top + band * (i + 0.15) + thickness * j}" width="${Math.abs(x(amount(values[i])) - x(0))}" height="${thickness}" fill="#${color}"/>`,
    ),
  ])}`
}

function upright(kind: WriteChartKind, series: DrawnSeries[], count: number, axis: Axis): Markup {
  const band = (right - left) / count
  const thickness = (band * 0.7) / series.length
  const x = (i: number) => left + band * (i + 0.5)
  const y = (value: unknown) =>
    bottom - ((amount(value) - axis.low) / (axis.high - axis.low)) * (bottom - top)
  const zero = y(0)
  const every = Math.ceil(count / 12)
  const across = kind === "scatter" ? scatterAxis(series) : undefined
  const along = (value: number, { low, high }: Axis) =>
    left + ((value - low) / (high - low)) * (right - left)
  const labels = across
    ? ticks.map((tick) =>
        text(along(tickValue(across, tick), across), bottom + 20, number(tickValue(across, tick))),
      )
    : Array.from({ length: Math.ceil(count / every) }, (_, i) =>
        text(x(i * every), bottom + 20, nameAt(series, i * every)),
      )
  const shapes = series.map(({ values, categories, color }, j) => {
    const line = values.map((value, i) => `${x(i)} ${y(value)}`).join("L")
    switch (kind) {
      case "column":
        return values.map(
          (value, i) =>
            markup`<rect x="${left + band * (i + 0.15) + thickness * j}" y="${Math.min(zero, y(value))}" width="${thickness}" height="${Math.abs(zero - y(value))}" fill="#${color}"/>`,
        )
      case "scatter":
        return values.map(
          (value, i) =>
            markup`<circle cx="${across ? along(amount(categories[i]), across) : x(i)}" cy="${y(value)}" r="7" fill="#${color}"/>`,
        )
      case "area":
        return markup`<path d="M${x(0)} ${zero}L${line}L${x(values.length - 1)} ${zero}Z" fill="#${color}" opacity=".75"/>`
      default:
        return markup`<path d="M${line}" fill="none" stroke="#${color}" stroke-width="5" stroke-linejoin="round" stroke-linecap="round"/>`
    }
  })
  return markup`${ticks.map(
    (tick) =>
      markup`<path d="M${left} ${y(tickValue(axis, tick))}H${right}" stroke="#dfe5e2"/>${text(left - 8, y(tickValue(axis, tick)) + 5, number(tickValue(axis, tick)), "end", 13)}`,
  )}${labels}${shapes}`
}

function legend(series: DrawnSeries[]): Markup {
  let x = left
  return markup`${series.slice(0, 5).map(({ name, color }) => {
    const label = name.slice(0, 16)
    const item = markup`${swatch(x, 304, color)}${text(x + 21, 316, label, "start")}`
    x += 48 + label.length * 8.5
    return item
  })}`
}

export function drawChart(kind: WriteChartKind, title: string, series: DrawnSeries[]): Markup {
  const round = kind === "pie" || kind === "doughnut"
  const count = Math.max(1, ...series.map(({ values }) => values.length))
  const plot = round
    ? pie(series, kind === "doughnut")
    : kind === "bar"
      ? bars(series, count, axisOf(series))
      : upright(kind, series, count, axisOf(series))
  return markup`<svg viewBox="0 0 600 330" role="img" aria-label="${kind} chart: ${title || "no title"}">${text(300, 36, title, "middle", 21, 700)}${plot}${when(!round, legend(series))}</svg>`
}
