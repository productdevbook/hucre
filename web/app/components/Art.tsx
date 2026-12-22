import { createElement, type ReactElement } from "react"

const shade = "rgba(16,22,32,.17)"
const green = "#0b8a61"
const blue = "#3f73e0"
const plum = "#b23a6c"
const yellow = "#f4b93a"
const dark = "#24362f"
const pale = "#e9eeec"
const mint = "#9fdcc2"
const orange = "#e2673a"
const white = "#fff"
const grey = "#8d9a94"
const silver = "#b9c5bf"
const sky = "#c9d8f8"

const rect = (x: number, y: number, width: number, height: number, fill: string, rx?: number) => (
  <rect x={x} y={y} width={width} height={height} fill={fill} rx={rx} />
)
const path = (d: string, fill: string) => <path d={d} fill={fill} />
const circle = (cx: number, cy: number, r: number, fill: string) => (
  <circle cx={cx} cy={cy} r={r} fill={fill} />
)
const label = (x: number, y: number, size: number, text: string, fill: string) => (
  <text x={x} y={y} fontWeight={700} fontSize={size} fill={fill} textAnchor="middle">
    {text}
  </text>
)

const drawings = {
  styles: [
    rect(8, 12, 80, 48, yellow, 3),
    rect(80, 12, 8, 48, shade),
    label(44, 48, 34, "Aa", dark),
  ],
  formats: [
    rect(8, 8, 80, 12, pale),
    rect(8, 8, 52, 12, mint),
    rect(8, 24, 80, 12, pale),
    rect(8, 24, 74, 12, green),
    rect(8, 40, 80, 12, pale),
    rect(8, 40, 34, 12, mint),
    rect(8, 56, 80, 12, pale),
    rect(8, 56, 60, 12, green),
  ],
  tables: [
    rect(8, 8, 80, 56, pale, 3),
    rect(8, 8, 80, 15, blue, 3),
    rect(8, 18, 80, 5, blue),
    rect(8, 34, 80, 10, sky),
    rect(8, 54, 80, 10, sky),
    rect(34, 8, 2, 56, white),
    rect(61, 8, 2, 56, white),
    rect(82, 8, 6, 56, shade),
  ],
  images: [
    rect(10, 8, 76, 56, white, 3),
    rect(10, 8, 76, 56, "#8cc7ee", 3),
    circle(66, 24, 7, yellow),
    path("M10 64V48L32 28 52 50 62 41 86 60V64Z", green),
    path("M32 28 52 50 45 64H30Z", shade),
    rect(80, 8, 6, 56, shade),
  ],
  notes: [
    rect(8, 26, 44, 24, pale, 2),
    path("M42 26H52V36Z", orange),
    path("M50 8H88V44H62L52 54V44H50Z", yellow),
    rect(56, 17, 24, 4, dark),
    rect(56, 26, 17, 4, dark),
    rect(82, 8, 6, 36, shade),
  ],
  spark: [
    rect(8, 18, 80, 36, pale, 3),
    rect(14, 34, 8, 16, green),
    rect(25, 26, 8, 24, green),
    rect(36, 38, 8, 12, green),
    rect(47, 22, 8, 28, green),
    rect(58, 30, 8, 20, green),
    rect(69, 20, 8, 30, orange),
    rect(82, 18, 6, 36, shade),
  ],
  charts: [
    rect(8, 60, 80, 5, dark),
    rect(14, 34, 17, 26, mint),
    rect(39, 20, 17, 40, green),
    rect(64, 8, 17, 52, blue),
    rect(27, 34, 4, 26, shade),
    rect(52, 20, 4, 40, shade),
    rect(77, 8, 4, 52, shade),
  ],
  pivots: [
    rect(8, 8, 80, 56, pale, 3),
    rect(8, 8, 80, 14, plum, 3),
    rect(8, 8, 22, 56, plum, 3),
    path("M44 50H64V36H58L68 26 78 36H72V58H44Z", dark),
    rect(8, 58, 22, 6, shade),
  ],
  macros: [
    path("M18 6H64L80 22V66H18Z", pale),
    path("M64 6 80 22H64Z", silver),
    path("M36 30 60 44 36 58Z", plum),
    rect(74, 22, 6, 44, shade),
  ],
  slicers: [
    rect(18, 6, 60, 60, pale, 4),
    rect(18, 6, 60, 13, dark, 4),
    rect(24, 24, 48, 10, blue, 2),
    rect(24, 38, 48, 10, sky, 2),
    rect(24, 52, 48, 10, blue, 2),
    rect(72, 6, 6, 60, shade),
  ],
  timelines: [
    rect(8, 20, 80, 34, pale, 4),
    rect(15, 34, 66, 8, silver, 4),
    rect(32, 34, 30, 8, blue),
    circle(32, 38, 8, dark),
    circle(62, 38, 8, dark),
    rect(15, 25, 10, 4, grey),
    rect(43, 25, 10, 4, grey),
    rect(71, 25, 10, 4, grey),
  ],
  threads: [
    path("M8 8H62V36H26L16 45V36H8Z", mint),
    path("M34 28H88V58H80V67L70 58H34Z", green),
    rect(42, 38, 34, 4, white),
    rect(42, 47, 24, 4, white),
    rect(82, 28, 6, 30, shade),
  ],
  values: [
    rect(8, 18, 80, 36, white, 2),
    rect(8, 18, 80, 36, pale, 2),
    label(48, 46, 28, "=SUM", green),
  ],
  merges: [
    rect(8, 8, 80, 56, pale, 3),
    rect(8, 8, 80, 26, green),
    rect(8, 34, 80, 2, white),
    rect(34, 36, 2, 28, white),
    rect(60, 36, 2, 28, white),
    path("M28 21 38 14V28ZM68 21 58 14V28Z", white),
    rect(37, 19, 22, 4, white),
  ],
  valid: [
    rect(8, 8, 80, 22, pale, 3),
    rect(66, 8, 22, 22, dark, 3),
    path("M71 16H83L77 24Z", white),
    rect(8, 34, 80, 32, sky, 3),
    rect(8, 34, 80, 11, blue),
    rect(14, 51, 40, 4, dark),
    rect(14, 59, 28, 4, dark),
  ],
  freeze: [
    rect(8, 8, 80, 56, pale, 3),
    rect(8, 8, 80, 18, mint, 3),
    rect(8, 8, 20, 56, mint, 3),
    rect(8, 26, 80, 3, dark),
    rect(28, 8, 3, 56, dark),
  ],
  filters: [
    path("M12 8H84L56 38V66L40 56V38Z", blue),
    path("M84 8 56 38V66L50 62V36L74 8Z", shade),
  ],
  lock: [
    path("M30 32V22a18 18 0 0 1 36 0V32H57V22a9 9 0 0 0-18 0V32Z", grey),
    rect(22, 30, 52, 36, yellow, 4),
    rect(67, 30, 7, 36, shade),
    circle(48, 45, 5, dark),
    rect(46, 46, 4, 11, dark),
  ],
  links: [
    path("M10 6H46L58 18V50H10Z", pale),
    rect(17, 16, 22, 4, grey),
    rect(17, 25, 30, 4, grey),
    path("M42 26H76L88 38V68H42Z", green),
    path("M52 53H64V45L78 56 64 67V59H52Z", white),
  ],
  checks: [
    rect(24, 12, 48, 48, green, 6),
    rect(65, 12, 7, 48, shade),
    path("M33 36 40 29 46 35 59 22 66 29 46 49Z", white),
  ],
} satisfies Record<string, ReactElement[]>

export type ArtName = keyof typeof drawings

export const Art = ({ name }: { name: ArtName }) =>
  createElement("svg", { viewBox: "0 0 96 72", "aria-hidden": true }, ...drawings[name])

export const FileArt = ({ type, color }: { type: string; color: string }) => (
  <svg viewBox="0 0 108 140" role="img" aria-label={`${type} file`}>
    {path("M0 0H76L108 32V140H0Z", white)}
    {path("M76 0 108 32H76Z", "#c9d3ce")}
    {rect(14, 44, 66, 6, "#dfe5e2")}
    {rect(14, 57, 48, 6, "#dfe5e2")}
    {rect(14, 70, 66, 6, "#dfe5e2")}
    {rect(14, 83, 48, 6, "#dfe5e2")}
    {rect(0, 102, 108, 38, color)}
    {rect(100, 32, 8, 108, shade)}
    {label(50, 129, 23, type, white)}
  </svg>
)

export const Logo = () => (
  <svg width="30" height="30" viewBox="0 0 30 30" aria-hidden="true">
    <path d="M2 2h26v26H2z" fill="#fff" />
    <path d="M2 2h26v8H2zM2 2h8v26H2z" fill="#34d399" />
    <path d="M2 2h8v8H2z" fill="#0c2019" />
  </svg>
)
