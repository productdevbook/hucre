import { markup, join, type Markup } from "./html.ts"

export type StockRow = [
  item: string,
  made: number | string,
  price: number | string,
  onSale: boolean,
]

export const head = ["Item", "Made", "Price", "On sale"]
const keys = ["Item", "Made", "Price", "OnSale"]

export const stock: readonly StockRow[] = [
  ["Breakfast cup", 48, 14.5, true],
  ["Dinner plate", 36, 22, true],
  ["Serving bowl", 12, 38, false],
  ["Milk jug", 20, 19.5, true],
]

export const formats = ["xlsx", "ods", "csv", "json", "xml", "html", "md"] as const
export type Format = (typeof formats)[number]

export const madeTotal = (rows: readonly StockRow[]) =>
  rows.reduce((sum, [, made]) => sum + (typeof made === "number" ? made : 0), 0)

export const toObjects = (rows: readonly StockRow[]) =>
  rows.map((row) => Object.fromEntries(keys.map((key, i) => [key, row[i]])))

const literal = (value: string | number | boolean) =>
  typeof value === "string" ? markup`<i>${JSON.stringify(value)}</i>` : String(value)

const rowsCode = (rows: readonly StockRow[], total?: Markup) => markup`const rows = [
${[head, ...rows].map((row) => markup`  [${join(row.map(literal), ", ")}],\n`)}${total}]
`

const itemsCode = (rows: readonly StockRow[]) => markup`const items = [
${rows.map(
  (row) =>
    markup`  { ${join(
      row.map((value, i) => markup`${keys[i]}: ${literal(value)}`),
      ", ",
    )} },\n`,
)}]
`

const totalCode = (rows: readonly StockRow[]) =>
  markup`  [<i>"Total"</i>, { formula: <i>"SUM(B2:B5)"</i>, formulaResult: ${madeTotal(rows)} }],\n`

const workbookCode = (
  rows: readonly StockRow[],
  name: string,
) => markup`${rowsCode(rows, totalCode(rows))}const file = await <b>${name}</b>({
  sheets: [{ name: <i>"Stock"</i>, rows }],
})`

export const stockCode: Record<Format, (rows: readonly StockRow[]) => Markup> = {
  xlsx: (rows) => workbookCode(rows, "writeXlsx"),
  ods: (rows) => workbookCode(rows, "writeOds"),
  csv: (rows) => markup`${rowsCode(rows)}const file = <b>writeCsv</b>(rows)`,
  json: (rows) => markup`${itemsCode(rows)}const file = <b>writeJson</b>(items, { pretty: true })`,
  xml: (rows) => markup`${itemsCode(rows)}const file = <b>writeXml</b>(items, { pretty: true })`,
  html: (rows) =>
    markup`${rowsCode(rows)}const file = <b>toHtml</b>({ name: <i>"Stock"</i>, rows }, { hasHeaderRow: true })`,
  md: (rows) =>
    markup`${rowsCode(rows)}const file = <b>toMarkdown</b>({ name: <i>"Stock"</i>, rows })`,
}

export const orders = {
  head: ["Item", "Made", "Price"],
  rows: [
    ["Breakfast cup", "48", "14.5"],
    ["Serving bowl", "twelve", "38"],
    ["", "36", "22"],
    ["Milk jug", "20", "-19.5"],
  ],
}
