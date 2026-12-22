import {
  toHtml,
  toMarkdown,
  validateWithSchema,
  writeCsv,
  writeJson,
  writeOds,
  writeXlsx,
  writeXml,
} from "../../../src/index.ts"
import { milliseconds, number } from "#shared/format"
import { markup } from "#shared/html"
import {
  type Format,
  head,
  madeTotal,
  orders,
  stock,
  stockCode,
  type StockRow,
  toObjects,
} from "#shared/stock"
import { fill, find, findAll, saveFile, tabs } from "./dom.ts"

const typed = (text: string) => (text.trim() !== "" && !Number.isNaN(+text) ? +text : text)

function moveByKey(event: KeyboardEvent) {
  if (!["Enter", "ArrowDown", "ArrowUp"].includes(event.key)) return
  const from = event.target as HTMLInputElement
  const row = Number(from.dataset.row) + (event.key === "ArrowUp" ? -1 : 1)
  const next = from
    .closest("table")
    ?.querySelector<HTMLInputElement>(`[data-row="${row}"][data-column="${from.dataset.column}"]`)
  if (!next) return
  event.preventDefault()
  next.focus()
  next.select()
}

function startStock() {
  const rows = stock.map((row) => [...row] as StockRow)
  const all = () => [head, ...rows]
  const workbook = () => ({
    sheets: [
      {
        name: "Stock",
        rows: [...all(), ["Total", { formula: "SUM(B2:B5)", formulaResult: madeTotal(rows) }]],
      },
    ],
  })
  const writers: Record<Format, () => string | Uint8Array | Promise<Uint8Array>> = {
    xlsx: () => writeXlsx(workbook()),
    ods: () => writeOds(workbook()),
    csv: () => writeCsv(all()),
    json: () => writeJson(toObjects(rows), { pretty: true }),
    xml: () => writeXml(toObjects(rows), { pretty: true }),
    html: () => toHtml({ name: "Stock", rows: all() }, { hasHeaderRow: true }),
    md: () => toMarkdown({ name: "Stock", rows: all() }),
  }

  const grid = find("#stock")
  const text = find("#stock-text")
  let format: Format = "xlsx"
  let writing: Promise<string | Uint8Array>
  let turn = 0

  const write = async () => {
    const mine = ++turn
    fill(find("#stock-code"), stockCode[format](rows))
    find("#stock-total").textContent = String(madeTotal(rows))
    const start = performance.now()
    const written = await writers[format]()
    const took = performance.now() - start
    if (mine !== turn) return written
    const binary = typeof written !== "string"
    grid.hidden = !binary
    text.hidden = binary
    if (!binary) text.textContent = written
    const bytes = binary ? written.byteLength : new Blob([written]).size
    find("#stock-name").textContent = `stock.${format}`
    fill(
      find("#stock-size"),
      markup`${number(bytes)} bytes<span class="ms">, written here in ${milliseconds(took)}</span>`,
    )
    return written
  }
  const draw = () => {
    writing = write()
  }

  tabs<Format>(find("#stock-formats"), format, (value) => {
    format = value
    draw()
  })
  grid.addEventListener("input", (event) => {
    const input = event.target as HTMLInputElement
    const column = Number(input.dataset.column)
    rows[Number(input.dataset.row)][column] =
      input.type === "checkbox" ? input.checked : column === 0 ? input.value : typed(input.value)
    draw()
  })
  grid.addEventListener("keydown", moveByKey)
  find("#stock-save").addEventListener("click", async () => {
    const name = `stock.${format}`
    saveFile(name, await writing)
  })
  draw()
}

function startOrders() {
  const rows = orders.rows.map((row) => [...row])
  const grid = find("#orders")

  const check = () => {
    const { errors } = validateWithSchema(
      [orders.head, ...rows.map((row) => row.map((text) => (text === "" ? null : typed(text))))],
      {
        Item: { type: "string", required: true },
        Made: { type: "integer", min: 0 },
        Price: { type: "number", min: 0 },
      },
    )
    for (const cell of findAll("td", grid)) cell.classList.remove("bad")
    for (const { row, field } of errors) {
      grid
        .querySelector(`[data-row="${row - 2}"][data-column="${orders.head.indexOf(field)}"]`)
        ?.parentElement?.classList.add("bad")
    }
    fill(
      find("#orders-errors"),
      errors.length
        ? markup`${errors.map(
            ({ row, field, message }) =>
              markup`<li><b>Row ${row}, ${field}</b><span>${message}</span></li>`,
          )}`
        : markup`<li class="ok">${rows.length} rows, no errors.</li>`,
    )
  }

  grid.addEventListener("input", (event) => {
    const { dataset, value } = event.target as HTMLInputElement
    rows[Number(dataset.row)][Number(dataset.column)] = value
    check()
  })
  grid.addEventListener("keydown", moveByKey)
  check()
}

export default function home() {
  startStock()
  startOrders()
}
