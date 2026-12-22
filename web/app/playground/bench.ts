import {
  type Cell,
  type CellValue,
  DecryptionError,
  EncryptedFileError,
  formatValue,
  type Sheet,
} from "../../../src/index.ts"
import { copyText, fill, find, findAll, pressed, saveFile, tabs } from "#app/scripts/dom"
import { columnName, many, milliseconds, number } from "#shared/format"
import { markup, when } from "#shared/html"
import type { Target } from "#shared/targets"
import { type Job, type Output, outputCode, sheetWidth, writeOutput } from "./output.ts"
import { samples } from "./samples.ts"
import { type Kind, kindOf, openSource, type Options } from "./source.ts"

const visibleRows = 200
const drawnRows = 16

const switches: { name: keyof Options; label: string; kinds?: Kind[] }[] = [
  { name: "header", label: "First row is a header" },
  { name: "types", label: "Guess types", kinds: ["csv"] },
  { name: "skipEmpty", label: "Skip empty rows", kinds: ["csv"] },
  { name: "flatten", label: "Flatten nested fields", kinds: ["json", "xml"] },
  { name: "dropNamespaces", label: "Drop namespaces", kinds: ["xml"] },
  { name: "skipHidden", label: "Skip hidden sheets", kinds: ["excel"] },
]

const separators = [
  ["", "Detect"],
  [",", "Comma"],
  [";", "Semicolon"],
  ["\t", "Tab"],
  ["|", "Bar"],
]

const messageOf = (error: unknown) => (error instanceof Error ? error.message : String(error))

const isNumeric = (value: unknown) => typeof value === "number" || value instanceof Date

const editedValue = (text: string, before: CellValue): CellValue => {
  if (text === "") return null
  if (before instanceof Date && !Number.isNaN(Date.parse(text))) {
    return new Date(text.length > 10 ? `${text.replace(" ", "T")}Z` : text)
  }
  if (typeof before === "boolean" && /^(true|false)$/i.test(text)) {
    return text.toLowerCase() === "true"
  }
  return /^-?(0|[1-9]\d*)(\.\d+)?$/.test(text) ? Number(text) : text
}

export interface BenchEvents {
  sheetChanged: (label: string, sheet: Sheet) => void
  cellChanged: () => void
}

export function startBench({ sheetChanged, cellChanged }: BenchEvents) {
  const grid = find("#bench-grid")
  const status = find("#bench-status")
  const valueInput = find<HTMLInputElement>("#cell-value")
  const formatInput = find<HTMLInputElement>("#cell-format")

  const job: Job = {
    source: { name: "", data: "", kind: "csv" },
    options: {
      header: true,
      types: true,
      skipEmpty: true,
      separator: "",
      flatten: true,
      dropNamespaces: false,
      skipHidden: false,
      password: "",
    },
    workbook: { sheets: [{ name: "Sheet1", rows: [] }] },
    sheetIndex: 0,
  }
  let selected: [row: number, column: number] = [1, 0]
  let readNote = ""
  let target: Target = "json"
  let output: Output["file"] = ""
  let loads = 0
  let writes = 0

  const sheet = () => job.workbook.sheets[job.sheetIndex]
  const cellAt = (row: number, column: number) => sheet().cells?.get(`${row},${column}`)

  const shown = (row: number, column: number): string => {
    const value = sheet().rows[row]?.[column] ?? null
    const cell = cellAt(row, column)
    const format = cell?.style?.numFmt
    if (value === null) return cell?.formula ? `=${cell.formula}` : ""
    if (isNumeric(value) && format && format !== "General") {
      try {
        return formatValue(value, format)
      } catch {
        return String(value)
      }
    }
    if (value instanceof Date) {
      const hasTime = value.getTime() % 86_400_000 !== 0
      return value
        .toISOString()
        .slice(0, hasTime ? 16 : 10)
        .replace("T", " ")
    }
    return typeof value === "boolean" ? String(value).toUpperCase() : String(value)
  }

  const drawCellBar = () => {
    const [row, column] = selected
    const value = sheet().rows[row]?.[column] ?? null
    const cell = cellAt(row, column)
    find("#cell-name").textContent = `${columnName(column)}${row + 1}`
    valueInput.value = cell?.formula
      ? `=${cell.formula}`
      : value instanceof Date
        ? shown(row, column)
        : String(value ?? "")
    formatInput.value = cell?.style?.numFmt ?? ""
  }

  const drawGrid = () => {
    const { rows } = sheet()
    const columns = Array.from({ length: sheetWidth(rows) }, (_, i) => i)
    const count = Math.min(visibleRows, rows.length)
    const empty = Array.from({ length: Math.max(0, drawnRows - count) }, (_, i) => count + i + 1)
    fill(
      grid,
      markup`<table class="grid" role="grid">
<thead><tr><th></th>${columns.map((column) => markup`<th>${columnName(column)}</th>`)}</tr></thead>
<tbody>${rows
        .slice(0, count)
        .map(
          (cells, row) =>
            markup`<tr class="${job.options.header && row === 0 ? "hd" : ""}"><th>${row + 1}</th>${columns.map(
              (column) =>
                markup`<td role="gridcell" data-row="${row}" data-column="${column}" class="${isNumeric(cells[column]) ? "n" : ""}" tabindex="${row === selected[0] && column === selected[1] ? 0 : -1}">${shown(row, column)}</td>`,
            )}</tr>`,
        )}${empty.map(
        (row) =>
          markup`<tr aria-hidden="true"><th>${row}</th>${columns.map(() => markup`<td class="no"></td>`)}</tr>`,
      )}</tbody></table>`,
    )
    fill(
      find("#bench-sheets"),
      markup`${job.workbook.sheets.map(
        ({ name, hidden, veryHidden }, i) =>
          markup`<button type="button" data-index="${i}" aria-pressed="${i === job.sheetIndex}">${name}${hidden || veryHidden ? " (hidden)" : ""}</button>`,
      )}`,
    )
    fill(
      status,
      markup`<b>${job.source.name}</b><span>${many(rows.length, "row")}${count < rows.length ? `, first ${count} shown` : ""}, ${readNote}</span>`,
    )
    drawCellBar()
  }

  const drawOutput = async () => {
    const mine = ++writes
    const text = find("#output-text")
    const size = find("#output-size")
    fill(find("#output-code"), outputCode(job, target))
    try {
      const written = await writeOutput(job, target)
      if (mine !== writes) return
      output = written.file
      text.textContent = written.text
      find("#output-copy").hidden = typeof output !== "string"
      const bytes = typeof output === "string" ? new Blob([output]).size : output.byteLength
      size.textContent =
        bytes < 10_240 ? `${number(bytes)} bytes` : `${number(Math.round(bytes / 1024))} KB`
    } catch (error) {
      if (mine !== writes) return
      output = ""
      text.textContent = messageOf(error)
      size.textContent = ""
    }
  }

  const drawSheet = () => {
    drawGrid()
    void drawOutput()
    const { name } = job.source
    sheetChanged(job.workbook.sheets.length > 1 ? `${name}, ${sheet().name}` : name, sheet())
  }

  const drawOptions = () => {
    const { kind } = job.source
    fill(
      find("#bench-options"),
      markup`${switches
        .filter(({ kinds }) => !kinds || kinds.includes(kind))
        .map(
          ({ name, label }) =>
            markup`<label><input type="checkbox" name="${name}" ${job.options[name] ? "checked" : ""}>${label}</label>`,
        )}${when(
        kind === "csv",
        markup`<label>Separator <select name="separator">${separators.map(
          ([value, label]) => markup`<option value="${value}">${label}</option>`,
        )}</select></label>`,
      )}`,
    )
  }

  const askPassword = () => {
    status.className = "stat bad"
    fill(
      status,
      markup`<label for="password">${job.options.password ? "Wrong password. Try again" : "This file has a password"}</label><input type="password" id="password" autocomplete="off"><button type="button">Open</button>`,
    )
    const input = find<HTMLInputElement>("#password")
    const submit = () => {
      job.options.password = input.value
      void load()
    }
    find("button", status).addEventListener("click", submit)
    input.addEventListener("keydown", (event) => {
      if (event.key === "Enter") submit()
    })
    input.focus()
  }

  const load = async () => {
    const mine = ++loads
    const start = performance.now()
    try {
      const { workbook, detail } = await openSource(job.source, job.options)
      const took = performance.now() - start
      if (mine !== loads) return
      const filled = workbook.sheets.findIndex(({ rows }) => rows.length > 0)
      if (filled < 0) throw new Error("There are no rows in this file.")
      job.workbook = workbook
      if (!workbook.sheets[job.sheetIndex]?.rows.length) job.sheetIndex = filled
      selected = [Math.min(1, sheet().rows.length - 1), 0]
      readNote = `read in ${milliseconds(took)}${detail}`
      status.className = "stat"
      drawSheet()
    } catch (error) {
      if (mine !== loads) return
      if (error instanceof EncryptedFileError || error instanceof DecryptionError) {
        askPassword()
        return
      }
      status.className = "stat bad"
      status.textContent = `${job.source.name} could not be read. ${messageOf(error)}`
    }
  }

  const open = (name: string, data: string | Uint8Array, kind = kindOf(name, data)) => {
    job.source = { name, data, kind }
    job.sheetIndex = 0
    job.options.password = ""
    job.options.separator = ""
    drawOptions()
    for (const button of findAll("#samples button")) {
      button.setAttribute("aria-pressed", String(button.dataset.name === name))
    }
    return load()
  }

  const openFile = async (file: File | undefined) => {
    if (file) await open(file.name, new Uint8Array(await file.arrayBuffer()))
  }

  const select = (row: number, column: number, focus = false) => {
    const next = grid.querySelector<HTMLElement>(`[data-row="${row}"][data-column="${column}"]`)
    if (!next) return
    grid.querySelector("[tabindex='0']")?.setAttribute("tabindex", "-1")
    next.tabIndex = 0
    selected = [row, column]
    if (focus) next.focus()
    drawCellBar()
  }

  grid.addEventListener("click", (event) => {
    const cell = (event.target as Element).closest<HTMLElement>("[data-row]")
    if (cell) select(Number(cell.dataset.row), Number(cell.dataset.column), true)
  })
  grid.addEventListener("keydown", (event) => {
    const [row, column] = selected
    const step = {
      ArrowDown: [1, 0],
      ArrowUp: [-1, 0],
      ArrowRight: [0, 1],
      ArrowLeft: [0, -1],
    }[event.key]
    if (step) {
      event.preventDefault()
      select(row + step[0], column + step[1], true)
    } else if (event.key === "Enter" || event.key === "F2") {
      event.preventDefault()
      valueInput.focus()
      valueInput.select()
    }
  })

  valueInput.addEventListener("keydown", (event) => {
    if (event.key !== "Enter") return
    valueInput.blur()
    select(Math.min(selected[0] + 1, sheet().rows.length - 1), selected[1], true)
  })
  valueInput.addEventListener("change", () => {
    const [row, column] = selected
    const text = valueInput.value
    const current = sheet()
    const cells = current.rows[row]
    if (!cells) return
    while (cells.length <= column) cells.push(null)
    const formula = text.length > 1 && text.startsWith("=") ? text.slice(1) : undefined
    const style = cellAt(row, column)?.style
    const value = formula ? null : editedValue(text, cells[column])
    cells[column] = value
    current.cells?.delete(`${row},${column}`)
    if (style || formula) {
      current.cells ??= new Map()
      current.cells.set(`${row},${column}`, {
        value,
        type: formula ? "formula" : value === null ? "empty" : (typeof value as Cell["type"]),
        ...(style ? { style } : {}),
        ...(formula ? { formula } : {}),
      })
    }
    drawGrid()
    void drawOutput()
    cellChanged()
  })
  formatInput.addEventListener("change", () => {
    const numFmt = formatInput.value.trim()
    const column = selected[1]
    const current = sheet()
    try {
      if (numFmt) formatValue(1, numFmt)
    } catch {
      drawCellBar()
      return
    }
    const cells = (current.cells ??= new Map())
    current.rows.forEach((values, row) => {
      const value = values[column]
      if ((job.options.header && row === 0) || !isNumeric(value)) return
      const key = `${row},${column}`
      const before = cells.get(key) ?? {
        value,
        type: value instanceof Date ? ("date" as const) : ("number" as const),
      }
      cells.set(key, { ...before, style: { ...before.style, numFmt: numFmt || "General" } })
    })
    drawGrid()
    void drawOutput()
  })

  find("#bench-sheets").addEventListener("click", (event) => {
    const button = pressed(event)
    if (!button) return
    job.sheetIndex = Number(button.dataset.index)
    selected = [Math.max(0, Math.min(1, sheet().rows.length - 1)), 0]
    drawSheet()
  })
  find("#bench-options").addEventListener("change", (event) => {
    const input = event.target as HTMLInputElement | HTMLSelectElement
    if (input instanceof HTMLSelectElement) job.options.separator = input.value
    else Object.assign(job.options, { [input.name]: input.checked })
    if (input.name === "header") drawSheet()
    else void load()
  })

  tabs<Target>(find("#output-targets"), target, (value) => {
    target = value
    if (job.source.name) void drawOutput()
  })
  find("#output-copy").addEventListener("click", (event) => {
    if (typeof output === "string") void copyText(event.currentTarget as HTMLElement, output)
  })
  find("#output-save").addEventListener("click", () => {
    if (output) saveFile(`${job.source.name.replace(/\.[^.]+$/, "")}.${target}`, output)
  })

  find("#samples").addEventListener("click", async (event) => {
    const name = pressed(event)?.dataset.name
    if (name) await open(name, await samples[name]())
  })
  const picker = find<HTMLInputElement>("#file")
  picker.addEventListener("change", () => {
    void openFile(picker.files?.[0])
    picker.value = ""
  })
  const page = find("#main")
  const drop = find(".drop")
  page.addEventListener("dragover", (event) => {
    event.preventDefault()
    drop.classList.add("over")
  })
  page.addEventListener("dragleave", (event) => {
    if (!page.contains(event.relatedTarget as Node | null)) drop.classList.remove("over")
  })
  page.addEventListener("drop", (event) => {
    event.preventDefault()
    drop.classList.remove("over")
    void openFile(event.dataTransfer?.files[0])
  })
  const dialog = find<HTMLDialogElement>("#paste")
  find("#paste-open").addEventListener("click", () => dialog.showModal())
  dialog.addEventListener("close", () => {
    const text = find<HTMLTextAreaElement>("#paste-text").value
    if (dialog.returnValue === "read" && text.trim()) {
      const kind = kindOf("pasted", text)
      void open(`pasted.${kind}`, text, kind)
    }
    dialog.returnValue = ""
  })

  void open("orders.csv", samples["orders.csv"]() as string)
}
