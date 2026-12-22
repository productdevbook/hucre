import {
  type CellValue,
  colToLetter,
  type SchemaDefinition,
  type Sheet,
  validateWithSchema,
} from "../../../src/index.ts"
import { disambiguate } from "../../../src/_objects.ts"
import { copyText, fill, find } from "#app/scripts/dom"
import { many, number } from "#shared/format"
import { markup, when } from "#shared/html"

const types = ["string", "number", "integer", "boolean", "date"] as const
type Type = (typeof types)[number]

interface Rule {
  name: string
  type: Type
  required: boolean
  min: string
  column?: number
}

const isCode = (name: string) => /post|zip|phone|sku|code/i.test(name)
const takesMin = (type: Type) => type === "number" || type === "integer"
const filled = (value: CellValue | undefined) =>
  value !== null && value !== undefined && value !== ""

function guessType(name: string, values: CellValue[]): Type {
  const mostly = (test: (value: CellValue) => boolean) =>
    values.length > 0 && values.filter(test).length > values.length * 0.6
  if (isCode(name)) return "string"
  if (mostly((value) => typeof value === "number")) {
    return values.every((value) => typeof value !== "number" || Number.isInteger(value))
      ? "integer"
      : "number"
  }
  if (mostly((value) => value instanceof Date)) return "date"
  return mostly((value) => typeof value === "boolean") ? "boolean" : "string"
}

const maxColumns = 30

function titlesOf(all: CellValue[][], header: boolean): string[] {
  if (header) return (all[0] ?? []).slice(0, maxColumns).map((title) => String(title ?? "").trim())
  const width = all.reduce((most, row) => Math.max(most, row.length), 0)
  return Array.from({ length: Math.min(maxColumns, width) }, (_, i) => colToLetter(i))
}

function guessRules(all: CellValue[][], header: boolean): Rule[] {
  const rows = all.slice(header ? 1 : 0, 501)
  const titles = titlesOf(all, header)
  const names = disambiguate(titles)
  return titles.flatMap((title, column) => {
    if (!title) return []
    const name = names[column]
    const repeated = titles.indexOf(title) !== titles.lastIndexOf(title)
    const values = rows.map((row) => row[column]).filter(filled) as CellValue[]
    const type = guessType(name, values)
    const positive = values.every((value) => typeof value !== "number" || value >= 0)
    return {
      name,
      type,
      required: values.length >= rows.length * 0.7,
      min: takesMin(type) && positive ? "0" : "",
      ...(!header || repeated ? { column } : {}),
    }
  })
}

const toSchema = (rules: Rule[]): SchemaDefinition =>
  Object.fromEntries(
    rules.map(({ name, type, required, min, column }) => [
      name,
      {
        type,
        ...(required ? { required } : {}),
        ...(min !== "" && takesMin(type) ? { min: Number(min) } : {}),
        ...(column === undefined ? {} : { columnIndex: column }),
      },
    ]),
  )

export function startRules() {
  const table = find("#rules")
  let rules: Rule[] = []
  let sheet: Sheet = { name: "", rows: [] }
  let header = true

  const check = () => {
    const { data, errors } = validateWithSchema(sheet.rows, toSchema(rules), {
      headerRow: header ? 0 : -1,
    })
    const wrong = new Set(errors.map(({ row }) => row)).size
    find("#rules-summary").textContent = wrong
      ? `${many(wrong, "row")} of ${number(data.length)} to fix`
      : `All ${many(data.length, "row")} pass`
    fill(
      find("#rules-errors"),
      markup`${errors
        .slice(0, 8)
        .map(
          ({ row, field, message }) =>
            markup`<li><b>Row ${row}, ${field}</b><span>${message}</span></li>`,
        )}${when(errors.length > 8, markup`<li>and ${number(errors.length - 8)} more</li>`)}`,
    )
  }

  const draw = () => {
    fill(
      table,
      markup`<thead><tr><th>Column</th><th>Type</th><th>Required</th><th>Lowest</th></tr></thead>
<tbody>${rules.map(
        ({ name, type, required, min }, i) => markup`<tr data-index="${i}"><td><b>${name}</b></td>
<td><select name="type" aria-label="Type of ${name}">${types.map(
          (option) => markup`<option ${option === type ? "selected" : ""}>${option}</option>`,
        )}</select></td>
<td><input type="checkbox" name="required" aria-label="${name} is required" ${required ? "checked" : ""}></td>
<td>${when(takesMin(type), markup`<input type="number" name="min" aria-label="Lowest ${name}" value="${min}">`)}</td></tr>`,
      )}</tbody>`,
    )
  }

  table.addEventListener("input", (event) => {
    const input = event.target as HTMLInputElement | HTMLSelectElement
    const row = input.closest("tr")!
    const rule = rules[Number(row.dataset.index)]
    if (input.name === "required") rule.required = (input as HTMLInputElement).checked
    else if (input.name === "min") rule.min = input.value
    else {
      rule.type = input.value as Type
      draw()
      find("select", table.querySelector(`[data-index="${row.dataset.index}"]`)!).focus()
    }
    check()
  })
  find("#rules-copy").addEventListener("click", (event) =>
    copyText(
      event.currentTarget as HTMLElement,
      `const schema = ${JSON.stringify(toSchema(rules), null, 2)}

const { data, errors } = validateWithSchema(rows, schema${header ? "" : ", { headerRow: -1 }"})`,
    ),
  )

  return {
    check,
    use(label: string, next: Sheet, hasHeader: boolean) {
      sheet = next
      header = hasHeader
      rules = guessRules(sheet.rows, header)
      find("#rules-source").textContent = label
      draw()
      check()
    },
  }
}
