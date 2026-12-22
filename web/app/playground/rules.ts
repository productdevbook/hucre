import {
  type CellValue,
  type SchemaDefinition,
  type Sheet,
  validateWithSchema,
} from "../../../src/index.ts"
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

function guessRules([head = [], ...rest]: CellValue[][]): Rule[] {
  const rows = rest.slice(0, 500)
  return head.slice(0, 30).flatMap((title, column) => {
    if (!filled(title)) return []
    const name = String(title)
    const values = rows.map((row) => row[column]).filter(filled) as CellValue[]
    const type = guessType(name, values)
    const positive = values.every((value) => typeof value !== "number" || value >= 0)
    return {
      name,
      type,
      required: values.length >= rows.length * 0.7,
      min: takesMin(type) && positive ? "0" : "",
    }
  })
}

const toSchema = (rules: Rule[]): SchemaDefinition =>
  Object.fromEntries(
    rules.map(({ name, type, required, min }) => [
      name,
      {
        type,
        ...(required ? { required } : {}),
        ...(min !== "" && takesMin(type) ? { min: Number(min) } : {}),
      },
    ]),
  )

export function startRules() {
  const table = find("#rules")
  let rules: Rule[] = []
  let sheet: Sheet = { name: "", rows: [] }

  const check = () => {
    const { data, errors } = validateWithSchema(sheet.rows, toSchema(rules))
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

const { data, errors } = validateWithSchema(rows, schema)`,
    ),
  )

  return {
    check,
    use(label: string, next: Sheet) {
      sheet = next
      rules = guessRules(sheet.rows)
      find("#rules-source").textContent = label
      draw()
      check()
    },
  }
}
