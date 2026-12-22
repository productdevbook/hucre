export class Markup {
  constructor(readonly text: string) {}
}

type Value = Markup | string | number | boolean | null | undefined | readonly Value[]

const entities: Record<string, string> = { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }

function render(value: Value): string {
  if (value instanceof Markup) return value.text
  if (Array.isArray(value)) return value.map(render).join("")
  if (value === null || value === undefined) return ""
  return String(value).replace(/[&<>"]/g, (char) => entities[char])
}

export const markup = (strings: TemplateStringsArray, ...values: Value[]) =>
  new Markup(strings.reduce((out, part, i) => out + render(values[i - 1]) + part))

export const when = (shown: boolean, content: Markup) => (shown ? content : "")

export const raw = (text: string) => new Markup(text)

export const join = (parts: readonly Value[], separator: string) =>
  new Markup(parts.map(render).join(separator))
