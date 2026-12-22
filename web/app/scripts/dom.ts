import type { Markup } from "#shared/html"

export const find = <T extends HTMLElement = HTMLElement>(
  selector: string,
  root: ParentNode = document,
) => root.querySelector<T>(selector)!

export const findAll = <T extends HTMLElement = HTMLElement>(
  selector: string,
  root: ParentNode = document,
) => [...root.querySelectorAll<T>(selector)]

export function fill(element: HTMLElement, content: Markup) {
  element.innerHTML = content.text
}

export const pressed = (event: Event) =>
  (event.target as Element).closest<HTMLButtonElement>("button")

function copySelected(text: string): boolean {
  const area = document.createElement("textarea")
  area.value = text
  area.className = "sr"
  document.body.append(area)
  area.select()
  const copied = document.execCommand("copy")
  area.remove()
  return copied
}

export async function copyText(button: HTMLElement, text: string) {
  const label = button.querySelector("small") ?? button
  const before = (label.dataset.label ??= label.textContent ?? "")
  try {
    await navigator.clipboard.writeText(text)
    label.textContent = "Copied"
  } catch {
    label.textContent = copySelected(text) ? "Copied" : "Copying is blocked"
  }
  setTimeout(() => (label.textContent = before), 1500)
}

export function saveFile(name: string, parts: string | Uint8Array | Uint8Array[]) {
  const link = document.createElement("a")
  link.href = URL.createObjectURL(new Blob([parts].flat() as BlobPart[]))
  link.download = name
  link.click()
  setTimeout(() => URL.revokeObjectURL(link.href), 1000)
}

export function tabs<T extends string>(list: HTMLElement, first: T, onChange: (value: T) => void) {
  const buttons = findAll<HTMLButtonElement>("[role=tab]", list)
  let current = first
  const select = (value: T) => {
    current = value
    for (const button of buttons) {
      const on = button.dataset.value === value
      button.setAttribute("aria-selected", String(on))
      button.tabIndex = on ? 0 : -1
    }
    onChange(value)
  }
  list.addEventListener("click", (event) => {
    const button = pressed(event)
    if (button) select(button.dataset.value as T)
  })
  list.addEventListener("keydown", (event) => {
    const step = { ArrowRight: 1, ArrowLeft: -1 }[event.key]
    if (!step) return
    const at = buttons.findIndex((button) => button.dataset.value === current)
    const next = buttons[(at + step + buttons.length) % buttons.length]
    select(next.dataset.value as T)
    next.focus()
  })
}
