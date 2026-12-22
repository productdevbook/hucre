import { markup, join } from "#shared/html"
import { importCost, importLines } from "#shared/imports"
import sizes from "#shared/sizes.json"
import { copyText, fill, find, findAll } from "./dom.ts"

export default function size() {
  const calculator = find("#calculator")
  const boxes = findAll<HTMLInputElement>("input[type=checkbox]", calculator)
  let lines: [string, string][] = []

  const draw = () => {
    const chosen = boxes.flatMap((box, i) => (box.checked ? [i] : []))
    const { total, note } = importCost(sizes, chosen)
    for (const box of boxes) box.closest(".pickrow")?.classList.toggle("on", box.checked)
    find("#total").textContent = total
    find("#total-note").textContent = note
    lines = importLines(chosen)
    fill(
      find("#imports"),
      lines.length
        ? join(
            lines.map(([names, from]) => markup`import { ${names} } from <i>"${from}"</i>`),
            "\n",
          )
        : markup`// tick a part above`,
    )
  }

  calculator.addEventListener("click", (event) => {
    const target = event.target as Element
    const box = target.closest(".pickrow")?.querySelector("input")
    if (!box || target.closest("label")) return
    box.checked = !box.checked
    draw()
  })
  calculator.addEventListener("change", draw)
  find("#imports-copy").addEventListener("click", (event) =>
    copyText(
      event.currentTarget as HTMLElement,
      lines.map(([names, from]) => `import { ${names} } from "${from}"`).join("\n"),
    ),
  )
  draw()
}
