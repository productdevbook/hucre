import { partsSummary } from "#shared/parts"
import { find, findAll, pressed } from "./dom.ts"

export default function parts() {
  const choice = find("[data-paths]")
  choice.addEventListener("click", (event) => {
    const button = pressed(event)
    if (!button) return
    const rebuild = button.dataset.value === "rebuild"
    for (const other of findAll("button", choice)) {
      other.setAttribute("aria-pressed", String(other === button))
    }
    const items = findAll("[data-parts] li")
    for (const item of items) {
      const gone = rebuild && item.dataset.rebuilt === "false"
      item.classList.toggle("gone", gone)
      find("[data-state]", item).textContent = gone ? ", left behind" : ", kept"
    }
    find("[data-count]").textContent = partsSummary(
      items.length,
      items.filter((item) => item.classList.contains("gone")).length,
    )
  })
}
