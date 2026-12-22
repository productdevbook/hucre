import { writeXlsxStream } from "../../../src/index.ts"
import { fill, find, findAll, pressed, saveFile } from "#app/scripts/dom"
import { many, number } from "#shared/format"
import { markup, raw } from "#shared/html"

const goods = ["Breakfast cup", "Dinner plate", "Serving bowl", "Milk jug"]
const limitNote =
  "Excel holds 1,048,576 rows on a sheet. hucre starts a new sheet there unless you set a lower number."

export function startStream() {
  const save = find("#stream-save")
  const status = find("#stream-status")
  let total = 100_000
  let perSheet = 40_000
  let running = false
  let file: Uint8Array[] = []

  const draw = (done: number) => {
    const room = perSheet - 1
    fill(
      find("#stream-sheets"),
      markup`${Array.from({ length: Math.ceil(total / room) }, (_, i) => {
        const size = Math.min(room, total - i * room)
        const written = Math.max(0, Math.min(size, done - i * room))
        return markup`<li><div><i style="--h:${raw(String((written / room) * 100))}%"></i></div><p>Big${i ? `_${i + 1}` : ""}<span>${written < size ? `${number(written)} of ` : ""}${many(size, "row")}</span></p></li>`
      })}`,
    )
  }

  const reset = () => {
    file = []
    save.hidden = true
    status.textContent = limitNote
    draw(0)
  }

  const choose = (selector: string, set: (value: number) => void) => {
    const group = find(selector)
    group.addEventListener("click", (event) => {
      const button = pressed(event)
      if (!button || running) return
      set(Number(button.dataset.value))
      for (const other of findAll("button", group)) {
        other.setAttribute("aria-pressed", String(other === button))
      }
      reset()
    })
  }

  async function* rows() {
    for (let i = 0; i < total; i++) {
      if (i % 2500 === 0) {
        draw(i)
        await new Promise((resolve) => setTimeout(resolve))
      }
      yield [`KS-${i + 1}`, goods[i % goods.length], (i % 12) + 1, (i % 97) * 1.5]
    }
  }

  const run = async () => {
    if (running) return
    running = true
    reset()
    const start = performance.now()
    const chunks: Uint8Array[] = []
    let firstAt = 0
    try {
      const stream = writeXlsxStream(rows(), {
        name: "Big",
        columns: [
          { header: "Order" },
          { header: "Item" },
          { header: "Items" },
          { header: "Total" },
        ],
        maxRowsPerSheet: perSheet,
      })
      const reader = stream.getReader()
      for (let part = await reader.read(); !part.done; part = await reader.read()) {
        firstAt ||= performance.now() - start
        chunks.push(part.value)
      }
      const bytes = chunks.reduce((sum, chunk) => sum + chunk.byteLength, 0)
      const seconds = (performance.now() - start) / 1000
      draw(total)
      file = chunks
      save.hidden = false
      status.textContent = `${many(total, "row")}, ${(bytes / 1_048_576).toFixed(1)} MB in ${seconds.toFixed(1)} seconds. The first bytes came after ${Math.max(1, Math.round(firstAt))} ms.`
    } catch (error) {
      status.textContent = error instanceof Error ? error.message : String(error)
    }
    running = false
  }

  choose("#stream-rows", (value) => (total = value))
  choose("#stream-limit", (value) => (perSheet = value))
  find("#stream-run").addEventListener("click", run)
  save.addEventListener("click", () => saveFile("big.xlsx", file))
  reset()
}
