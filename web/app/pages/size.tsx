import type { CSSProperties } from "react"
import { useHead } from "@hamur/adapter-react"
import { Bars } from "#app/components/Bars"
import { Code } from "#app/components/Code"
import { Sheet } from "#app/components/Sheet"
import script from "#app/scripts/size.ts?script"
import { usePage } from "#app/use-page"
import { markup } from "#shared/html"
import { importCost, imports, kilobytes } from "#shared/imports"
import sizes from "#shared/sizes.json"

const chosen = [1, 2]
const table: Record<string, number> = sizes
const largest = Math.max(...imports.map((_, i) => table[1 << i]))

export default function Size() {
  usePage(
    "Bundle size",
    "Tick the parts of hucre you need and see what they add to your bundle, minified and gzipped.",
    { file: "size", alt: "Ship only what you import. Bars compare the size of each part." },
  )
  useHead({ script: [script] })
  const { total, note } = importCost(table, chosen)
  return (
    <Sheet
      wall="size"
      columns={[1, 6]}
      rows={[2, 5]}
      firstId="calculator"
      first={
        <>
          <div className="pick" style={{ gridArea: "2/1/6/7" }}>
            <h1>
              Ship only what
              <br />
              you import.
            </h1>
          </div>
          <div className="total" aria-live="polite">
            <b id="total">{total}</b>
            <span id="total-note">{note}</span>
          </div>
          <p className="say" style={{ gridArea: "6/1/8/9" }}>
            hucre is free. What it costs is kilobytes in your bundle, so tick the parts you need.
          </p>
          {imports.map(({ id, label, names }, i) => (
            <div
              key={id}
              className={chosen.includes(i) ? "pickrow on" : "pickrow"}
              style={{ gridRow: 8 + i }}
            >
              <label>
                <input type="checkbox" defaultChecked={chosen.includes(i)} />
                {label}
              </label>
              <code>{names.join(", ")}</code>
              <div
                className="m"
                style={{ "--w": `${(table[1 << i] / largest) * 100}%` } as CSSProperties}
              >
                <i />
                {kilobytes(table[1 << i])} KB
              </div>
            </div>
          ))}
        </>
      }
    >
      <section className="sec">
        <div className="two">
          <div>
            <h2>Then write this.</h2>
            <p className="lead">
              Each format has its own entry point. Whatever you leave out stays out of the bundle.
            </p>
          </div>
          <div>
            <Code
              id="imports"
              code={markup`import { readXlsx, writeXlsx } from <i>"hucre/xlsx"</i>`}
              label="Import lines"
            />
            <p className="under">
              <button type="button" className="btn" id="imports-copy">
                Copy the imports
              </button>
            </p>
          </div>
        </div>
      </section>
      <section className="sec dark">
        <h2>Reading 100,000 rows</h2>
        <p className="lead">
          The streaming reader holds each different text once. A sheet that repeats its words needs
          far less memory than one where every text is new.
        </p>
        <Bars
          columns={["10 different texts", "About 400,000 different texts"]}
          rows={[
            { name: "streamXlsxRows", megabytes: [90, 556], highlighted: true },
            { name: "readXlsx", megabytes: [392, 662] },
          ]}
        />
        <p className="note">12 columns, Linux, Node 24, one process per measurement.</p>
      </section>
    </Sheet>
  )
}
