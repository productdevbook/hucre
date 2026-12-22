import { useHead } from "@hamur/adapter-react"
import { Sheet } from "#app/components/Sheet"
import script from "#app/scripts/playground.ts?script"
import { usePage } from "#app/use-page"
import { targets } from "#shared/targets"

const samples = [
  ["orders.csv", "semicolons, two mistakes"],
  ["stock.xlsx", "formulas, a hidden sheet"],
  ["products.xml", "attributes"],
  ["customers.json", "nested fields"],
  ["parcels.html", "a web table"],
]

const readable = ".xlsx,.xlsm,.xls,.xlsb,.ods,.csv,.tsv,.txt,.json,.ndjson,.jsonl,.xml,.html,.htm"

const cellFormats = [
  "#,##0.00",
  "$#,##0.00",
  "0%",
  "0.00E+00",
  "# ?/?",
  "yyyy-mm-dd",
  "d mmm yyyy",
  "dddd",
]

const chartKinds = ["column", "bar", "line", "area", "pie", "doughnut", "scatter"]

interface ChoiceProps {
  id: string
  legend: string
  options: [value: number, label: string][]
  chosen: number
}

const Choice = ({ id, legend, options, chosen }: ChoiceProps) => (
  <fieldset>
    <legend>{legend}</legend>
    <div className="seg" id={id}>
      {options.map(([value, label]) => (
        <button key={value} type="button" data-value={value} aria-pressed={value === chosen}>
          {label}
        </button>
      ))}
    </div>
  </fieldset>
)

const Open = () => (
  <>
    <div className="pick" style={{ gridArea: "2/1/5/5" }}>
      <h1>
        Drop in a
        <br />
        spreadsheet.
      </h1>
    </div>
    <div className="drop" style={{ gridArea: "5/1/8/5" }}>
      <div>
        <label className="btn">
          Choose a file
          <input className="sr" type="file" id="file" accept={readable} />
        </label>
        <button type="button" className="btn line" id="paste-open">
          Paste text
        </button>
      </div>
      <p>It is read in your browser and sent nowhere.</p>
    </div>
    <p className="fine" style={{ gridArea: "8/1/9/5" }}>
      Or open one of these
    </p>
    <ul className="samples" id="samples" style={{ gridArea: "9/1/14/5" }}>
      {samples.map(([name, about]) => (
        <li key={name}>
          <button type="button" data-name={name} aria-pressed="false">
            {name}
            <span>{about}</span>
          </button>
        </li>
      ))}
    </ul>
  </>
)

const Bench = () => (
  <div className="job bench" style={{ gridArea: "2/5/14/10" }}>
    <div className="paper">
      <div className="fbar">
        <b id="cell-name" />
        <input
          type="text"
          id="cell-value"
          aria-label="Value of the selected cell"
          autoComplete="off"
        />
        <label htmlFor="cell-format">Format</label>
        <input
          type="text"
          id="cell-format"
          list="cell-formats"
          placeholder="General"
          autoComplete="off"
        />
        <datalist id="cell-formats">
          {cellFormats.map((format) => (
            <option key={format} value={format} />
          ))}
        </datalist>
      </div>
      <div className="view" id="bench-grid" />
      <div className="opts" id="bench-options" />
      <div className="ftabs" id="bench-sheets" role="group" aria-label="Sheets in the file" />
      <div className="stat" id="bench-status" role="status" />
    </div>
  </div>
)

const Take = () => (
  <div className="job take" style={{ gridArea: "2/10/14/14" }}>
    <pre id="output-code" tabIndex={0} aria-label="Code for this conversion" />
    <div className="paper">
      <pre className="out" id="output-text" tabIndex={0} />
      <div className="ftabs" id="output-targets" role="tablist" aria-label="Write it as">
        {targets.map((target) => (
          <button
            key={target}
            type="button"
            role="tab"
            data-value={target}
            aria-selected={target === "json"}
            tabIndex={target === "json" ? 0 : -1}
          >
            .{target}
          </button>
        ))}
      </div>
      <div className="stat">
        <b id="output-size" />
        <button type="button" id="output-copy">
          Copy
        </button>
        <button type="button" id="output-save">
          Download
        </button>
      </div>
    </div>
  </div>
)

export default function Playground() {
  usePage(
    "Playground",
    "Open an Excel, CSV, JSON or XML file in your browser, look at it, change a cell and save it as another format. The file is sent nowhere.",
    {
      file: "playground",
      alt: "Drop in a spreadsheet. Three files and the formats they convert to.",
    },
  )
  useHead({ script: [script] })
  return (
    <Sheet
      wall="play"
      columns={[1, 4]}
      rows={[2, 4]}
      first={
        <>
          <Open />
          <Bench />
          <Take />
        </>
      }
    >
      <dialog id="paste">
        <form method="dialog">
          <h2>Paste text</h2>
          <label htmlFor="paste-text">
            CSV, JSON, XML or an HTML table. The format is recognised.
          </label>
          <textarea id="paste-text" rows={10} spellCheck={false} />
          <div>
            <button className="btn" value="read">
              Read it
            </button>
            <button className="btn line" value="">
              Cancel
            </button>
          </div>
        </form>
      </dialog>

      <section className="sec">
        <h2>Check every row.</h2>
        <p className="lead">
          The rules below were guessed from <b id="rules-source">orders.csv</b>. Change them until
          the list says what you want.
        </p>
        <div className="rules">
          <div className="scroll">
            <table className="grid" id="rules" />
          </div>
          <div className="box">
            <p className="sum" id="rules-summary" role="status" />
            <ul className="errs" id="rules-errors" />
          </div>
        </div>
        <p className="under">
          <button type="button" className="btn" id="rules-copy">
            Copy the schema
          </button>
        </p>
      </section>

      <section className="sec dark">
        <h2>Write a big one.</h2>
        <p className="lead">
          Rows are made one at a time and the file leaves in pieces. When a sheet is full, the next
          one starts with the same header.
        </p>
        <div className="big">
          <Choice
            id="stream-rows"
            legend="Rows"
            options={[
              [1000, "1,000"],
              [10_000, "10,000"],
              [100_000, "100,000"],
            ]}
            chosen={100_000}
          />
          <Choice
            id="stream-limit"
            legend="Rows per sheet"
            options={[
              [1_048_576, "Excel's limit"],
              [40_000, "40,000"],
              [25_000, "25,000"],
            ]}
            chosen={40_000}
          />
          <button type="button" className="btn" id="stream-run">
            Write it
          </button>
          <button type="button" className="btn line" id="stream-save" hidden>
            Download
          </button>
        </div>
        <ul className="fill" id="stream-sheets" />
        <p className="note" id="stream-status" role="status" />
      </section>

      <section className="sec g">
        <div className="head">
          <div>
            <h2>Borrow their chart.</h2>
            <p className="lead">
              Take a chart out of a workbook, change what you need and put it back. This one comes
              from <b id="chart-file">sales.xlsx</b>.
            </p>
          </div>
          <div>
            <label className="btn">
              Use my workbook
              <input className="sr" type="file" id="chart-open" accept=".xlsx,.xlsm" />
            </label>
          </div>
        </div>
        <div className="seg" id="chart-list" hidden />
        <div className="charts">
          <figure>
            <figcaption>In the file</figcaption>
            <div id="chart-source" />
          </figure>
          <figure>
            <figcaption>Your copy</figcaption>
            <div id="chart-copy" />
          </figure>
        </div>
        <div className="knobs">
          <label>
            Title
            <input type="text" id="chart-title" autoComplete="off" />
          </label>
          <label>
            Colour
            <input type="color" id="chart-color" />
          </label>
          <fieldset>
            <legend>Kind</legend>
            <div className="seg" id="chart-kinds">
              {chartKinds.map((kind) => (
                <button key={kind} type="button" data-value={kind} aria-pressed={kind === "column"}>
                  {kind[0].toUpperCase() + kind.slice(1)}
                </button>
              ))}
            </div>
          </fieldset>
          <button type="button" className="btn" id="chart-save">
            Download the workbook
          </button>
        </div>
        <p className="note" id="chart-status" role="status" />
      </section>
    </Sheet>
  )
}
