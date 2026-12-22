import { Code } from "#app/components/Code"
import { Parts, Paths } from "#app/components/Parts"
import { Sheet } from "#app/components/Sheet"
import { usePage } from "#app/use-page"
import { markup } from "#shared/html"
import { parts, partsSummary } from "#shared/parts"

const formats: [name: string, reads: boolean, writes: boolean, what: string][] = [
  ["XLSX", true, true, "Everything shown above"],
  ["ODS", true, true, "Values, formulas, merged cells and six style settings"],
  ["CSV and TSV", true, true, "Values. The separator is detected"],
  ["JSON and NDJSON", true, true, "Values with their types. Nested fields become columns"],
  ["XML", true, true, "Values. Everything reads back as text"],
  ["HTML tables", true, true, "Values, merged cells and headers. Styles are written, not read"],
  ["XLS", true, false, "Values, dates, merged cells, formula results"],
  ["XLSB", true, false, "Values, dates, merged cells, formula results"],
  [
    "Markdown",
    false,
    true,
    "Text for reading. Cells over 50 characters are cut unless you say otherwise",
  ],
]

const losses = [
  [
    "Pictures placed in a cell",
    "They are read, but not kept on save. Pictures that sit over the cells are kept.",
  ],
  [
    "Rare charts beside pictures",
    "Radar, bubble, stock, surface and 3D charts are dropped when the same sheet also has pictures. On other sheets they are kept.",
  ],
  [
    "Filters by colour or icon",
    "The filter range stays and the colour or icon rule goes. A sort stored with the filter goes too.",
  ],
]

const dropCode = markup`const wb = await <b>readXlsx</b>(bytes)

const options = <b>toWriteOptions</b>(wb, {
  onDrop: ({ field, sheet, reason }) =>
    console.warn(field, sheet, reason),
})

const file = await <b>writeXlsx</b>(options)`

const Can = ({ yes, verb }: { yes: boolean; verb: string }) => (
  <td className={yes ? "y" : "x"}>{yes ? verb : "No"}</td>
)

export default function WhatSurvives() {
  usePage(
    "What survives the save",
    "Which parts of a workbook hucre keeps when it edits a file, and which are left behind when it builds a new one.",
    { file: "what-survives", alt: "What survives the save? Pictures of twelve workbook parts." },
  )
  return (
    <Sheet
      wall="keeps"
      columns={[1, 6]}
      rows={[2, 5]}
      first={
        <>
          <div className="pick" style={{ gridArea: "2/1/6/7" }}>
            <h1>
              What survives
              <br />
              the save?
            </h1>
          </div>
          <p className="say" style={{ gridArea: "6/1/9/7" }}>
            There are two ways through hucre. One edits a file and keeps what it finds. The other
            builds a new file from your data.
          </p>
          <div className="acts" style={{ gridArea: "9/1/11/7" }}>
            <Paths />
          </div>
          <p
            className="fine count"
            style={{ gridArea: "11/1/12/7", margin: 0 }}
            data-count=""
            role="status"
          >
            {partsSummary(parts.length, 0)}
          </p>
          <div className="keepgrid">
            <Parts count={parts.length} />
          </div>
        </>
      }
    >
      <section className="sec">
        <h2>Nine formats, side by side</h2>
        <table className="fmt">
          <thead>
            <tr>
              <th scope="col">Format</th>
              <th scope="col">Read</th>
              <th scope="col">Write</th>
              <th scope="col">What comes through</th>
            </tr>
          </thead>
          <tbody>
            {formats.map(([name, reads, writes, what]) => (
              <tr key={name}>
                <th scope="row">{name}</th>
                <Can yes={reads} verb="Reads" />
                <Can yes={writes} verb="Writes" />
                <td>{what}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </section>
      <section className="sec g">
        <h2>What still gets lost</h2>
        <p className="lead">On the path that keeps the most, open and save.</p>
        <ul className="loss">
          {losses.map(([name, text]) => (
            <li key={name}>
              <b>{name}</b>
              <span>{text}</span>
            </li>
          ))}
        </ul>
      </section>
      <section className="sec dark">
        <div className="two">
          <div>
            <h2>It tells you what it dropped.</h2>
            <p className="lead">
              When you turn a file you read into a new one, each field that was read but cannot be
              written is reported with its sheet and the reason. Macros and filters by colour or
              icon are not read, so they are not reported.
            </p>
          </div>
          <Code code={dropCode} />
        </div>
      </section>
    </Sheet>
  )
}
