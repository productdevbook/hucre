import type { CSSProperties } from "react"
import { useHead } from "@hamur/adapter-react"
import { Bars } from "#app/components/Bars"
import { Code } from "#app/components/Code"
import { EditCell, Grid, HeadRow } from "#app/components/Grid"
import { Install } from "#app/components/Install"
import { Parts, Paths } from "#app/components/Parts"
import { Sheet } from "#app/components/Sheet"
import { Sponsors } from "#app/components/Sponsors"
import script from "#app/scripts/home.ts?script"
import { usePage } from "#app/use-page"
import { markup } from "#shared/html"
import { kilobytes } from "#shared/imports"
import { partsSummary } from "#shared/parts"
import sizes from "#shared/sizes.json"
import { formats, head, madeTotal, orders, stock, stockCode } from "#shared/stock"

const numeric = [1, 2]

const schemaCode = markup`const { data, errors } = <b>validateWithSchema</b>(rows, {
  Item:  { type: <i>"string"</i>, required: true },
  Made:  { type: <i>"integer"</i>, min: 0 },
  Price: { type: <i>"number"</i>, min: 0 },
})`

const widths: [name: string, bytes: number][] = [
  ["CSV", sizes["1"]],
  ["Read XLSX", sizes["2"]],
  ["Read and write XLSX", sizes["6"]],
  ["Everything", sizes.all],
]
const widest = widths.reduce((sum, [, bytes]) => sum + bytes, 0)

const also = [
  "Rich text",
  "Hyperlinks",
  "Named ranges",
  "Print areas and titles",
  "Page breaks",
  "Headers and footers",
  "Row and column groups",
  "Split panes",
  "Text boxes",
  "Background pictures",
  "Array formulas",
  "Hidden sheets",
  "Tab colours",
  "Password on the file",
  "Automatic column width",
  "Number formats",
  "1904 dates",
  "Templates with placeholders",
  "Accessibility audit",
  "Command line tool",
]

const questions = [
  [
    "Does it calculate formulas?",
    "No. hucre writes the formula, and Excel calculates it when the file is opened.",
  ],
  [
    "Can it open old .xls files?",
    "Yes, .xls and .xlsb are read: sheet names, values, dates, merged cells and formula results. Neither format is written.",
  ],
  [
    "Does it run in the browser?",
    "Yes. The library uses Web APIs only. The sheet at the top of this page was written in your browser.",
  ],
  ["Which Node version?", "Node 24 or newer. Bun and Cloudflare Workers work too."],
  ["Can it open a file with a password?", "Yes, .xlsx files are read and written with a password."],
  ["Is hucre.dev yours?", "No. The project lives on GitHub and npm."],
]

const Stock = () => (
  <div className="job" style={{ gridArea: "2/7/14/13" }}>
    <Code id="stock-code" code={stockCode.xlsx(stock)} label="Code that writes the file below" />
    <div className="paper">
      <div id="stock" className="stock">
        <Grid columns={head.length}>
          <HeadRow names={head} numeric={numeric} />
          {stock.map((row, i) => (
            <tr key={i}>
              <th>{i + 2}</th>
              {row.map((value, column) => (
                <EditCell
                  key={column}
                  row={i}
                  column={column}
                  value={value}
                  numeric={numeric.includes(column)}
                />
              ))}
            </tr>
          ))}
          <tr className="t">
            <th>6</th>
            <td className="f">Total</td>
            <td className="f n" id="stock-total">
              {madeTotal(stock)}
            </td>
            <td />
            <td />
          </tr>
          {[7, 8, 9, 10, 11, 12, 13].map((n) => (
            <tr key={n}>
              <th>{n}</th>
              <td />
              <td />
              <td />
              <td />
            </tr>
          ))}
        </Grid>
      </div>
      <pre className="out" id="stock-text" tabIndex={0} hidden />
      <div className="ftabs" role="tablist" aria-label="File format" id="stock-formats">
        {formats.map((format, i) => (
          <button
            key={format}
            type="button"
            role="tab"
            data-value={format}
            aria-selected={i === 0}
            tabIndex={i === 0 ? 0 : -1}
          >
            .{format}
          </button>
        ))}
      </div>
      <div className="stat">
        <b id="stock-name">stock.xlsx</b>
        <span id="stock-size" role="status" />
        <button type="button" id="stock-save">
          Download
        </button>
      </div>
    </div>
  </div>
)

export default function Home() {
  usePage(
    "Read and write Excel files in TypeScript",
    "hucre reads and writes XLSX, ODS, CSV, JSON and XML in plain TypeScript, with no dependencies, on a server, at the edge or in the browser.",
    { file: "home", alt: "Excel files from your code. A small stock sheet beside the headline." },
  )
  useHead({ script: [script] })
  return (
    <Sheet
      wall="home"
      columns={[1, 6]}
      rows={[2, 5]}
      first={
        <>
          <div className="pick" style={{ gridArea: "2/1/6/7" }}>
            <h1>
              Excel files
              <br />
              from your code.
            </h1>
          </div>
          <p className="say" style={{ gridArea: "6/1/9/7" }}>
            hucre reads and writes XLSX, ODS, CSV, JSON and XML in plain TypeScript. It has no
            dependencies and runs on a server, at the edge or in the browser.
          </p>
          <Install area="9/1/11/7" />
          <p className="fine" style={{ gridArea: "11/1/12/7" }}>
            Free, MIT licensed. Change a cell and the file is written again.
          </p>
          <Stock />
        </>
      }
    >
      <section className="sec">
        <div className="two">
          <div>
            <h2>Find the bad row before your database does.</h2>
            <p className="lead">
              Describe the columns once. hucre converts the values and names the row and the column
              of everything that does not fit. Fix the red cells and watch the list.
            </p>
          </div>
          <div className="box">
            <div id="orders">
              <Grid columns={orders.head.length}>
                <HeadRow names={orders.head} numeric={numeric} />
                {orders.rows.map((row, i) => (
                  <tr key={i}>
                    <th>{i + 2}</th>
                    {row.map((value, column) => (
                      <EditCell
                        key={column}
                        row={i}
                        column={column}
                        value={value}
                        numeric={numeric.includes(column)}
                      />
                    ))}
                  </tr>
                ))}
              </Grid>
            </div>
            <ul className="errs" id="orders-errors" aria-live="polite" />
          </div>
        </div>
        <div className="below">
          <Code code={schemaCode} />
        </div>
      </section>

      <section className="sec g">
        <div className="head">
          <div>
            <h2>
              Edit their file.
              <br />
              Keep their charts.
            </h2>
            <p className="lead">
              Open a workbook somebody else made, change one cell and save it. The parts hucre does
              not rebuild are copied across byte for byte.
            </p>
          </div>
          <div>
            <Paths />
            <p className="count" data-count="" role="status">
              {partsSummary(12, 0)}
            </p>
          </div>
        </div>
        <Parts count={12} />
        <p className="note">
          <a href="/what-survives">All the parts, and the few that do get lost</a>
        </p>
      </section>

      <section className="sec dark">
        <h2>
          <span className="nb">300,000 rows.</span> <span className="nb">126 MB.</span>
        </h2>
        <p className="lead">
          writeXlsxStream sends the file while your rows are still arriving, from a database cursor
          or any other iterable. Three times the rows takes 37% more memory.
        </p>
        <Bars
          columns={["100,000 rows", "300,000 rows"]}
          rows={[
            { name: "writeXlsxStream", megabytes: [92, 126], highlighted: true },
            { name: "XlsxStreamWriter", megabytes: [604, 1515] },
            { name: "writeXlsx", megabytes: [758, null] },
          ]}
        />
        <p className="note">
          12 columns, Linux, Node 24, one process per measurement. The scripts are in the repository
          under bench.
        </p>
      </section>

      <section className="sec">
        <h2>Columns as wide as their kilobytes.</h2>
        <p className="lead">
          You ship what you import. Minified and gzipped, this is what each import adds to a bundle.
        </p>
        <div className="widths">
          {widths.map(([name, bytes], i) => (
            <div
              key={name}
              className={i === 2 ? "hot" : undefined}
              style={{ "--w": `${(bytes / widest) * 100}%` } as CSSProperties}
            >
              <span className="l">{"ABCD"[i]}</span>
              <p className="v">
                <b>{kilobytes(bytes)} KB</b>
                <span>{name}</span>
              </p>
            </div>
          ))}
        </div>
        <p className="note">
          <a href="/size">Work out your own import</a>
        </p>
      </section>

      <section className="sec g">
        <h2>Also in the workbook</h2>
        <ul className="words">
          {also.map((name) => (
            <li key={name}>{name}</li>
          ))}
        </ul>
      </section>

      <section className="sec">
        <h2>Before you install</h2>
        <dl className="qs">
          {questions.map(([question, answer]) => (
            <div key={question}>
              <dt>{question}</dt>
              <dd>{answer}</dd>
            </div>
          ))}
        </dl>
      </section>
      <Sponsors />
    </Sheet>
  )
}
