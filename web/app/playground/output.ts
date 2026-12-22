import {
  type CellValue,
  colToLetter,
  read,
  toHtml,
  toMarkdown,
  toWriteOptions,
  type Workbook,
  writeCsv,
  writeJson,
  writeNdjson,
  writeOds,
  type WriteOptions,
  writeXlsx,
  writeXml,
} from "../../../src/index.ts"
import { disambiguate } from "../../../src/_objects.ts"
import { many } from "#shared/format"
import { markup, join, type Markup } from "#shared/html"
import type { Target } from "#shared/targets"
import type { Options, Source } from "./source.ts"

export interface Job {
  source: Source
  options: Options
  workbook: Workbook
  sheetIndex: number
}

export interface Output {
  file: string | Uint8Array
  text: string
}

export const sheetWidth = (rows: CellValue[][]) =>
  Math.min(40, Math.max(1, ...rows.slice(0, 200).map((row) => row.length)))

const activeSheet = ({ workbook, sheetIndex }: Job) => workbook.sheets[sheetIndex]

export const headerNames = (head: CellValue[], width: number) =>
  disambiguate(
    Array.from({ length: width }, (_, i) => String(head[i] ?? "").trim() || colToLetter(i)),
  )

function columnNames(job: Job): string[] {
  const { rows } = activeSheet(job)
  const width = rows.reduce((most, row) => Math.max(most, row.length), 1)
  return headerNames(job.options.header ? (rows[0] ?? []) : [], width)
}

function toObjects(job: Job): Record<string, CellValue>[] {
  const names = columnNames(job)
  return activeSheet(job)
    .rows.slice(job.options.header ? 1 : 0)
    .map((row) => Object.fromEntries(names.map((name, i) => [name, row[i] ?? null])))
}

const xmlName = (name: string) =>
  name.replace(/[^\p{L}\p{N}_.@#-]/gu, "_").replace(/^(?=[\d.-])/, "_")

const needsXmlNames = (job: Job) => columnNames(job).some((name) => xmlName(name) !== name)

const xmlNamesCollide = (job: Job) => {
  const names = columnNames(job)
  return new Set(names.map(xmlName)).size < names.length
}

function toXmlObjects(job: Job): Record<string, CellValue>[] {
  const collide = xmlNamesCollide(job)
  return toObjects(job).map((item) =>
    Object.fromEntries(
      Object.entries(item).map(([name, value], i) => [
        collide ? `${xmlName(name)}_${i + 1}` : xmlName(name),
        value,
      ]),
    ),
  )
}

async function writeWorkbook(
  { source, options, workbook }: Job,
  write: (options: WriteOptions) => Promise<Uint8Array>,
): Promise<Output> {
  const dropped = new Set<string>([
    ...(options.password ? ["password"] : []),
    ...(/\.xlsm$/i.test(source.name) ? ["macros"] : []),
  ])
  const file = await write(
    toWriteOptions(workbook, {
      onDrop: ({ field }) =>
        dropped.add(
          field
            .replace(/([A-Z])/g, " $1")
            .toLowerCase()
            .replace("color", "colour"),
        ),
    }),
  )
  const back = await read(file)
  const sheets = back.sheets.map(
    ({ name, rows }) =>
      `${name}: ${many(rows.length, "row")}, ${many(rows[0]?.length ?? 0, "column")}`,
  )
  return {
    file,
    text: [
      "Opened again after writing:",
      sheets.join("\n"),
      ...(dropped.size ? [`Left behind: ${[...dropped].join(", ")}`] : []),
    ].join("\n\n"),
  }
}

const plain = (file: string): Output => ({
  file,
  text: file.length > 60_000 ? `${file.slice(0, 60_000)}\n\nThe rest is in the download.` : file,
})

const writers: Record<Target, (job: Job) => Output | Promise<Output>> = {
  xlsx: (job) => writeWorkbook(job, writeXlsx),
  ods: (job) => writeWorkbook(job, writeOds),
  csv: (job) => plain(writeCsv(activeSheet(job).rows)),
  json: (job) => plain(writeJson(toObjects(job), { pretty: true })),
  ndjson: (job) => plain(writeNdjson(toObjects(job))),
  xml: (job) => plain(writeXml(toXmlObjects(job), { pretty: true })),
  html: (job) => plain(toHtml(activeSheet(job), { hasHeaderRow: job.options.header })),
  md: (job) => plain(toMarkdown(activeSheet(job), { hasHeaderRow: job.options.header })),
}

export const writeOutput = (job: Job, target: Target) => writers[target](job)

function assign(result: string, name: string, input: string, settings: (Markup | false)[]): Markup {
  const given = settings.filter((setting) => setting !== false)
  const options =
    given.length > 1
      ? markup`, {\n  ${join(given, ",\n  ")},\n}`
      : given.length
        ? markup`, { ${given[0]} }`
        : ""
  const waits = name.startsWith("await ")
  return markup`const ${result} = ${waits ? "await " : ""}<b>${name.replace("await ", "")}</b>(${input}${options})`
}

const nested = ({ flatten }: Options) => !flatten && markup`flatten: false`

function readCode({ source, options }: Job): Markup {
  switch (source.kind) {
    case "excel":
      return assign("wb", "await read", "bytes", [
        markup`readStyles: true`,
        options.password !== "" && markup`password`,
        options.skipHidden && markup`sheets: (s) => !s.hidden && !s.veryHidden`,
      ])
    case "csv":
      return assign("rows", "parseCsv", "text", [
        options.types && markup`typeInference: true`,
        options.skipEmpty && markup`skipEmptyRows: true`,
        options.separator !== "" && markup`delimiter: <i>${JSON.stringify(options.separator)}</i>`,
      ])
    case "json":
      return assign("{ data }", "parseJson", "text", [nested(options)])
    case "ndjson":
      return assign("{ data }", "parseNdjson", "text", [])
    case "xml":
      return assign("{ data }", "readXml", "text", [
        nested(options),
        options.dropNamespaces && markup`stripNamespaces: true`,
      ])
    case "html":
      return markup`const sheet = <b>fromHtml</b>(text)`
  }
}

interface Shape {
  setup?: Markup
  value: string
}

const holdsObjects = ({ source }: Job) => ["json", "ndjson", "xml"].includes(source.kind)

const rowsSetup = markup`const head = Object.keys(data[0])
const rows = [head, ...data.map((d) => head.map((h) => d[h]))]`

function asSheet(job: Job): Shape {
  if (job.source.kind === "excel") return { value: `wb.sheets[${job.sheetIndex}]` }
  if (job.source.kind === "html") return { value: "sheet" }
  return {
    setup: holdsObjects(job) ? rowsSetup : undefined,
    value: `{ name: ${JSON.stringify(activeSheet(job).name)}, rows }`,
  }
}

function asRows(job: Job): Shape {
  const { setup, value } = asSheet(job)
  return { setup, value: value.startsWith("{") ? "rows" : `${value}.rows` }
}

function asWorkbook(job: Job): Shape {
  if (job.source.kind === "excel") return { value: "toWriteOptions(wb)" }
  const { setup, value } = asSheet(job)
  const named =
    value === "sheet" ? `{ ...sheet, name: ${JSON.stringify(activeSheet(job).name)} }` : value
  return { setup, value: `{ sheets: [${named}] }` }
}

function asObjects(job: Job): Shape {
  if (!job.options.header) {
    const { setup, value } = asRows(job)
    const named = markup`const records = ${value}.map((row) => Object.fromEntries(
  row.map((v, i) => [<b>colToLetter</b>(i), v])))`
    return { setup: setup ? join([setup, named], "\n") : named, value: "records" }
  }
  if (holdsObjects(job)) return { value: "data" }
  return {
    setup: markup`const { data } = <b>sheetToObjects</b>(${asSheet(job).value})`,
    value: "data",
  }
}

function asXmlObjects(job: Job): Shape {
  const objects = asObjects(job)
  if (!needsXmlNames(job)) return objects
  const pair = xmlNamesCollide(job)
    ? "([k, v], i) => [`${tag(k)}_${i + 1}`, v]"
    : "([k, v]) => [tag(k), v]"
  return {
    setup: join(
      [
        ...(objects.setup ? [objects.setup] : []),
        markup`const tag = (k) => k
  .replace(/[^\\p{L}\\p{N}_.@#-]/gu, <i>"_"</i>)
  .replace(/^(?=[\\d.-])/, <i>"_"</i>)
const named = ${objects.value}.map((d) => Object.fromEntries(
  Object.entries(d).map(${pair})))`,
      ],
      "\n",
    ),
    value: "named",
  }
}

const calls: Record<
  Target,
  { shape: (job: Job) => Shape; call: (value: string, header: boolean) => Markup }
> = {
  xlsx: { shape: asWorkbook, call: (value) => markup`await <b>writeXlsx</b>(${value})` },
  ods: { shape: asWorkbook, call: (value) => markup`await <b>writeOds</b>(${value})` },
  csv: { shape: asRows, call: (value) => markup`<b>writeCsv</b>(${value})` },
  json: { shape: asObjects, call: (value) => markup`<b>writeJson</b>(${value}, { pretty: true })` },
  ndjson: { shape: asObjects, call: (value) => markup`<b>writeNdjson</b>(${value})` },
  xml: {
    shape: asXmlObjects,
    call: (value) => markup`<b>writeXml</b>(${value}, { pretty: true })`,
  },
  html: {
    shape: asSheet,
    call: (value, header) => markup`<b>toHtml</b>(${value}, { hasHeaderRow: ${header} })`,
  },
  md: {
    shape: asSheet,
    call: (value, header) => markup`<b>toMarkdown</b>(${value}, { hasHeaderRow: ${header} })`,
  },
}

export function outputCode(job: Job, target: Target): Markup {
  const { shape, call } = calls[target]
  const { setup, value } = shape(job)
  return join(
    [
      readCode(job),
      ...(setup ? [setup] : []),
      markup`const out = ${call(value, job.options.header)}`,
    ],
    "\n",
  )
}
