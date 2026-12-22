import {
  type CellValue,
  detectDelimiter,
  fromHtml,
  parseCsv,
  parseJson,
  parseNdjson,
  read,
  readXml,
  type Workbook,
} from "../../../src/index.ts"

export type Kind = "excel" | "csv" | "json" | "ndjson" | "xml" | "html"

export interface Source {
  name: string
  data: string | Uint8Array
  kind: Kind
}

export interface Options {
  header: boolean
  types: boolean
  skipEmpty: boolean
  separator: string
  flatten: boolean
  dropNamespaces: boolean
  skipHidden: boolean
  password: string
}

const extensions: Record<string, Kind> = {
  xlsx: "excel",
  xlsm: "excel",
  xls: "excel",
  xlsb: "excel",
  ods: "excel",
  csv: "csv",
  tsv: "csv",
  txt: "csv",
  json: "json",
  ndjson: "ndjson",
  jsonl: "ndjson",
  xml: "xml",
  html: "html",
  htm: "html",
}

const separators: Record<string, string> = {
  ",": "comma",
  ";": "semicolon",
  "\t": "tab",
  "|": "bar",
}

const toText = (data: string | Uint8Array) =>
  typeof data === "string" ? data : new TextDecoder().decode(data)

export function kindOf(name: string, data: string | Uint8Array): Kind {
  const known = name.includes(".") && extensions[name.split(".").pop()!.toLowerCase()]
  if (known) return known
  const text = toText(typeof data === "string" ? data : data.slice(0, 2000)).trim()
  if (text.startsWith("PK")) return "excel"
  if (text.startsWith("<")) return /<table/i.test(text) ? "html" : "xml"
  if (!/^[[{]/.test(text)) return "csv"
  try {
    JSON.parse(text)
    return "json"
  } catch {
    return /^\{.*\}\s*\n\s*\{/.test(text) ? "ndjson" : "json"
  }
}

const sheetName = (file: string) =>
  file
    .replace(/\.[^.]+$/, "")
    .replace(/[[\]:*?/\\]/g, " ")
    .slice(0, 31) || "Sheet1"

function fromObjects(
  name: string,
  { headers, data }: { headers: string[]; data: Record<string, CellValue>[] },
): Workbook {
  const rows = data.map((item) => headers.map((key) => item[key] ?? null))
  return { sheets: [{ name, rows: [headers, ...rows] }] }
}

export interface Opened {
  workbook: Workbook
  detail: string
}

export async function openSource(source: Source, options: Options): Promise<Opened> {
  const { data, kind } = source
  const name = sheetName(source.name)
  switch (kind) {
    case "excel": {
      const workbook = await read(data as Uint8Array, {
        readStyles: true,
        ...(options.password ? { password: options.password } : {}),
        ...(options.skipHidden ? { sheets: (sheet) => !sheet.hidden && !sheet.veryHidden } : {}),
      })
      return { workbook, detail: "" }
    }
    case "csv": {
      const rows = parseCsv(data, {
        typeInference: options.types,
        skipEmptyRows: options.skipEmpty,
        ...(options.separator ? { delimiter: options.separator } : {}),
      })
      const separator = options.separator || detectDelimiter(toText(data))
      return {
        workbook: { sheets: [{ name, rows }] },
        detail: `, separator ${separators[separator]}`,
      }
    }
    case "json":
      return {
        workbook: fromObjects(name, parseJson(data, { flatten: options.flatten })),
        detail: "",
      }
    case "ndjson":
      return { workbook: fromObjects(name, parseNdjson(data)), detail: "" }
    case "xml": {
      const result = readXml(data, {
        flatten: options.flatten,
        stripNamespaces: options.dropNamespaces,
      })
      return { workbook: fromObjects(name, result), detail: `, one row per ${result.rowTag}` }
    }
    case "html":
      return { workbook: { sheets: [{ ...fromHtml(toText(data)), name }] }, detail: "" }
  }
}
