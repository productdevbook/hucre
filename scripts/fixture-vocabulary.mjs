// Bun loads the same TypeScript ZIP and SAX readers used by the library,
// even when the suite runs before dist/ exists. No file contents or cell
// values are included in the report.
import { readFileSync, readdirSync } from "node:fs"
import { join, sep, relative } from "node:path"
import { ZipReader } from "../src/zip/reader.ts"
import { parseSax } from "../src/xml/parser.ts"

const directory = process.argv[2]
const smlUris = new Set([
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
  "http://purl.oclc.org/ooxml/spreadsheetml/main",
])
const odfUris = new Map(
  ["table", "number", "office"].map((prefix) => [
    `urn:oasis:names:tc:opendocument:xmlns:${prefix === "number" ? "datastyle" : prefix}:1.0`,
    prefix,
  ]),
)

async function collect(files, odf) {
  const examples = new Map()
  for (const file of files) {
    const zip = new ZipReader(readFileSync(join(directory, file)))
    for (const part of zip.entries()) {
      if (!part.endsWith(".xml")) continue
      const stack = []
      const seen = new Set()
      const namespaces = new Map()
      function resolve(name, attribute = false) {
        const colon = name.indexOf(":")
        const prefix = colon < 0 ? "" : name.slice(0, colon)
        const local = name.slice(colon + 1)
        const uri = attribute && !prefix ? "" : namespaces.get(prefix)
        if (!odf) return smlUris.has(uri) || (!prefix && !uri) ? local : undefined
        const canonical = odfUris.get(uri) ?? (uri === undefined ? prefix : undefined)
        return canonical ? canonical + ":" + local : undefined
      }
      function record(kind, name, owner) {
        const key = kind + ":" + name
        // Keep one example per owner in each part, independent of row count.
        const id = key + "/" + (owner ?? "")
        if (seen.has(id)) return
        seen.add(id)
        if (!examples.has(key)) examples.set(key, [])
        examples.get(key).push({ file, part, owner })
      }
      parseSax(new TextDecoder().decode(await zip.extract(part)), {
        onOpenTag(tag, attrs) {
          const restore = []
          for (const [key, value] of Object.entries(attrs)) {
            if (key !== "xmlns" && !key.startsWith("xmlns:")) continue
            const prefix = key.slice(6)
            restore.push([prefix, namespaces.get(prefix)])
            namespaces.set(prefix, value)
          }
          const name = resolve(tag)
          if (name) record("element", name, stack.at(-1)?.name ?? null)
          // ODF table attributes may occur on elements in other vocabularies.
          if (name || odf)
            for (const key of Object.keys(attrs)) {
              if (key === "xmlns" || key.startsWith("xmlns:")) continue
              const attr = resolve(key, true)
              if (attr) record("attribute", attr, name ?? tag)
            }
          stack.push({ name: name ?? tag, restore })
        },
        onCloseTag() {
          for (const [prefix, previous] of stack.pop().restore) {
            if (previous === undefined) namespaces.delete(prefix)
            else namespaces.set(prefix, previous)
          }
        },
      })
    }
  }
  return { fileCount: files.length, examples: Object.fromEntries(examples) }
}
const files = readdirSync(directory, { recursive: true, withFileTypes: true })
  .filter((entry) => entry.isFile())
  .map((entry) => join(entry.parentPath, entry.name))
const paths = files.map((file) => relative(directory, file).split(sep).join("/")).sort()
console.log(
  JSON.stringify([
    await collect(
      paths.filter((f) => /\.(xlsx|xlsb)$/.test(f)),
      false,
    ),
    await collect(
      paths.filter((f) => f.endsWith(".ods")),
      true,
    ),
  ]),
)
