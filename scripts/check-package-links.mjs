// Cross-part assertions for generated Transitional workbooks only. A
// schema can validate a relationship even when its target is absent.
import { ok, deepStrictEqual } from "node:assert/strict"
import { readFileSync } from "node:fs"
import { posix } from "node:path"
import { ZipReader } from "../src/zip/reader.ts"
import { parseXml } from "../src/xml/parser.ts"
import { childElements, findChild, readChildText } from "../src/xml/tree.ts"
import { cellRef } from "../src/_cell-address.ts"

function notes(drawing) {
  const cells = []
  for (const shape of childElements(drawing)) {
    const client = findChild(shape, "ClientData")
    if (client?.attrs.ObjectType !== "Note") continue
    const coordinates = readChildText(client, "Anchor").split(",")
    const [left, , top, , right, , bottom] = coordinates.map(Number)
    ok(
      coordinates.length === 8 &&
        coordinates.every((value) => /^\d+$/.test(value.trim())) &&
        left < right &&
        right < 16384 &&
        top < bottom &&
        bottom < 1048576,
      "invalid anchor",
    )
    const row = readChildText(client, "Row")
    const col = readChildText(client, "Column")
    ok(/^\d+$/.test(row) && /^\d+$/.test(col) && Number(row) < 1048576, "invalid note target")
    cells.push(cellRef(Number(row), Number(col)))
  }
  return cells.sort()
}

export async function checkLinks(bytes) {
  const zip = new ZipReader(bytes)
  const paths = new Set(zip.entries())
  const xml = async (path) => parseXml(new TextDecoder().decode(await zip.extract(path)))
  const counts = { internal: 0, external: 0, notes: 0 }
  const checked = new Set()
  ok(paths.has("_rels/.rels"), "missing package relationships")
  for (const path of paths) {
    if (!path.endsWith(".rels")) continue
    const dir = posix.dirname(posix.dirname(path))
    const ids = new Set()
    let comments, drawing
    for (const { attrs } of childElements(await xml(path))) {
      ok(attrs.Id && !ids.has(attrs.Id), "duplicate ID in " + path)
      ids.add(attrs.Id)
      if (attrs.TargetMode === "External") {
        counts.external++
        continue
      }
      const target = posix.resolve("/", dir, attrs.Target).slice(1)
      ok(paths.has(target), "missing target " + target + " in " + path)
      counts.internal++
      if (attrs.Type.endsWith("/comments")) comments = target
      if (attrs.Type.endsWith("/vmlDrawing")) drawing = target
    }
    if (!comments && !drawing) continue
    ok(comments && drawing, "unpaired comments and VML drawing")
    const list = findChild(await xml(comments), "commentList")
    const refs = childElements(list)
      .map((c) => c.attrs.ref)
      .sort()
    deepStrictEqual(notes(await xml(drawing)), refs, "note targets differ from comments")
    counts.notes += refs.length
    checked.add(drawing)
    checked.add(comments)
  }
  for (const path of paths)
    if (path.endsWith(".vml") || /^xl\/comments\d+\.xml$/.test(path))
      ok(checked.has(path), "unlinked note part " + path)
  return counts
}

if (import.meta.main) console.log(JSON.stringify(await checkLinks(readFileSync(process.argv[2]))))
