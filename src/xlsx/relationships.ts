// ── Relationships Parser ──────────────────────────────────────────────
// Parses .rels files (OPC relationship parts) from an XLSX package, and
// the two path rules that go with them: where a relationship's target
// lands, and which attribute carries the rId.
//
// `readXlsx`, `streamXlsxRows` and `readXlsb` all walk a package the same
// way and each used to carry its own copy of these. One copy, so a
// package the buffered reader can open is one the streaming reader can.

import { parseXml } from "../xml/parser"

export interface Relationship {
  id: string
  type: string
  target: string
  targetMode?: string
}

/**
 * Parse a .rels XML file and return an array of relationships.
 */
export function parseRelationships(xml: string): Relationship[] {
  const doc = parseXml(xml)
  const rels: Relationship[] = []

  for (const child of doc.children) {
    if (typeof child === "string") continue
    const local = child.local || child.tag

    if (local === "Relationship") {
      const id = child.attrs["Id"] ?? ""
      const type = child.attrs["Type"] ?? ""
      const target = child.attrs["Target"] ?? ""
      const targetMode = child.attrs["TargetMode"]
      if (id && type && target) {
        const rel: Relationship = { id, type, target }
        if (targetMode) rel.targetMode = targetMode
        rels.push(rel)
      }
    }
  }

  return rels
}

/**
 * Resolve a relative target path against a base directory.
 * E.g. resolvePath("xl/_rels", "../worksheets/sheet1.xml") → "xl/worksheets/sheet1.xml"
 */
export function resolvePath(base: string, target: string): string {
  // If target starts with /, it's absolute from the package root
  if (target.startsWith("/")) return target.slice(1)

  const baseParts = base.split("/").filter(Boolean)
  const targetParts = target.split("/").filter(Boolean)

  for (const part of targetParts) {
    if (part === "..") {
      baseParts.pop()
    } else if (part !== ".") {
      baseParts.push(part)
    }
  }

  return baseParts.join("/")
}

/**
 * Get the directory portion of a path.
 * E.g. "xl/workbook.xml" → "xl"
 */
export function dirname(path: string): string {
  const idx = path.lastIndexOf("/")
  return idx === -1 ? "" : path.slice(0, idx)
}

/**
 * Relationship IDs such as "cacheOne" need not start with "rId".
 * Identify the attribute by its namespace. Scopes run from the document
 * root to this element, so the closest declaration wins. A conventional
 * `r:id` whose prefix is not declared anywhere is still accepted, as
 * readers did before attributes were resolved by namespace.
 */
export function findRIdAttr(
  attrs: Record<string, string>,
  scopes: ReadonlyArray<Record<string, string>>,
): string | undefined {
  for (const key of Object.keys(attrs)) {
    if (!key.endsWith(":id")) continue
    const declaration = `xmlns:${key.slice(0, -3)}`
    const namespace = scopes.findLast((scope) => Object.hasOwn(scope, declaration))?.[declaration]
    if (
      namespace === "http://schemas.openxmlformats.org/officeDocument/2006/relationships" ||
      namespace === "http://purl.oclc.org/ooxml/officeDocument/relationships" ||
      (namespace === undefined && (key === "r:id" || key === "R:id"))
    ) {
      return attrs[key]
    }
  }
  return undefined
}

// ── OOXML Relationship Types ─────────────────────────────────────────

// Transitional namespace (OOXML 2006/Transitional — most common)
const NS_TRANSITIONAL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
// Strict namespace (OOXML Strict — Excel 2013+ "Strict Open XML" save mode)
const NS_STRICT = "http://purl.oclc.org/ooxml/officeDocument/relationships"

/**
 * Match a relationship type against both Transitional and Strict OOXML namespaces.
 * Excel 2013+ can save in Strict mode which uses different namespace URIs.
 */
export function matchesRelType(rel: string, type: string): boolean {
  return (
    rel === `${NS_TRANSITIONAL}/${type}` ||
    rel === `${NS_STRICT}/${type}` ||
    rel.endsWith("/" + type)
  )
}
