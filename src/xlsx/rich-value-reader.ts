// ── Rich Value Reader (pictures placed in a cell) ─────────────────
// Excel's Insert > Picture > Place in Cell stores the picture as a rich
// value, not as a drawing anchor. A cell points at it with `vm`:
//
//   <c r="G3" t="e" vm="1"><v>#VALUE!</v></c>
//   xl/metadata.xml                  — valueMetadata[vm] → futureMetadata
//                                      "XLRICHVALUE" block → `<xlrd:rvb i="K"/>`
//   xl/richData/rdrichvalue.xml      — rich value K: `<rv s="S"><v>…</v></rv>`
//   xl/richData/rdrichvaluestructure.xml
//                                    — structure S: `_localImage`, whose key
//                                      `_rvRel:LocalImageIdentifier` names the
//                                      position of the relationship index
//   xl/richData/richValueRel.xml     — relationship index → rId
//   xl/richData/_rels/richValueRel.xml.rels
//                                    — rId → xl/media/imageN.*
//
// Reference: [MS-XLSX] §2.5.97 (Rich Value Data), §2.2.5 (Metadata).

import { parseXml } from "../xml/parser"
import type { XmlNode } from "../xml/parser"
import { childElements, findChild, findDescendant, parseIntSafe } from "../xml/tree"
import { findRIdAttr } from "./relationships"

/** Metadata type name Excel reserves for rich values. */
const XLRICHVALUE = "XLRICHVALUE"

/** Structure type of a picture placed in a cell. */
const LOCAL_IMAGE = "_localImage"

/** Key of a `_localImage` structure holding the index into richValueRel.xml. */
const LOCAL_IMAGE_KEY = "_rvRel:LocalImageIdentifier"

/** One `<s>` of rdrichvaluestructure.xml. */
export interface RichValueStructure {
  type: string
  /** Key names, in the order the values of a rich value follow them. */
  keys: string[]
}

/** One `<rv>` of rdrichvalue.xml. */
export interface RichValue {
  /** Zero-based index into the structures. */
  structure: number
  values: string[]
}

/**
 * Resolve each `vm` in the package to the rich value it points at.
 *
 * Returns the one-based valueMetadata index → the zero-based rich value
 * index named by the `rvb` of its XLRICHVALUE futureMetadata block. A
 * `vm` that resolves to some other kind of value metadata is left out.
 */
export function parseRichValueMetadata(xml: string): Map<number, number> {
  const out = new Map<number, number>()
  const root = parseXml(xml)
  const meta = root.local === "metadata" ? root : findChild(root, "metadata")
  if (!meta) return out

  const typeNames: string[] = []
  const types = findChild(meta, "metadataTypes")
  if (types) {
    for (const type of childElements(types)) {
      if (type.local === "metadataType") typeNames.push(type.attrs["name"] ?? "")
    }
  }

  const blocks: number[] = []
  for (const future of childElements(meta)) {
    if (future.local !== "futureMetadata" || future.attrs["name"] !== XLRICHVALUE) continue
    for (const bk of childElements(future)) {
      if (bk.local !== "bk") continue
      blocks.push(parseIntSafe(findDescendant(bk, "rvb")?.attrs["i"], -1))
    }
  }

  const valueMetadata = findChild(meta, "valueMetadata")
  if (!valueMetadata) return out

  let index = 0
  for (const bk of childElements(valueMetadata)) {
    if (bk.local !== "bk") continue
    index++
    for (const rc of childElements(bk)) {
      if (rc.local !== "rc") continue
      if (typeNames[parseIntSafe(rc.attrs["t"], 0) - 1] !== XLRICHVALUE) continue
      const rich = blocks[parseIntSafe(rc.attrs["v"], -1)]
      if (rich !== undefined && rich >= 0) out.set(index, rich)
    }
  }
  return out
}

/** Parse `xl/richData/rdrichvaluestructure.xml`. */
export function parseRichValueStructures(xml: string): RichValueStructure[] {
  const out: RichValueStructure[] = []
  for (const s of childElements(parseXml(xml))) {
    if (s.local !== "s") continue
    const keys: string[] = []
    for (const k of childElements(s)) {
      if (k.local === "k") keys.push(k.attrs["n"] ?? "")
    }
    out.push({ type: s.attrs["t"] ?? "", keys })
  }
  return out
}

/** Parse `xl/richData/rdrichvalue.xml`. */
export function parseRichValues(xml: string): RichValue[] {
  const out: RichValue[] = []
  for (const rv of childElements(parseXml(xml))) {
    if (rv.local !== "rv") continue
    const values: string[] = []
    for (const v of childElements(rv)) {
      if (v.local !== "v") continue
      let text = ""
      for (const c of v.children as XmlNode[]) {
        if (typeof c === "string") text += c
      }
      values.push(text)
    }
    out.push({ structure: parseIntSafe(rv.attrs["s"], -1), values })
  }
  return out
}

/** Parse `xl/richData/richValueRel.xml` into its relationship ids, in index order. */
export function parseRichValueRels(xml: string): string[] {
  const out: string[] = []
  const root = parseXml(xml)
  for (const rel of childElements(root)) {
    if (rel.local !== "rel") continue
    out.push(findRIdAttr(rel.attrs, [root.attrs, rel.attrs]) ?? rel.attrs["id"] ?? "")
  }
  return out
}

/**
 * For every `vm` whose rich value is a `_localImage`, the index into
 * richValueRel.xml of its picture. A rich value of any other structure
 * (a stock, a geography, a linked data type) is left out.
 */
export function resolveLocalImageRels(
  richOfVm: ReadonlyMap<number, number>,
  structures: readonly RichValueStructure[],
  values: readonly RichValue[],
): Map<number, number> {
  const out = new Map<number, number>()
  for (const [vm, richIndex] of richOfVm) {
    const rich = values[richIndex]
    const structure = rich ? structures[rich.structure] : undefined
    if (!rich || !structure || structure.type !== LOCAL_IMAGE) continue
    const relIndex = parseIntSafe(rich.values[structure.keys.indexOf(LOCAL_IMAGE_KEY)], -1)
    if (relIndex >= 0) out.set(vm, relIndex)
  }
  return out
}
