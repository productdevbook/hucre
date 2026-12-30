// What styles.xml holds that no cell carries, kept for saveXlsx.
import type { StylesCollectorOptions } from "./styles-writer"
import { parseStyles, resolveStyle } from "./styles"
import { BUILTIN_NUM_FMTS, BUILTIN_NUM_FMT_IDS } from "./builtin-num-fmts"
import { writeXml } from "./sheet-capture"
import { parseXml, type XmlElement } from "../xml/parser"
import { allElements, childElements, findChild } from "../xml/tree"
import * as part from "./package-parts"

export function openedStyles(
  entries: ReadonlyMap<string, Uint8Array>,
  owner: object,
): StylesCollectorOptions {
  const bytes = entries.get(part.STYLES)
  if (!bytes) return {}
  const decoder = new TextDecoder()
  const xml = decoder.decode(bytes)
  const parsed = parseStyles(xml)

  // Writing a built-in date format as a custom code would freeze its locale.
  const builtinNumFmtIds = new Map<string, number>()
  const custom = new Set(parsed.numFmts.values())
  for (const xf of parsed.cellXfs) {
    if (parsed.numFmts.has(xf.numFmtId)) continue
    const code = BUILTIN_NUM_FMTS[xf.numFmtId]
    if (code !== undefined && !custom.has(code) && BUILTIN_NUM_FMT_IDS.get(code) === xf.numFmtId)
      builtinNumFmtIds.set(code, xf.numFmtId)
  }

  const root = parseXml(xml)
  const tableStyles = findChild(root, "tableStyles")
  const styled = !!tableStyles && childElements(tableStyles).length > 0
  // Custom table styles and pivot tables name dxfs by position, so those stay where they were.
  const indexed =
    styled ||
    [...entries].some(
      ([path, data]) =>
        /^xl\/pivotTables\/[^/]+\.xml$/i.test(path) && decoder.decode(data).includes("dxfId="),
    )
  const palette = findChild(findChild(root, "colors") ?? root, "indexedColors")
  const colors = palette && childElements(palette).map((color) => color.attrs.rgb)

  function standalone(node: XmlElement): string {
    for (const el of allElements(node)) {
      el.tag = el.local
      el.children = el.children.filter((c) => typeof c === "string" || c.local !== "extLst")
      for (const name in el.attrs) if (name.includes(":")) delete el.attrs[name]
      const rgb = colors?.[Number(el.attrs.indexed)]
      if (rgb) {
        el.attrs.rgb = rgb
        delete el.attrs.indexed
      }
    }
    return writeXml(node)
  }

  let namedStyles: StylesCollectorOptions["namedStyles"]
  const styleXfs = findChild(root, "cellStyleXfs")
  const cellStyles = findChild(root, "cellStyles")
  if (styleXfs && cellStyles && parsed.cellStyleXfs!.length > 1) {
    const full = { ...parsed, cellXfs: parsed.cellStyleXfs!, kept: undefined }
    namedStyles = {
      xfs: childElements(styleXfs).map((node, i) => ({
        attrs: node.attrs,
        // A built-in number format stays under its id; a code would freeze its locale.
        style: {
          ...resolveStyle(full, i),
          ...(!parsed.numFmts.has(full.cellXfs[i]!.numFmtId) && { numFmt: undefined }),
        },
        children: childElements(node)
          .filter((child) => child.local !== "extLst")
          .map(standalone)
          .join(""),
      })),
      cellStyles: standalone(cellStyles),
      owner,
    }
  }

  const dxfs = indexed ? findChild(root, "dxfs") : undefined
  return {
    builtinNumFmtIds,
    defaultXf: parsed.cellXfs[0],
    dxfs: dxfs && childElements(dxfs).map((dxf, i) => [standalone(dxf), parsed.dxfs[i]]),
    tableStyles: styled ? standalone(tableStyles) : undefined,
    namedStyles,
  }
}
