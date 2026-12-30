// ODF cell range addresses, such as `$'My Sheet'.A1:$'My Sheet'.B4`.

/** The addresses of a space-separated list, whose quoted sheet names may hold spaces. */
export const addressList = (list: string): string[] => list.match(/(?:'[^']*'|[^ '])+/g) ?? []

/** `B:C` and `2:3` as the cells they cover, which is all an address can name. */
export function fullRange(range: string): string {
  // Cell letters may be lower case in the model, a sheet name before `!` not.
  const at = range.lastIndexOf("!") + 1
  const cells = range
    .slice(at)
    .toUpperCase()
    .replace(/^(\$?)([A-Z]{1,3}):(\$?)([A-Z]{1,3})$/, "$1$2$11:$3$4$31048576")
    .replace(/^(\$?)(\d+):(\$?)(\d+)$/, "$1A$1$2:$3XFD$3$4")
  return range.slice(0, at) + cells
}

/** The sheet an address is on and its range in A1 form, without the sheet. */
export function splitAddress(address: string): { sheet: string; cells: string[] } {
  const halves = address.match(/(?:'[^']*'|[^':])+/g) ?? [""]
  const first = halves[0]!
  let sheet = first.slice(0, first.lastIndexOf(".")).replace(/^\$/, "")
  if (sheet.startsWith("'")) sheet = sheet.slice(1, -1).replaceAll("''", "'")
  return { sheet, cells: halves.map((half) => half.slice(half.lastIndexOf(".") + 1)) }
}
