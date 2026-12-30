// ODF cell range addresses, such as `$'My Sheet'.A1:$'My Sheet'.B4`.

/** The addresses of a space-separated list, whose quoted sheet names may hold spaces. */
export const addressList = (list: string): string[] => list.match(/(?:'[^']*'|[^ '])+/g) ?? []

/** The sheet an address is on and its range in A1 form, without the sheet. */
export function splitAddress(address: string): { sheet: string; cells: string[] } {
  const halves = address.match(/(?:'[^']*'|[^':])+/g) ?? [""]
  const first = halves[0]!
  let sheet = first.slice(0, first.lastIndexOf(".")).replace(/^\$/, "")
  if (sheet.startsWith("'")) sheet = sheet.slice(1, -1).replaceAll("''", "'")
  return { sheet, cells: halves.map((half) => half.slice(half.lastIndexOf(".") + 1)) }
}
