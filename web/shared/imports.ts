export const imports = [
  { id: "csv", label: "CSV", from: "csv", names: ["parseCsv", "writeCsv"] },
  { id: "read", label: "Read XLSX", from: "xlsx", names: ["readXlsx"] },
  { id: "write", label: "Write XLSX", from: "xlsx", names: ["writeXlsx"] },
  { id: "ods", label: "ODS", from: "ods", names: ["readOds", "writeOds"] },
  { id: "json", label: "JSON", from: "json", names: ["parseJson", "writeJson"] },
  { id: "xml", label: "XML", from: "xml", names: ["readXml", "writeXml"] },
] as const

export const kilobytes = (bytes: number) => (bytes / 1024).toFixed(1)

const maskOf = (chosen: readonly number[]) => chosen.reduce((mask, i) => mask | (1 << i), 0)

export function importCost(sizes: Record<string, number>, chosen: readonly number[]) {
  if (!chosen.length) return { total: "0 KB", note: "Nothing imported yet." }
  const together = sizes[maskOf(chosen)]
  const apart = chosen.reduce((sum, i) => sum + sizes[1 << i], 0)
  return {
    total: `${kilobytes(together)} KB`,
    note:
      chosen.length > 1
        ? `together, gzipped. ${kilobytes(apart - together)} KB is shared.`
        : "gzipped, all its code included.",
  }
}

export function importLines(chosen: readonly number[]): [names: string, from: string][] {
  const byEntry = new Map<string, string[]>()
  for (const i of chosen) {
    const { from, names } = imports[i]
    byEntry.set(from, [...(byEntry.get(from) ?? []), ...names])
  }
  return [...byEntry].map(([from, names]) => [names.join(", "), `hucre/${from}`])
}
