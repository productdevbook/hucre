import type { ReadOptions } from "./_types"

interface SheetEntry {
  name: string
  hsState: number
}

/** `ReadOptions.sheets` for the legacy readers, with the meaning `readXlsx` gives it. */
export function selectSheets<T extends SheetEntry>(all: T[], filter: ReadOptions["sheets"]): T[] {
  if (typeof filter === "function") {
    return all.filter(({ name, hsState }, index) =>
      filter({ name, index, hidden: hsState === 1, veryHidden: hsState === 2 }, index),
    )
  }
  if (!filter?.length) return all
  return filter.flatMap((spec) => {
    const found = typeof spec === "number" ? all[spec] : all.find((sheet) => sheet.name === spec)
    return found ? [found] : []
  })
}
