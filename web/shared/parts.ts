export const parts = [
  { art: "styles", name: "Cell styles", rebuilt: true },
  { art: "formats", name: "Conditional formats", rebuilt: true },
  { art: "tables", name: "Tables", rebuilt: true },
  { art: "images", name: "Pictures", rebuilt: true },
  { art: "notes", name: "Notes", rebuilt: true },
  { art: "spark", name: "Sparklines", rebuilt: true },
  { art: "charts", name: "Charts", rebuilt: false },
  { art: "pivots", name: "Pivot tables", rebuilt: false },
  { art: "macros", name: "Macros", rebuilt: false },
  { art: "slicers", name: "Slicers", rebuilt: false },
  { art: "timelines", name: "Timelines", rebuilt: false },
  { art: "threads", name: "Comment threads", rebuilt: false },
  { art: "values", name: "Values, formulas", rebuilt: true },
  { art: "merges", name: "Merged cells", rebuilt: true },
  { art: "valid", name: "Dropdown lists", rebuilt: true },
  { art: "freeze", name: "Frozen panes", rebuilt: true },
  { art: "filters", name: "Value filters", rebuilt: true },
  { art: "lock", name: "Sheet protection", rebuilt: true },
  { art: "checks", name: "Checkboxes", rebuilt: true },
  { art: "links", name: "Links to other files", rebuilt: false },
] as const

export const partsSummary = (count: number, lost: number) =>
  lost
    ? `${count - lost} of ${count} come through, ${lost} are left behind.`
    : `All ${count} are still in the file.`
