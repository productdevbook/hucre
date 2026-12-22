export const targets = ["xlsx", "ods", "csv", "json", "ndjson", "xml", "html", "md"] as const
export type Target = (typeof targets)[number]
