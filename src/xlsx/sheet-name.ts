// Keep this independent of the formula walker for chart and print writers.
export function quoteSheetName(name: string): string {
  if (/^[a-z_]\w*$/i.test(name) && !/^(?:[a-z]{1,3}\d+|r\d*|c\d*|r\d*c\d*|true|false)$/i.test(name))
    return name
  return `'${name.replace(/'/g, "''")}'`
}
