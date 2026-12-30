const { toISOString, getUTCFullYear, getUTCMonth, getUTCDate, getTime } = Date.prototype

function digit(n: number): number {
  return 48 + (Math.floor(n) % 10)
}

export function isoDate(date: Date): string {
  const iso = date.toISOString
  if (iso !== toISOString) return iso.call(date)
  const year = getUTCFullYear.call(date)
  if (!(year >= 1000 && year <= 9999)) return iso.call(date)
  const time = getTime.call(date)
  const ms = time - Math.floor(time / 86400000) * 86400000
  const month = getUTCMonth.call(date) + 1
  const day = getUTCDate.call(date)
  const hour = Math.floor(ms / 3600000)
  const minute = Math.floor(ms / 60000) % 60
  const second = Math.floor(ms / 1000) % 60

  // Build one flat string to avoid retaining chains of partial timestamps.
  return String.fromCharCode(
    digit(year / 1000),
    digit(year / 100),
    digit(year / 10),
    digit(year),
    45,
    digit(month / 10),
    digit(month),
    45,
    digit(day / 10),
    digit(day),
    84,
    digit(hour / 10),
    digit(hour),
    58,
    digit(minute / 10),
    digit(minute),
    58,
    digit(second / 10),
    digit(second),
    46,
    digit(ms / 100),
    digit(ms / 10),
    digit(ms),
    90,
  )
}
