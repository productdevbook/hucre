// ODF lengths against the model's units: column widths in characters at
// 7px each plus 5px of padding (96 DPI), row heights in points.

const POINTS: Record<string, number> = {
  pt: 1,
  pc: 12,
  in: 72,
  cm: 72 / 2.54,
  mm: 72 / 25.4,
  px: 0.75,
}

function toPoints(length: string | undefined): number | undefined {
  // The bound and the non-overlapping alternatives keep a hostile digit run cheap.
  if (!length || length.length > 32) return undefined
  const match = /^(\d+(?:\.\d*)?|\.\d+)(pt|pc|in|cm|mm|px)$/.exec(length)
  return match ? Number(match[1]) * POINTS[match[2]!]! : undefined
}

const round = (value: number) => Math.round(value * 100) / 100

export function pointsFromLength(length: string | undefined): number | undefined {
  const points = toPoints(length)
  return points === undefined ? undefined : round(points)
}

export function charsFromLength(length: string | undefined): number | undefined {
  const points = toPoints(length)
  return points === undefined ? undefined : Math.max(0, round((points / 0.75 - 5) / 7))
}

export function lengthFromChars(width: number): string {
  return `${((Math.max(0, width) * 7 + 5) / 96).toFixed(4)}in`
}
