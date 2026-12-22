export const number = (value: number) => value.toLocaleString("en")

export const many = (count: number, word: string) =>
  `${number(count)} ${word}${count === 1 ? "" : "s"}`

export function columnName(index: number): string {
  let name = ""
  for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) {
    name = String.fromCharCode(65 + ((n - 1) % 26)) + name
  }
  return name
}

export const milliseconds = (ms: number) => (ms < 1 ? "under 1 ms" : `${Math.round(ms)} ms`)
