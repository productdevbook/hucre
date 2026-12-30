import { expect, it } from "vitest"
import type { Sheet, Cell, Workbook } from "../src/_types"
import * as edit from "../src/sheet-ops"

type Address = { sheet: string; row: number; col: number; fixedRow: boolean; fixedCol: boolean }
type Term = Address | string
type Entry = { row: number; col: number; terms: Term[] }
const letter = (n: number) => String.fromCharCode(65 + n)

function parse(term: string): Term {
  const match = /^((?:'(?:[^']|'')*'|[\p{L}\d.]+)!)?(\$?)([A-Z])(\$?)(\d+)$/u.exec(term)
  if (!match || term.includes(":")) return term
  const [, sheet = "", x, col, y, row] = match
  return { sheet, row: Number(row) - 1, col: col.charCodeAt(0) - 65, fixedCol: !!x, fixedRow: !!y }
}

function offset(terms: Term[], dr: number, dc: number) {
  return terms.map((t) => {
    if (typeof t === "string") return t
    const row = t.row + (t.fixedRow ? 0 : dr),
      col = t.col + (t.fixedCol ? 0 : dc)
    return row < 0 || col < 0 ? "#REF!" : { ...t, row, col }
  })
}

function read(sheet: Sheet): Entry[] {
  const masters = new Map<number, Entry>()
  const entries: Entry[] = []
  for (const [key, c] of sheet.cells!) {
    const [row, col] = key.split(",").map(Number)
    const terms = c.formula?.split("+").map(parse) ?? []
    const entry = { row, col, terms }
    if (c.formulaType === "shared" && terms.length) masters.set(c.formulaSharedIndex!, entry)
    entries.push(entry)
  }
  for (const e of entries) {
    if (e.terms.length) continue
    const c = sheet.cells!.get(e.row + "," + e.col)!
    const master = masters.get(c.formulaSharedIndex!)!
    e.terms = offset(master.terms, e.row - master.row, e.col - master.col)
  }
  return entries
}

function fixture(name: string, q: string, foreign: boolean, random: (n: number) => number): Sheet {
  const cells = new Map<string, Cell>()
  const rows = Array.from({ length: 6 }, () => [random(10)])
  const hostile = ["'", "[", '"', "é", "."][random(5)].repeat(1 + random(64))
  for (let i = 0; i < 9; i++) {
    const r = 2 * Math.floor(i / 3),
      c = 2 * (i % 3) + 1
    const ref = letter(random(8)) + (1 + random(8))
    const text = [
      (foreign ? q : "") + ref,
      q + "$C3",
      q + "D$2",
      "$A$2",
      "Other!B3",
      "años1",
      "Rés10",
      "A1é",
      "Sheet1:Sheet3!A2",
      "'Q 1:Q 3'!B2",
      '"A1"',
      hostile,
    ].join("+")
    const base = {
      type: "formula",
      value: i,
      formulaType: "shared",
      formulaSharedIndex: i,
    } as const
    for (const [y, x] of [
      [1, 1],
      [0, 0],
      [1, 0],
      [0, 1],
    ]) {
      const master = x === 0 && y === 0
      cells.set(
        r + y + "," + (c + x),
        master
          ? {
              ...base,
              formula: text,
              formulaRef: letter(c) + (r + 1) + ":" + letter(c + 1) + (r + 2),
            }
          : { ...base },
      )
    }
  }
  return { name, rows, cells }
}

const operations = [
  "insertRows",
  "deleteRows",
  "insertColumns",
  "deleteColumns",
  "moveRows",
  "sortRows",
  "copyRange",
  "cloneSheet",
  "copySheetToWorkbook",
  "moveSheet",
  "removeSheet",
] as const

function scenario(op: (typeof operations)[number], seed: number) {
  let state = seed + 1
  function random(n: number) {
    state = (Math.imul(state, 1664525) + 1013904223) >>> 0
    return Math.floor((state * n) / 2 ** 32)
  }
  const [name, q] = [
    ["Özet", "Özet!"],
    ["O'Brien", "'O''Brien'!"],
    ["Sheet3", "Sheet3!"],
    ["A1", "'A1'!"],
    ["Ö.zet", "Ö.zet!"],
  ][seed % 5]
  const s = fixture(name, q, false, random),
    other = fixture("Other", q, true, random)
  const book: Workbook = { sheets: [s, other] }
  const before = read(s),
    external = read(other)
  if (op !== "sortRows" && random(2)) s.rows = []
  const at = seed % 6,
    count = 1 + random(6 - at)
  const axis = op.endsWith("Columns") ? "col" : "row"
  const positions = Array.from({ length: 16 }, (_, i) => i)
  let result = s,
    expected = before
  if (op === "copyRange") {
    const row = random(6),
      col = random(7)
    const dr = row - at,
      dc = col - 2
    const inside = (e: Entry, r: number, c: number) =>
      e.row >= r && e.row <= r + 1 && e.col >= c && e.col <= c + 1
    expected = before.filter((e) => !inside(e, row, col))
    for (const e of before)
      if (inside(e, at, 2))
        expected.push({ row: e.row + dr, col: e.col + dc, terms: offset(e.terms, dr, dc) })
    edit.copyRange(
      s,
      { startRow: at, startCol: 2, endRow: at + 1, endCol: 3 },
      { startRow: row, startCol: col },
    )
  } else if (op === "sortRows") {
    const order = s.rows
      .map((_, i) => i)
      .sort((a, b) => Number(s.rows[a][0]) - Number(s.rows[b][0]))
    for (const e of before) {
      const row = order.indexOf(e.row)
      e.terms = offset(e.terms, row - e.row, 0)
      e.row = row
    }
    edit.sortRows(s, 0)
  } else if (op === "cloneSheet" || op === "copySheetToWorkbook") {
    if (op === "cloneSheet") result = edit.cloneSheet(s, "R1C1")
    else {
      edit.copySheetToWorkbook(s, book, "R1C1")
      result = book.sheets[2]
    }
    for (const e of before)
      for (const t of e.terms) if (typeof t !== "string" && t.sheet === q) t.sheet = "'R1C1'!"
  } else if (op === "moveSheet") {
    edit.moveSheet(book, 0, 1)
    result = book.sheets[1]
  } else {
    if (op === "moveRows") {
      const to = random(7)
      if (to < at || to > at + count) {
        const cut = positions.splice(at, count)
        positions.splice(to > at ? to - count : to, 0, ...cut)
      }
      edit.moveRows(s, at, count, to, book)
    } else if (op === "removeSheet") {
      edit.removeSheet(book, 0)
    } else {
      if (op === "insertRows" || op === "insertColumns")
        positions.splice(at, 0, ...Array<number>(count).fill(-1))
      else positions.splice(at, count)
      edit[op](s, at, count, book)
    }
    const move = (entries: Entry[], local: boolean) =>
      entries.filter((e) => {
        if (local && op !== "removeSheet") {
          e[axis] = positions.indexOf(e[axis])
          if (e[axis] < 0) return false
        }
        e.terms = e.terms.map((t) => {
          if (typeof t === "string" || (t.sheet !== q && !(local && !t.sheet))) return t
          const next = positions.indexOf(t[axis])
          return next < 0 || op === "removeSheet" ? "#REF!" : { ...t, [axis]: next }
        })
        return true
      })
    if (op !== "removeSheet") expected = move(before, true)
    move(external, false)
  }
  const sort = (entries: Entry[]) => entries.sort((a, b) => a.row - b.row || a.col - b.col)
  return [
    JSON.stringify([sort(read(result)), sort(read(other))]),
    JSON.stringify([sort(expected), sort(external)]),
  ]
}

it.each(operations)("matches an independent reference model for %s", (op) => {
  for (let seed = 0; seed < 60; seed++) {
    const [actual, expected] = scenario(op, seed)
    expect(actual, "seed " + seed).toBe(expected)
  }
})
