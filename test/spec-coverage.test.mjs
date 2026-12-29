import { spawnSync } from "node:child_process"
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs"
import { tmpdir } from "node:os"
import { join, resolve } from "node:path"
import { afterEach, beforeEach, expect, it } from "vitest"

let dir
beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), "hucre-evidence-"))
})
afterEach(() => rmSync(dir, { recursive: true, force: true }))

function run(...args) {
  return spawnSync(process.execPath, ["scripts/spec-coverage.mjs", ...args], { encoding: "utf8" })
}

function evidence(report) {
  const output = join(dir, "evidence.json")
  const args = ["--evidence", output]
  if (report) {
    const input = join(dir, "results.json")
    writeFileSync(input, JSON.stringify(report))
    args.push("--vitest", input)
  }
  const { status, stderr } = run(...args)
  expect(stderr).toBe("")
  return { status, ...JSON.parse(readFileSync(output, "utf8")) }
}

it("lists precisely the mapped files and gives static references no pass credit", () => {
  const { status, summary, clauses, byStandard } = evidence()
  expect(status).toBe(0)
  expect(summary.unverified).toBe(summary.mappings)
  expect(summary.unverifiedClauses).toBe(summary.clauses)
  expect(summary.passedClauses).toBe(0)
  const files = new Set(clauses.flatMap((c) => c.tests.map((t) => t.file)))
  expect(run("--list-tests").stdout.trim().split(/\r?\n/)).toEqual([...files])
  const keys = new Set(clauses.map((c) => c.standard + "/" + c.clause))
  expect(keys.size).toBe(summary.clauses)
  for (const [key, count] of Object.entries(summary)) {
    expect(Object.values(byStandard).reduce((sum, group) => sum + group[key], 0)).toBe(count)
  }
})

it("requires a unique pass for every mapped title in the right file", () => {
  const { clauses, summary } = evidence()
  const suites = new Map()
  for (const { file, title } of clauses.flatMap((c) => c.tests)) {
    if (!suites.has(file)) suites.set(file, { name: resolve(file), assertionResults: [] })
    suites.get(file).assertionResults.push({ title, status: "passed" })
  }
  const report = { success: true, testResults: [...suites.values()] }
  const passed = evidence(report)
  expect(passed.status).toBe(0)
  expect(passed.summary.passedClauses).toBe(summary.clauses)
  expect(passed.summary.passed).toBe(summary.mappings)

  const pair = clauses.find((c) => c.tests.length > 1)
  const assertions = suites.get(pair.tests[0].file).assertionResults
  const test = assertions.find((a) => a.title === pair.tests[0].title)
  test.status = "failed"
  expect(evidence(report)).toMatchObject({
    status: 1,
    summary: { failed: 1, failedClauses: 1, passedClauses: summary.clauses - 1 },
  })
  test.status = "pending"
  expect(evidence(report)).toMatchObject({ status: 1, summary: { unverifiedClauses: 1 } })
  test.status = "passed"
  assertions.push(test)
  expect(evidence(report)).toMatchObject({ status: 1, summary: { unverified: 1 } })
  assertions.pop()
  assertions.splice(assertions.indexOf(test), 1)
  report.testResults.push({ name: resolve("other.test.ts"), assertionResults: [test] })
  expect(evidence(report)).toMatchObject({ status: 1, summary: { unverified: 1 } })
})
