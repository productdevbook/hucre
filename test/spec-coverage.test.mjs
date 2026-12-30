import { ZipWriter } from "../src/zip/writer"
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
  expect(new Set(run("--list-tests").stdout.trim().split(/\r?\n/))).toEqual(files)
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
    const tests = suites.get(file).assertionResults
    if (!tests.some((t) => t.title === title)) tests.push({ title, status: "passed" })
  }
  const report = { success: true, testResults: [...suites.values()] }
  const passed = evidence(report)
  expect(passed.status).toBe(0)
  expect(passed.summary.passedClauses).toBe(summary.clauses)
  expect(passed.summary.passed).toBe(summary.mappings)

  const pair = clauses.find((c) => c.clause === "18.4.9")
  expect(new Set(pair.tests.map((t) => t.file)).size).toBe(2)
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

it("retains Markdown and inventories named schema items independently of tests", async () => {
  const xsd = join(dir, "sml.xsd")
  const rng = join(dir, "odf.rng")
  const output = join(dir, "inventory.json")
  const markdown = join(dir, "report.md")
  writeFileSync(
    xsd,
    `<xsd:schema>
    <xsd:complexType name="CT_A">
      <xsd:element name="row"/><xsd:element name="unused"/>
      <xsd:attribute name="weak"/><xsd:attribute name="unknown"/>
    </xsd:complexType>
    <xsd:complexType name="CT_B"><xsd:element name="row"/></xsd:complexType>
  </xsd:schema>`,
  )
  writeFileSync(
    rng,
    `<grammar>
    <element name="table:table-cell"/><element name="table:table-cell"/>
    <attribute name="office:value-type"/><attribute name="table:value-type"/>
    <element name="text:p"/><element name="number:date-style"/>
  </grammar>`,
  )
  writeFileSync(
    join(dir, "sample.ts"),
    'const names = ["row", "table-cell", "number:date-style", "<tag weak=1>"]',
  )
  async function fixture(file, xml) {
    const zip = new ZipWriter()
    zip.add("content.xml", new TextEncoder().encode(xml))
    writeFileSync(join(dir, file), await zip.build())
  }
  await fixture("a.xlsx", '<row weak="0" unknown="1"/>')
  await fixture("b.ods", '<table:table-cell office:value-type="string"/>')
  const args = ["--sml", xsd, "--odf", rng, "--src", dir, "--fixtures", dir, "--out", markdown]
  expect(run(...args).status).toBe(0)
  const original = readFileSync(markdown, "utf8")
  expect(run(...args, "--inventory", output).status).toBe(0)
  expect(readFileSync(markdown, "utf8")).toBe(original)
  const { schemas, scope } = JSON.parse(readFileSync(output, "utf8"))
  expect(scope).toContain("Vocabulary only")
  expect(schemas.sml.summary).toEqual({
    schemaItems: 5,
    sourceMentions: 3,
    sourceExact: 2,
    fixtureHits: 4,
    sourceAndFixture: 3,
    absentFromSource: 2,
    absentFromFixtures: 1,
    absentFromBoth: 1,
    fixtureOnly: 1,
  })
  expect(schemas.sml.items).toContainEqual({
    type: "CT_A",
    kind: "attribute",
    name: "weak",
    source: "word",
    fixture: true,
  })
  expect(schemas.odf.summary).toEqual({
    schemaItems: 4,
    sourceMentions: 2,
    sourceExact: 2,
    fixtureHits: 2,
    sourceAndFixture: 1,
    absentFromSource: 2,
    absentFromFixtures: 2,
    absentFromBoth: 1,
    fixtureOnly: 1,
  })
  expect(schemas.odf.items.filter((i) => i.source === "absent" && i.fixture)).toEqual([
    { name: "office:value-type", kind: "attribute", source: "absent", fixture: true },
  ])
})

it("rejects empty vocabulary and prevents overwriting the Markdown report", () => {
  const xsd = join(dir, "empty.xsd")
  const output = join(dir, "inventory.json")
  writeFileSync(xsd, "<schema/>")
  const args = ["--sml", xsd, "--src", dir, "--fixtures", dir, "--inventory", output]
  expect(run(...args, "--out", output).stderr).toContain("distinct")
  expect(run(...args, "--out", join(dir, "report.md")).stderr).toContain("No recognized vocabulary")
})

it("traces missing names to actual XML owners and ignores text and foreign vocabularies", async () => {
  const xsd = join(dir, "sml.xsd")
  const rng = join(dir, "odf.rng")
  const inventory = join(dir, "inventory.json")
  writeFileSync(
    xsd,
    '<xsd:complexType name="CT_Worksheet"><xsd:attribute name="keep"/><xsd:attribute name="fake"/><xsd:element name="future"/></xsd:complexType>',
  )
  writeFileSync(rng, '<element name="table:table-row"/><attribute name="table:demo"/>')
  for (const [file, xml] of [
    [
      "book.xlsx",
      `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" keep = "1" xmlns:f="urn:other"><!-- <future fake="1"/> --><f:future fake="1"/><t><![CDATA[<future/>]]></t></worksheet>`,
    ],
    [
      "book.ods",
      `<t:table-row xmlns:t="urn:oasis:names:tc:opendocument:xmlns:table:1.0" t:demo="1"/>`,
    ],
  ]) {
    const zip = new ZipWriter()
    zip.add("content.xml", new TextEncoder().encode(xml))
    writeFileSync(join(dir, file), await zip.build())
  }
  expect(
    run(
      "--sml",
      xsd,
      "--odf",
      rng,
      "--src",
      dir,
      "--fixtures",
      dir,
      "--inventory",
      inventory,
      "--out",
      join(dir, "report.md"),
    ).status,
  ).toBe(0)
  const { schemas } = JSON.parse(readFileSync(inventory, "utf8"))
  expect(schemas.sml.summary.fixtureHits).toBe(1)
  expect(schemas.odf.summary.fixtureHits).toBe(2)
  expect(schemas.sml.examples["attribute:keep"]).toEqual([
    { file: "book.xlsx", part: "content.xml", owner: "worksheet" },
  ])
  expect(schemas.odf.examples["attribute:table:demo"][0].owner).toBe("table:table-row")
})
