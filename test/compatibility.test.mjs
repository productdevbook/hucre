import { spawnSync } from "node:child_process"
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs"
import { tmpdir } from "node:os"
import { join } from "node:path"
import { it, expect } from "vitest"

function run({ excel = "skipped", omit, badPart = false, missingExample = false } = {}) {
  const dir = mkdtempSync(join(tmpdir(), "hucre-report-"))
  try {
    const jobs = Object.fromEntries(
      [
        "onlyoffice",
        "libreoffice",
        "gnumeric",
        "openxml",
        "xlsx_schema",
        "ods_schema",
        "excel",
      ].map((id) => [id, { result: id === "excel" ? excel : "success" }]),
    )
    const save = (file, data) => {
      if (file !== omit) writeFileSync(join(dir, file + ".json"), JSON.stringify(data))
    }
    save("clauses", {
      runSuccess: true,
      summary: { clauses: 1, passedClauses: 1, failedClauses: 0, unverifiedClauses: 0 },
      byStandard: {},
      scope: "selected",
    })
    for (const key of ["odf", "sml"])
      save(key, {
        schemas: {
          [key]: {
            summary: { schemaItems: 1, sourceMentions: 0, absentFromSource: 1, fixtureOnly: 1 },
            items: [{ name: "sample", kind: "attribute", fixture: true, source: "absent" }],
            examples: missingExample
              ? {}
              : { "attribute:sample": [{ file: "a.xlsx", part: "styles.xml", owner: "xf" }] },
          },
        },
      })
    save("xlsx-links", [{ label: "sample", internal: 3, external: 1, notes: 1 }])
    for (const format of ["ods", "xlsx"])
      save(format + "-parts", [
        { label: "sample", status: badPart ? "invalid" : "valid" },
        ...(format === "xlsx"
          ? [{ label: "sample", part: "xl/drawings/vmlDrawing1.vml", status: "skipped" }]
          : []),
      ])
    const result = spawnSync(process.execPath, ["scripts/compatibility.mjs", dir], {
      env: { ...process.env, CHECK_RESULTS: JSON.stringify(jobs) },
    })
    return {
      code: result.status,
      report: JSON.parse(readFileSync(join(dir, "compatibility.json"), "utf8")),
    }
  } finally {
    rmSync(dir, { recursive: true, force: true })
  }
}

it("keeps unavailable desktop checks separate from schema passes", () => {
  expect(run()).toMatchObject({
    code: 0,
    report: {
      allJobsPassed: false,
      inventories: { sml: { reviewNames: 1 } },
      fullConformance: null,
      visualReview: "unverified",
      parts: { xlsx: { valid: 1, skipped: 1, failed: 0 } },
    },
  })
  expect(run({ excel: "success" })).toMatchObject({
    code: 0,
    report: { allJobsPassed: true, fullConformance: null },
  })
})
it.each([
  { excel: "failure" },
  { badPart: true },
  { missingExample: true },
  { omit: "clauses" },
  { omit: "sml" },
  { omit: "ods-parts" },
  { omit: "xlsx-links" },
])("fails closed on %j", (options) => {
  expect(run(options)).toMatchObject({ code: 1, report: { allJobsPassed: false } })
})
