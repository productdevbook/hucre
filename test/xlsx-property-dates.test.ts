import { expect, it } from "vitest"
import { InvalidArgumentError } from "../src/errors"
import { openXlsx, saveXlsx } from "../src/xlsx/roundtrip"
import { writeXlsx } from "../src/xlsx/writer"

const sheets = [{ name: "Data", rows: [[1]] }]

async function expectInvalidDate(output: Promise<Uint8Array>, field: string) {
  await expect(output).rejects.toBeInstanceOf(InvalidArgumentError)
  await expect(output).rejects.toThrow(`properties.${field}`)
}

it.each(["created", "modified"] as const)(
  "reports an invalid properties.%s date on both initial write and save",
  async (field) => {
    const properties = { [field]: new Date(NaN) }
    await expectInvalidDate(writeXlsx({ sheets, properties }), field)
    const workbook = await openXlsx(await writeXlsx({ sheets }))
    workbook.properties = properties
    await expectInvalidDate(saveXlsx(workbook), field)
  },
)

it("identifies which custom property has an invalid date", async () => {
  const properties = { custom: { Note: "ok", Deadline: new Date(NaN) } }
  await expectInvalidDate(writeXlsx({ sheets, properties }), "custom.Deadline")
})

it("keeps fractional seconds in document timestamps and custom dates", async () => {
  const created = new Date("2025-01-02T03:04:05.001Z")
  const modified = new Date("2025-01-02T03:04:05.999Z")
  const properties = { created, modified, custom: { Deadline: created } }
  const book = await openXlsx(await writeXlsx({ sheets, properties }))
  expect(book.properties).toMatchObject(properties)
  expect((await openXlsx(await saveXlsx(book))).properties).toMatchObject(properties)
})
