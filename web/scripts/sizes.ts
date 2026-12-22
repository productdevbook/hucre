import { fileURLToPath } from "node:url"
import { gzipSync } from "bun"
import { rolldown } from "rolldown"
import { imports } from "../shared/imports.ts"

const source = fileURLToPath(new URL("../../src/", import.meta.url))

async function measure(code: string): Promise<number> {
  const bundle = await rolldown({
    input: "entry",
    platform: "browser",
    tsconfig: false,
    logLevel: "silent",
    plugins: [
      {
        name: "entry",
        resolveId: (id) => (id === "entry" ? id : null),
        load: (id) => (id === "entry" ? code : null),
      },
    ],
  })
  const { output } = await bundle.generate({ format: "esm", minify: true })
  await bundle.close()
  return gzipSync(output[0].code, { level: 9 }).byteLength
}

const entry = (mask: number) =>
  imports
    .filter((_, i) => mask & (1 << i))
    .flatMap(({ from, names }) =>
      names.map((name) => `export { ${name} } from ${JSON.stringify(`${source}${from}.ts`)}`),
    )
    .join("\n")

const sizes: Record<string, number> = {}
for (let mask = 1; mask < 1 << imports.length; mask++) sizes[mask] = await measure(entry(mask))
sizes.all = await measure(`export * from ${JSON.stringify(`${source}index.ts`)}`)

await Bun.write(
  new URL("../shared/sizes.json", import.meta.url),
  `${JSON.stringify(sizes, null, 2)}\n`,
)
