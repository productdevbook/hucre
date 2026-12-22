import { mkdir, rm } from "node:fs/promises"
import { join } from "node:path"

interface Node {
  login: string
  name: string | null
  url: string
  websiteUrl: string | null
  avatarUrl: string
}

const list = join(import.meta.dir, "../shared/sponsors.json")
const folder = join(import.meta.dir, "../public/sponsors")
const pixels = 112
const shortNames: Record<string, string> = { smtplabs: "SMTP Labs", planmanager: "PLANFRED" }

const fields = "login name url websiteUrl avatarUrl(size: 224)"
const query = `{ user(login: "productdevbook") { sponsors(first: 100) { nodes { ... on User { ${fields} } ... on Organization { ${fields} } } } } }`

const result: { data: { user: { sponsors: { nodes: Node[] } } } } =
  await Bun.$`gh api graphql -f query=${query}`.json()

const site = (url: string) => (/^https?:/.test(url) ? url : `https://${url}`)

await rm(folder, { recursive: true, force: true })
await mkdir(folder, { recursive: true })
const sponsors = await Promise.all(
  result.data.user.sponsors.nodes.map(async ({ login, name, url, websiteUrl, avatarUrl }) => {
    const response = await fetch(avatarUrl)
    if (!response.ok) throw new Error(`${response.status} ${avatarUrl}`)
    const picture = await new Bun.Image(await response.arrayBuffer())
      .resize(pixels, pixels, { fit: "fill" })
      .webp({ quality: 85 })
      .bytes()
    await Bun.write(join(folder, `${login}.webp`), picture)
    return {
      name: shortNames[login] ?? name ?? login,
      url: websiteUrl ? site(websiteUrl) : url,
      picture: `/sponsors/${login}.webp`,
    }
  }),
)
await Bun.write(list, `${JSON.stringify(sponsors, null, 2)}\n`)
console.log(`${sponsors.length} sponsors`)
