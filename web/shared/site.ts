export type Wall = "home" | "size" | "keeps" | "play"

export const pages: { path: string; name: string; wall: Wall; color: string }[] = [
  { path: "/", name: "Home", wall: "home", color: "#04704e" },
  { path: "/size", name: "Size", wall: "size", color: "#1f4bb8" },
  { path: "/what-survives", name: "What survives", wall: "keeps", color: "#86264f" },
  { path: "/playground", name: "Playground", wall: "play", color: "#5b3fa8" },
]

const repository = "https://github.com/productdevbook/hucre"

export const links = {
  repository,
  docs: `${repository}#readme`,
  migration: `${repository}/blob/main/MIGRATION.md`,
  issues: `${repository}/issues`,
  npm: "https://npmjs.com/package/hucre",
  sponsor: "https://github.com/sponsors/productdevbook",
  hamur: "https://hamur.dev",
  neon: "https://neon.com",
  namespace:
    "https://namespace.so/github-actions/?utm_source=oss&utm_campaign=productdevbook_hucre",
}

export const install = "npm install hucre"
