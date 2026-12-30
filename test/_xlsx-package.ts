import { parseSax, parseXml } from "../src/xml/parser"
import { ZipReader } from "../src/zip/reader"

export async function validatePackage(bytes: Uint8Array): Promise<ZipReader> {
  const zip = new ZipReader(bytes)
  const paths = new Set(zip.entries())
  if (paths.size !== zip.entries().length) throw new Error("duplicate ZIP path")
  const decoder = new TextDecoder()
  const xml = async (path: string) => decoder.decode(await zip.extract(path))
  const manifest = "[Content_Types].xml"
  const defaults = new Set<string>()
  const overrides = new Set<string>()
  const errors: string[] = []
  for (const tag of parseXml(await xml(manifest)).children) {
    if (typeof tag === "string") continue
    const { PartName, Extension, ContentType } = tag.attrs
    if (!ContentType) errors.push("empty content type")
    if (tag.local === "Default") defaults.add(Extension.toLowerCase())
    else {
      const path = PartName.slice(1)
      if (!paths.has(path)) errors.push("stale override " + path)
      if (overrides.has(path)) errors.push("duplicate override " + path)
      overrides.add(path)
    }
  }

  const edges = new Map<string, string[]>()
  const ids = new Map<string, Set<string>>()
  for (const path of paths) {
    if (path === manifest) continue
    if (!overrides.has(path) && !defaults.has(path.split(".").pop()!.toLowerCase()))
      errors.push("missing content type " + path)
    if (!path.endsWith(".rels")) continue
    const owner = path.replace(/(^|\/)_rels\/([^/]*)\.rels$/, "$1$2")
    const links: string[] = [path]
    edges.set(owner, links)
    const seen = new Set<string>()
    ids.set(owner, seen)
    for (const tag of parseXml(await xml(path)).children) {
      if (typeof tag === "string") continue
      const { Id, Type, Target, TargetMode } = tag.attrs
      if (!Id || !Type || !Target) errors.push("invalid relationship " + path)
      if (seen.has(Id)) errors.push(path + " duplicate " + Id)
      seen.add(Id)
      if (TargetMode === "External") continue
      const target = new URL(Target, "https://package/" + owner).pathname.slice(1)
      if (!paths.has(target)) errors.push(path + " missing target " + target)
      links.push(target)
    }
  }

  const reached = new Set([""])
  for (const owner of reached) {
    for (const path of edges.get(owner) ?? []) reached.add(path)
  }
  for (const path of paths) {
    if (path === manifest) continue
    if (!reached.has(path)) errors.push("unreachable " + path)
    if (!path.endsWith(".xml")) continue
    parseSax(await xml(path), {
      onOpenTag(_, attrs) {
        for (const key of ["r:id", "r:embed", "r:link"]) {
          if (attrs[key] && !ids.get(path)?.has(attrs[key]))
            errors.push(path + " unresolved " + attrs[key])
        }
      },
    })
  }
  if (errors.length) throw new Error(errors.join("\n"))
  return zip
}
