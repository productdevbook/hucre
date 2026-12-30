// The picture formats a sheet can hold, shared by the XLSX and ODS packages.

import type { SheetImage } from "./_types"

export const IMAGE_MIME: Record<SheetImage["type"], string> = {
  png: "image/png",
  jpeg: "image/jpeg",
  gif: "image/gif",
  svg: "image/svg+xml",
  webp: "image/webp",
}

const EXTENSIONS: Record<string, SheetImage["type"]> = {
  png: "png",
  jpg: "jpeg",
  jpeg: "jpeg",
  gif: "gif",
  svg: "svg",
  webp: "webp",
}

/** The format a media part's extension names, if it is one. */
export function imageTypeOfPath(path: string): SheetImage["type"] | undefined {
  const ext = path.slice(path.lastIndexOf(".") + 1).toLowerCase()
  return Object.hasOwn(EXTENSIONS, ext) ? EXTENSIONS[ext] : undefined
}
