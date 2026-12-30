import type { XmlElement } from "../../xml/parser"
import { findChild } from "./util"

export function resolveTxPrDefRPr(host: XmlElement): XmlElement | undefined {
  const txPr = findChild(host, "txPr")
  if (!txPr) return undefined
  return resolveParagraphDefRPr(txPr)
}

export function resolveTitleDefRPr(host: XmlElement): XmlElement | undefined {
  const title = findChild(host, "title")
  if (!title) return undefined
  const tx = findChild(title, "tx")
  if (!tx) return undefined
  const rich = findChild(tx, "rich")
  if (!rich) return undefined
  return resolveParagraphDefRPr(rich)
}

export function resolveParagraphDefRPr(body: XmlElement): XmlElement | undefined {
  const p = findChild(body, "p")
  if (!p) return undefined
  const pPr = findChild(p, "pPr")
  if (!pPr) return undefined
  return findChild(pPr, "defRPr")
}

export const TXPR_ROT_PER_DEGREE = 60000
export const ROTATION_MIN_DEG = -90
export const ROTATION_MAX_DEG = 90

export const FONT_SZ_PER_POINT = 100
export const FONT_SIZE_MIN_PT = 1
export const FONT_SIZE_MAX_PT = 400

export function parseFontSizeFromDefRPr(defRPr: XmlElement | undefined): number | undefined {
  const raw = defRPr?.attrs.sz
  return raw === undefined
    ? undefined
    : normalizeTitleFontSize(Number.parseInt(raw, 10) / FONT_SZ_PER_POINT)
}

export function normalizeTitleFontSize(value: number | undefined): number | undefined {
  if (typeof value !== "number") return undefined
  const points = Math.round(value * 2) / 2
  return points >= FONT_SIZE_MIN_PT && points <= FONT_SIZE_MAX_PT ? points : undefined
}

export function makeFontSizeNormalizer(
  minPt: number,
  maxPt: number,
): (value: number | undefined) => number | undefined {
  return (value) => {
    if (typeof value !== "number" || !Number.isFinite(value)) return undefined
    const halfSteps = Math.round(value * 2)
    const snapped = halfSteps / 2
    if (snapped < minPt) return minPt
    if (snapped > maxPt) return maxPt
    return snapped
  }
}

export const normalizeFontSizePt: (value: number | undefined) => number | undefined =
  makeFontSizeNormalizer(FONT_SIZE_MIN_PT, FONT_SIZE_MAX_PT)

export function parseFontFamilyFromDefRPr(defRPr: XmlElement | undefined): string | undefined {
  return defRPr && normalizeFontFamily(findChild(defRPr, "latin")?.attrs.typeface)
}

export function normalizeFontFamily(value: string | undefined): string | undefined {
  if (typeof value !== "string") return undefined
  const trimmed = value.trim()
  if (trimmed.length === 0) return undefined
  return trimmed
}

export function normalizeBoolFlag(value: boolean | undefined): boolean | undefined {
  if (value === true) return true
  if (value === false) return false
  return undefined
}

export function readUnderlineToken(raw: string | undefined): boolean | undefined {
  if (raw === undefined) return undefined
  if (raw === "sng") return true
  if (raw === "none") return false
  return undefined
}

export function readStrikeToken(raw: string | undefined): boolean | undefined {
  if (raw === undefined) return undefined
  if (raw === "sngStrike") return true
  if (raw === "noStrike") return false
  return undefined
}
