// ── Chart Text ─────────────────────────────────────────────────────
// Generic helpers for typography — font size, font family, bold,
// italic, underline, strikethrough, color, rotation — that every
// chart-frame text host (chart-title, axis-title, axis tick labels,
// legend, data-labels, data-table) shares.
//
// Excel and OOXML store typography in two equivalent forms:
//
//   - The chart-title and axis-title hosts wrap the text in
//     `<c:tx><c:rich><a:p><a:pPr><a:defRPr ...>` (CT_Title /
//     CT_TextBody, ECMA-376 Part 1, §21.2.2.210 / §20.1.2.2.34) — the
//     "rich-text body".
//   - The legend, axis tick labels, data-labels and data-table hosts
//     wrap typography in `<c:txPr><a:p><a:pPr><a:defRPr ...>` (the
//     "text-properties body").
//
// The two paths differ only in their outermost wrapper (`<c:tx><c:rich>`
// vs `<c:txPr>`). Once you reach `<a:p><a:pPr><a:defRPr>` the schema
// is identical — same `sz` / `b` / `i` / `u` / `strike` / `<a:solidFill>`
// / `<a:latin>` children. The helpers in this module take the *outermost*
// host element and the kind ("rich" or "txPr") and walk the canonical
// chain, surfacing the parsed value or `undefined` for the standard
// accept-or-drop grammar.
//
// JSDoc preserved verbatim from the per-host parsers when each parser
// was lifted out — the per-host commentary stays attached to its
// caller in chart-reader / chart-writer / chart-clone since the
// host-specific schema notes (where the host sits inside `<c:chart>`,
// what siblings can leak in, what JSDoc points back through `@link`)
// remain meaningful at the call site.

import type { XmlElement } from "../../xml/parser"
import type { ChartColor } from "../../_types"
import { normalizeRgbHex, parseSchemeClr } from "./shape"
import { findChild, parseBoolAttr } from "./util"

// ── The walk ──────────────────────────────────────────────────────
//
// Both hosts end at the same `<a:defRPr>`; they differ only in how you
// get there. Written out at each call site, that walk appeared 43 times
// across five files — axis.ts alone had 14 — so reading one axis
// re-walked the same subtree once per attribute, and adding a property
// meant another copy of it. See #466.

/**
 * `host` → `<c:txPr>` → `<a:p>` → `<a:pPr>` → `<a:defRPr>`.
 *
 * The text-properties body: what the legend, axis tick labels,
 * data-labels and data-table hosts use. Scoped to the host's *own*
 * `<c:txPr>`, so a `<a:defRPr>` inside a sibling `<c:title><c:tx>
 * <c:rich>` cannot leak in — which is why this is a walk and not a
 * recursive search.
 *
 * Returns `undefined` at the first missing link, so a malformed chain
 * surfaces as absence rather than a fabricated value.
 */
export function resolveTxPrDefRPr(host: XmlElement): XmlElement | undefined {
  const txPr = findChild(host, "txPr")
  if (!txPr) return undefined
  return resolveParagraphDefRPr(txPr)
}

/**
 * `host` → `<c:title>` → `<c:tx>` → `<c:rich>` → `<a:p>` → `<a:pPr>` →
 * `<a:defRPr>`.
 *
 * The rich-text body: what the chart title and axis titles use. Takes
 * the element that *owns* the title — `<c:chart>` for the chart title,
 * the axis element for an axis title — because that is where both
 * callers start.
 */
export function resolveTitleDefRPr(host: XmlElement): XmlElement | undefined {
  const title = findChild(host, "title")
  if (!title) return undefined
  const tx = findChild(title, "tx")
  if (!tx) return undefined
  const rich = findChild(tx, "rich")
  if (!rich) return undefined
  return resolveParagraphDefRPr(rich)
}

/** The shared tail: `<a:p>` → `<a:pPr>` → `<a:defRPr>`. */
function resolveParagraphDefRPr(body: XmlElement): XmlElement | undefined {
  const p = findChild(body, "p")
  if (!p) return undefined
  const pPr = findChild(p, "pPr")
  if (!pPr) return undefined
  return findChild(pPr, "defRPr")
}

// ── Rotation constants ────────────────────────────────────────────

/**
 * Conversion factor between OOXML's `rot` attribute (60000ths of a
 * degree, the integer Excel writes inside `<a:bodyPr rot="N"/>`) and
 * whole degrees. Excel's UI exposes the -90..90 degree band — the
 * reader clamps anything outside that band so a corrupt template
 * cannot surface a value the writer would never emit.
 */
export const TXPR_ROT_PER_DEGREE = 60000
/** Lower bound of the rotation band Excel's UI exposes. */
export const ROTATION_MIN_DEG = -90
/** Upper bound of the rotation band Excel's UI exposes. */
export const ROTATION_MAX_DEG = 90

// ── Font size constants ───────────────────────────────────────────

/**
 * Conversion factor between OOXML's `sz` attribute (100ths of a point,
 * the integer Excel writes inside `<a:defRPr sz="N"/>` /
 * `<a:rPr sz="N"/>`) and whole / half points. The OOXML
 * `ST_TextFontSize` schema restricts `sz` to the inclusive
 * `100..400000` band — the writer's clamp uses the same range
 * converted to points (`1..400`), so any out-of-range value collapses
 * to `undefined` rather than surface a token Excel would never emit.
 */
export const FONT_SZ_PER_POINT = 100
/** Lower bound of the font-size band Excel's UI exposes. */
export const FONT_SIZE_MIN_PT = 1
/** Upper bound of the font-size band Excel's UI exposes. */
export const FONT_SIZE_MAX_PT = 400

// ── Font size normalize / parse / clamp ───────────────────────────

/**
 * Parse the `sz` attribute on a `<a:defRPr>` (or `<a:rPr>`) element
 * and convert from OOXML's 100ths-of-a-point to half-point precision.
 *
 * Returns the value in whole / half points (range `FONT_SIZE_MIN_PT..
 * FONT_SIZE_MAX_PT`). Returns `undefined` when the attribute is
 * missing, when the value cannot be parsed as a finite integer, or
 * when the computed point value falls outside the supported band.
 *
 * Mirrors the writer's `clampFontSizePt` — a parsed-then-written value
 * does not drift across round-trips because the writer snaps to the
 * same half-point grid Excel's UI exposes.
 */
export function parseFontSizeFromDefRPr(defRPr: XmlElement | undefined): number | undefined {
  if (!defRPr) return undefined
  const raw = defRPr.attrs.sz
  if (typeof raw !== "string") return undefined
  const trimmed = raw.trim()
  if (trimmed.length === 0) return undefined
  const parsed = Number.parseInt(trimmed, 10)
  if (!Number.isFinite(parsed)) return undefined
  // Convert from 100ths of a point to points, rounding to the nearest
  // 0.5pt to match the granularity Excel's UI exposes.
  const halfSteps = Math.round((parsed / FONT_SZ_PER_POINT) * 2)
  const points = halfSteps / 2
  if (points < FONT_SIZE_MIN_PT || points > FONT_SIZE_MAX_PT) return undefined
  return points
}

/**
 * Build a font-size normalizer that snaps an input value to the
 * 0.5 pt grid Excel's UI exposes and clamps to the supplied min / max
 * band. Non-finite / non-numeric tokens collapse to `undefined` so
 * the writer skips the `sz` attribute entirely.
 *
 * Used by both the per-host writer normalizers (`normalizeTitleFontSize`,
 * `normalizeLegendFontSize`, `normalizeAxisLabelFontSize`, ...) and the
 * cloner's resolvers — every typography slot shares one snap / clamp
 * grammar.
 */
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

/** Normalize a font-size value against the standard `1..400` pt band. */
export const normalizeFontSizePt: (value: number | undefined) => number | undefined =
  makeFontSizeNormalizer(FONT_SIZE_MIN_PT, FONT_SIZE_MAX_PT)

// ── Font family ───────────────────────────────────────────────────

/**
 * Pull `<a:latin typeface=".."/>` off a `<a:defRPr>` element and return
 * the typeface name as a trimmed string. Returns `undefined` when the
 * `<a:latin>` child is absent, when the `typeface` attribute is missing,
 * or when it is empty / whitespace-only — so a chart that pinned an
 * empty typeface drops the field rather than carry a value the writer
 * would silently elide back to absence.
 */
export function parseFontFamilyFromDefRPr(defRPr: XmlElement | undefined): string | undefined {
  if (!defRPr) return undefined
  const latin = findChild(defRPr, "latin")
  if (!latin) return undefined
  const typeface = latin.attrs.typeface
  if (typeof typeface !== "string") return undefined
  const trimmed = typeface.trim()
  if (trimmed.length === 0) return undefined
  return trimmed
}

/**
 * Normalize a font-family value for the writer's `<a:latin typeface="">`
 * slot. Returns the trimmed string, or `undefined` for non-string
 * tokens and empty / whitespace-only values so the writer skips the
 * `<a:latin>` element entirely.
 */
export function normalizeFontFamily(value: string | undefined): string | undefined {
  if (typeof value !== "string") return undefined
  const trimmed = value.trim()
  if (trimmed.length === 0) return undefined
  return trimmed
}

// ── Bold / italic ─────────────────────────────────────────────────

/**
 * Normalize a literal boolean for a writer's flag attribute. Returns
 * the input when it is exactly `true` or `false`, or `undefined` for
 * any other token (including `null`-shaped escapes from an untyped
 * caller).
 */
export function normalizeBoolFlag(value: boolean | undefined): boolean | undefined {
  if (value === true) return true
  if (value === false) return false
  return undefined
}

// ── Underline / strike helpers ────────────────────────────────────
//
// The OOXML `u` (underline) attribute on `<a:defRPr>` accepts a wide
// vocabulary (`"none"`, `"sng"`, `"dbl"`, `"words"`, etc.) but Excel's
// UI only authors `"sng"` (single underline) and the OOXML default
// `"none"` collapses to absence on the wire. Same story for `strike`:
// `"sngStrike"` is the only value Excel authors; `"noStrike"` (the
// OOXML default) and `"dblStrike"` (non-UI) both collapse to absence.

/**
 * Map the OOXML `u` attribute value to the boolean Excel's UI exposes.
 * Returns `true` for `"sng"`, `false` for `"none"`, and `undefined` for
 * every other token — including `"dbl"`, `"words"`, `"heavy"`,
 * `"dotted"`, etc. — so absence and the OOXML default round-trip
 * identically through `cloneChart`.
 */
export function readUnderlineToken(raw: string | undefined): boolean | undefined {
  if (raw === undefined) return undefined
  if (raw === "sng") return true
  if (raw === "none") return false
  return undefined
}

/**
 * Map the OOXML `strike` attribute value to the boolean Excel's UI
 * exposes. Returns `true` for `"sngStrike"`, `false` for `"noStrike"`,
 * and `undefined` for every other token — including the non-UI
 * `"dblStrike"` — so absence and the OOXML default round-trip
 * identically through `cloneChart`.
 */
export function readStrikeToken(raw: string | undefined): boolean | undefined {
  if (raw === undefined) return undefined
  if (raw === "sngStrike") return true
  if (raw === "noStrike") return false
  return undefined
}

export function parseSingleStrike(defRPr: XmlElement | undefined): true | undefined {
  if (!defRPr) return undefined
  const raw = defRPr.attrs.strike
  if (raw === "sngStrike") return true
  return undefined
}

export function parseFontColorFromDefRPr(defRPr: XmlElement | undefined): ChartColor | undefined {
  if (!defRPr) return undefined
  const solidFill = findChild(defRPr, "solidFill")
  if (!solidFill) return undefined
  const srgbClr = findChild(solidFill, "srgbClr")
  if (srgbClr) return normalizeRgbHex(srgbClr.attrs.val)
  const schemeClr = findChild(solidFill, "schemeClr")
  if (schemeClr) return parseSchemeClr(schemeClr)
  return undefined
}

export function parseTextBold(defRPr: XmlElement | undefined): true | undefined {
  if (!defRPr) return undefined
  const parsed = parseBoolAttr(defRPr.attrs.b)
  if (parsed === true) return true
  return undefined
}

export function parseTextItalic(defRPr: XmlElement | undefined): true | undefined {
  if (!defRPr) return undefined
  const parsed = parseBoolAttr(defRPr.attrs.i)
  if (parsed === true) return true
  return undefined
}

export function parseSingleUnderline(defRPr: XmlElement | undefined): true | undefined {
  if (!defRPr) return undefined
  const raw = defRPr.attrs.u
  if (raw === "sng") return true
  return undefined
}

export function parseStrictBold(defRPr: XmlElement | undefined): true | undefined {
  if (!defRPr) return undefined
  const raw = defRPr.attrs.b
  if (raw === "1" || raw === "true") return true
  return undefined
}

export function parseStrictItalic(defRPr: XmlElement | undefined): true | undefined {
  if (!defRPr) return undefined
  const raw = defRPr.attrs.i
  if (raw === "1" || raw === "true") return true
  return undefined
}
