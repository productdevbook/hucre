// ── Limits as the ZIP readers apply them ─────────────────────────────
// The buffered, local-header and random-access readers each take the
// same caller options and the same sizes from the archive. These are the
// one reading of them, so a ceiling cannot be spelled one way in one
// reader and drift in another.

import { ParseError, ZipError } from "../errors"

/**
 * `value` when it is a positive finite number, else `fallback`.
 *
 * A caller passing 0, a negative number, `NaN` or `Infinity` has not
 * asked for "no limit"; the documented default applies instead, as it
 * does in `bufferReadableStream`.
 */
export function positiveOr(value: number | undefined, fallback: number): number {
  return typeof value === "number" && Number.isFinite(value) && value > 0 ? value : fallback
}

/**
 * What one entry may decompress to: its declared size when the archive
 * states one, the absolute ceiling otherwise, and never more than that
 * ceiling. Zero is "not declared", which is what a data descriptor
 * leaves in the header, not "empty".
 */
export function decompressionCap(declaredSize: number, max: number): number {
  return declaredSize > 0 ? Math.min(declaredSize, max) : max
}

/**
 * The error for a STORE entry larger than `maxDecompressedBytes`. A stored
 * body is its own output, so the ceiling applies to it as it is, and
 * every reader refuses it before reading it.
 */
export function storedOverCeiling(max: number): ZipError {
  return new ZipError(`Decompressed size exceeds limit of ${max} bytes (possible zip bomb)`)
}

/**
 * The error for input over `maxInputBytes`. `input` names what was too
 * large; the stream readers say "Input stream", which is what
 * `bufferReadableStream` says too.
 */
export function inputTooLarge(cap: number, input: string = "Input stream"): ParseError {
  return new ParseError(
    `${input} exceeds the maximum of ${cap} bytes. ` +
      "Raise `maxInputBytes` if the file really is this large.",
  )
}
