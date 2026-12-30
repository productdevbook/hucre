// Sheet protection. The element of allowed actions is Calc's own.

import type { Sheet, SheetProtection } from "../_types"
import { hashSheetPassword } from "../xlsx/password"
import { xmlSelfClose } from "../xml/writer"
import type { XmlElement } from "../xml/parser"

const LEGACY = "http://docs.oasis-open.org/office/ns/table/legacy-hash-excel"
const SHA1 = "http://www.w3.org/2000/09/xmldsig#sha1"

const ALGORITHMS: Record<string, string> = {
  "SHA-1": SHA1,
  "SHA-256": "http://www.w3.org/2000/09/xmldsig#sha256",
  "SHA-512": "http://www.w3.org/2001/04/xmlenc#sha512",
}
/** Calc's own form: the SHA-1 of the legacy hash. */
const DOUBLE = "SHA-1(legacy-hash-excel)"

const ACTIONS = [
  ["selectLockedCells", "select-protected-cells", true],
  ["selectUnlockedCells", "select-unprotected-cells", true],
  ["insertColumns", "insert-columns", false],
  ["insertRows", "insert-rows", false],
  ["deleteColumns", "delete-columns", false],
  ["deleteRows", "delete-rows", false],
] as const

// ── Excel → ODF ─────────────────────────────────────────────────────

/**
 * The `table:table` attributes of a protected sheet. A salted Excel digest
 * cannot be converted; it is kept as a key no password satisfies, so that
 * the sheet never opens to less than it did.
 */
export function protectionAttributes(
  protection: SheetProtection | undefined,
): Record<string, string> {
  if (!protection || protection.sheet === false) return {}
  const attrs: Record<string, string> = { "table:protected": "true" }
  const { password, digest } = protection
  const salted = password ? undefined : digest?.hashValue
  const legacy = password ? hashSheetPassword(password) : digest?.hash
  if (salted) {
    const name = digest!.algorithmName ?? ""
    attrs["table:protection-key"] = salted
    attrs["table:protection-key-digest-algorithm"] =
      name === DOUBLE ? LEGACY : (ALGORITHMS[name] ?? `urn:ecma-376:${name}`)
    if (name === DOUBLE) attrs["loext:protection-key-digest-algorithm-2"] = SHA1
  } else if (legacy) {
    const value = parseInt(legacy, 16)
    attrs["table:protection-key"] = btoa(String.fromCharCode(value >> 8, value & 255))
    attrs["table:protection-key-digest-algorithm"] = LEGACY
  }
  return attrs
}

export function protectionElement(protection: SheetProtection | undefined): string {
  if (!protection || protection.sheet === false) return ""
  const attrs: Record<string, string> = {}
  for (const [field, name, fallback] of ACTIONS) {
    if (protection[field] ?? fallback) attrs[`loext:${name}`] = "true"
  }
  return xmlSelfClose("loext:table-protection", attrs)
}

// ── ODF → Excel ─────────────────────────────────────────────────────

export function readProtection(table: XmlElement, sheet: Sheet): void {
  const attrs = table.attrs
  if (attrs["table:protected"] !== "true") return
  const protection: SheetProtection = { sheet: true }
  const key = attrs["table:protection-key"]
  if (key) {
    // SHA-1 is what ODF assumes when no algorithm is named.
    const uri = attrs["table:protection-key-digest-algorithm"] ?? SHA1
    const double = attrs["loext:protection-key-digest-algorithm-2"]
    if (uri === LEGACY && !double && key.length === 4) {
      const hash = [...atob(key)].map((c) => c.charCodeAt(0).toString(16).padStart(2, "0"))
      protection.digest = { hash: hash.join("").toUpperCase() }
    } else {
      const name =
        uri === LEGACY
          ? DOUBLE
          : (Object.keys(ALGORITHMS).find((n) => ALGORITHMS[n] === uri) ??
            uri.replace("urn:ecma-376:", ""))
      protection.digest = { algorithmName: name, hashValue: key }
    }
  }
  const allowed = table.children.find(
    (c): c is XmlElement => typeof c !== "string" && c.local === "table-protection",
  )
  if (allowed) {
    for (const [field, name, fallback] of ACTIONS) {
      const value = allowed.attrs[`loext:${name}`] === "true"
      // Only what differs from a sheet that states nothing.
      if (value !== fallback) protection[field] = value
    }
  }
  sheet.protection = protection
}
