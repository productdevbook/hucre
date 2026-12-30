const encoder = /* @__PURE__ */ new TextEncoder()

const CHUNK_THRESHOLD = 64 * 1024

/** Accumulate XML text and hand it back as ~64 KB encoded chunks. */
export class XmlChunker {
  private pending: string[] = []
  private size = 0

  /** Buffer `xml`, returning an encoded chunk once the threshold is crossed. */
  push(xml: string): Uint8Array | undefined {
    if (xml.length === 0) return undefined
    this.pending.push(xml)
    this.size += xml.length
    if (this.size < CHUNK_THRESHOLD) return undefined
    return this.flush()
  }

  /** Release whatever is still buffered as text, for a caller that places it later. */
  take(): string {
    const text = this.pending.join("")
    this.pending = []
    this.size = 0
    return text
  }

  /** Encode and release whatever is still buffered. */
  flush(): Uint8Array | undefined {
    if (this.size === 0) return undefined
    const text = this.pending.join("")
    this.pending = []
    this.size = 0
    return encoder.encode(text)
  }
}
