export const LIMITS = {
  fileBytes: 64 * 1024 * 1024,
  entries: 4096,
  uncompressedBytes: 256 * 1024 * 1024,
  pages: 2000,
  fragments: 1_000_000,
} as const

export class DocumentError extends Error {
  constructor(message: string) {
    super(message)
    this.name = 'DocumentError'
  }
}

/** Refuse a file with a sentence the viewer shows as-is. */
export function refuse(message: string): never {
  throw new DocumentError(message)
}

export function overLimit(what: string, limit: number): never {
  refuse(`This document is over the ${what} limit of ${limit.toLocaleString('en-US')}.`)
}
