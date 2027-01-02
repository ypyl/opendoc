import { LIMITS, DocumentError, overLimit, refuse } from '../limits'

export type ZipEntry = {
  name: string
  method: number
  crc: number
  compressedSize: number
  size: number
  offset: number
}

export type Zip = {
  entries: Map<string, ZipEntry>
  read(name: string): Promise<Uint8Array>
}

const EOCD = 0x06054b50
const CENTRAL = 0x02014b50
const LOCAL = 0x04034b50
const EOCD_MIN = 22
const COMMENT_MAX = 65_535

function damaged(detail: string): never {
  refuse(`This file is not a readable .docx document: its zip archive is damaged (${detail}).`)
}

export function isZip(bytes: Uint8Array): boolean {
  return (
    bytes.length >= 4 &&
    bytes[0] === 0x50 &&
    bytes[1] === 0x4b &&
    bytes[2] === 0x03 &&
    bytes[3] === 0x04
  )
}

/**
 * A zip reader for one Word package. Reads the central directory up front and
 * one entry on demand. No zip64, no encryption, no multi-disk: those are
 * refused with a message.
 *
 * shortcut: no zip64 support, add it when a real document over 4 GB or with
 * more than 65,535 entries appears.
 */
export function readZip(bytes: Uint8Array): Zip {
  if (bytes.length > LIMITS.fileBytes) overLimit('file size', LIMITS.fileBytes)
  if (bytes.length < EOCD_MIN) damaged('too short')
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const eocd = findEndOfCentralDirectory(view)
  const disk = view.getUint16(eocd + 4, true)
  const count = view.getUint16(eocd + 10, true)
  const directorySize = view.getUint32(eocd + 12, true)
  const directoryOffset = view.getUint32(eocd + 16, true)

  if (disk !== 0) damaged('multi-disk archives are not supported')
  if (eocd >= 20 && view.getUint32(eocd - 20, true) === 0x07064b50) {
    refuse('This file is a zip64 package, which is not supported.')
  }
  if (count > LIMITS.entries) overLimit('file entry', LIMITS.entries)
  if (directoryOffset + directorySize > view.byteLength) damaged('directory points past the end')

  const entries = new Map<string, ZipEntry>()
  let uncompressed = 0
  let at = directoryOffset
  for (let i = 0; i < count; i += 1) {
    if (at + 46 > view.byteLength || view.getUint32(at, true) !== CENTRAL)
      damaged('central directory is malformed')
    const flags = view.getUint16(at + 8, true)
    const method = view.getUint16(at + 10, true)
    const crc = view.getUint32(at + 16, true)
    const compressedSize = view.getUint32(at + 20, true)
    const size = view.getUint32(at + 24, true)
    const nameLength = view.getUint16(at + 28, true)
    const extraLength = view.getUint16(at + 30, true)
    const commentLength = view.getUint16(at + 32, true)
    const offset = view.getUint32(at + 42, true)
    if (at + 46 + nameLength > view.byteLength) damaged('entry name runs past the end')
    const name = new TextDecoder().decode(bytes.subarray(at + 46, at + 46 + nameLength))
    if (flags & 0x0001) refuse('This file is an encrypted zip package, which is not supported.')
    if (compressedSize === 0xffffffff || size === 0xffffffff || offset === 0xffffffff) {
      refuse('This file is a zip64 package, which is not supported.')
    }
    entries.set(name, { name, method, crc, compressedSize, size, offset })
    uncompressed += size
    at += 46 + nameLength + extraLength + commentLength
  }
  if (uncompressed > LIMITS.uncompressedBytes)
    overLimit('uncompressed size', LIMITS.uncompressedBytes)

  return {
    entries,
    async read(name: string): Promise<Uint8Array> {
      const entry = entries.get(name)
      if (!entry)
        refuse(`This file is not a readable .docx document: it has no part named ${name}.`)
      return readEntry(bytes, view, entry)
    },
  }
}

async function readEntry(bytes: Uint8Array, view: DataView, entry: ZipEntry): Promise<Uint8Array> {
  const at = entry.offset
  if (at + 30 > view.byteLength || view.getUint32(at, true) !== LOCAL) {
    damaged(`part ${entry.name} has no local header`)
  }
  const nameLength = view.getUint16(at + 26, true)
  const extraLength = view.getUint16(at + 28, true)
  const start = at + 30 + nameLength + extraLength
  const end = start + entry.compressedSize
  if (end > bytes.byteLength) damaged(`part ${entry.name} runs past the end`)

  let output: Uint8Array
  if (entry.method === 0) {
    if (entry.compressedSize !== entry.size) damaged(`part ${entry.name} has inconsistent sizes`)
    output = bytes.subarray(start, end)
  } else if (entry.method === 8) {
    const raw = bytes.subarray(start, end)
    // Stop a lying declared size from inflating far past it: one byte over is
    // enough to know the entry is damaged.
    output = await inflateRaw(raw, Math.min(LIMITS.uncompressedBytes, entry.size + 1))
  } else {
    refuse(
      `This file is not a readable .docx document: part ${entry.name} uses zip compression method ${entry.method}.`,
    )
  }
  if (output.length !== entry.size) damaged(`part ${entry.name} has the wrong size`)
  if (crc32(output) !== entry.crc) damaged(`part ${entry.name} failed its checksum`)
  return output
}

/** Inflate one deflated entry, refusing output past the limit. */
export async function inflateRaw(raw: Uint8Array, limit: number): Promise<Uint8Array> {
  const decompressor = new DecompressionStream('deflate-raw') as unknown as TransformStream<
    Uint8Array,
    Uint8Array
  >
  let reader: ReadableStreamDefaultReader<Uint8Array>
  try {
    const input = new ReadableStream<Uint8Array>({
      start(controller) {
        if (raw.length > 0) controller.enqueue(raw)
        controller.close()
      },
    })
    reader = input.pipeThrough(decompressor).getReader()
  } catch {
    return damaged('deflate stream could not start')
  }
  const parts: Uint8Array[] = []
  let total = 0
  try {
    for (;;) {
      const { done, value } = await reader.read()
      if (done) break
      total += value.length
      if (total > limit) {
        await reader.cancel()
        overLimit('uncompressed size', limit)
      }
      parts.push(value)
    }
  } catch (error) {
    if (error instanceof DocumentError) throw error
    return damaged('deflate data is damaged')
  }
  const output = new Uint8Array(total)
  let offset = 0
  for (const part of parts) {
    output.set(part, offset)
    offset += part.length
  }
  return output
}

function findEndOfCentralDirectory(view: DataView): number {
  const last = view.byteLength - EOCD_MIN
  const first = Math.max(0, last - COMMENT_MAX)
  for (let at = last; at >= first; at -= 1) {
    if (view.getUint32(at, true) === EOCD) {
      const commentLength = view.getUint16(at + 20, true)
      if (at + EOCD_MIN + commentLength <= view.byteLength) return at
    }
  }
  return damaged('no end of central directory')
}

let crcTable: Uint32Array | undefined

function crc32(bytes: Uint8Array): number {
  if (!crcTable) {
    crcTable = new Uint32Array(256)
    for (let n = 0; n < 256; n += 1) {
      let c = n
      for (let k = 0; k < 8; k += 1) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
      crcTable[n] = c >>> 0
    }
  }
  let crc = 0xffffffff
  for (let i = 0; i < bytes.length; i += 1) {
    crc = crcTable[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8)
  }
  return (crc ^ 0xffffffff) >>> 0
}
