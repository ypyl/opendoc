// @vitest-environment node
import { deflateRawSync } from 'node:zlib'
import { describe, expect, it } from 'vite-plus/test'
import { buildZip } from '../test/docx-builder'
import { LIMITS } from '../limits'
import { inflateRaw, isZip, readZip } from './zip'

function buildDeflatedZip(name: string, content: string): Uint8Array {
  const encoder = new TextEncoder()
  const nameBytes = encoder.encode(name)
  const data = encoder.encode(content)
  const compressed = new Uint8Array(deflateRawSync(data))
  let crc = 0xffffffff
  for (const byte of data) {
    crc ^= byte
    for (let k = 0; k < 8; k += 1) crc = crc & 1 ? 0xedb88320 ^ (crc >>> 1) : crc >>> 1
  }
  crc = (crc ^ 0xffffffff) >>> 0
  const local = new Uint8Array(30 + nameBytes.length)
  const lv = new DataView(local.buffer)
  lv.setUint32(0, 0x04034b50, true)
  lv.setUint16(4, 20, true)
  lv.setUint16(8, 8, true)
  lv.setUint32(14, crc, true)
  lv.setUint32(18, compressed.length, true)
  lv.setUint32(22, data.length, true)
  lv.setUint16(26, nameBytes.length, true)
  local.set(nameBytes, 30)
  const central = new Uint8Array(46 + nameBytes.length)
  const cv = new DataView(central.buffer)
  cv.setUint32(0, 0x02014b50, true)
  cv.setUint16(4, 20, true)
  cv.setUint16(6, 20, true)
  cv.setUint16(10, 8, true)
  cv.setUint32(16, crc, true)
  cv.setUint32(20, compressed.length, true)
  cv.setUint32(24, data.length, true)
  cv.setUint16(28, nameBytes.length, true)
  cv.setUint32(42, 0, true)
  central.set(nameBytes, 46)
  const directoryOffset = local.length + compressed.length
  const eocd = new Uint8Array(22)
  const ev = new DataView(eocd.buffer)
  ev.setUint32(0, 0x06054b50, true)
  ev.setUint16(8, 1, true)
  ev.setUint16(10, 1, true)
  ev.setUint32(12, central.length, true)
  ev.setUint32(16, directoryOffset, true)
  const out = new Uint8Array(directoryOffset + central.length + eocd.length)
  out.set(local, 0)
  out.set(compressed, local.length)
  out.set(central, directoryOffset)
  out.set(eocd, directoryOffset + central.length)
  return out
}

describe('zip reader', () => {
  it('reads a stored entry', async () => {
    const zip = readZip(buildZip([{ name: 'word/document.xml', data: '<w:document/>' }]))
    expect(isZip(buildZip([]))).toBe(false)
    expect(await zip.read('word/document.xml')).toEqual(new TextEncoder().encode('<w:document/>'))
  })

  it('reads a deflated entry', async () => {
    const zip = readZip(buildDeflatedZip('word/document.xml', 'x'.repeat(5000)))
    expect(new TextDecoder().decode(await zip.read('word/document.xml'))).toBe('x'.repeat(5000))
  })

  it('refuses a missing entry', async () => {
    const zip = readZip(buildZip([{ name: 'a.txt', data: 'a' }]))
    await expect(zip.read('b.txt')).rejects.toThrow(/no part named b\.txt/)
  })

  it('refuses a damaged entry checksum', async () => {
    const bytes = buildZip([{ name: 'a.txt', data: 'hello' }])
    const damaged = bytes.slice()
    const dataOffset = 30 + 'a.txt'.length
    damaged[dataOffset] ^= 0x20
    await expect(readZip(damaged).read('a.txt')).rejects.toThrow(/checksum/)
  })

  it('refuses an unsupported compression method', async () => {
    const bytes = buildZip([{ name: 'a.txt', data: 'hello' }])
    const patched = bytes.slice()
    const view = new DataView(patched.buffer)
    const directory = view.getUint32(patched.length - 22 + 16, true)
    patched[directory + 10] = 99
    await expect(readZip(patched).read('a.txt')).rejects.toThrow(/compression method 99/)
  })

  it('refuses an archive with too many entries', () => {
    const entries = Array.from({ length: LIMITS.entries + 1 }, (_, index) => ({
      name: `f${index}`,
      data: '',
    }))
    expect(() => readZip(buildZip(entries))).toThrow(/file entry limit/)
  })

  it('refuses declared uncompressed data over the limit', () => {
    const bytes = buildZip([{ name: 'a.txt', data: 'x' }])
    const patched = bytes.slice()
    const view = new DataView(patched.buffer)
    const eocd = patched.length - 22
    const directory = view.getUint32(eocd + 16, true)
    view.setUint32(directory + 24, LIMITS.uncompressedBytes + 1, true)
    expect(() => readZip(patched)).toThrow(/uncompressed size limit/)
  })

  it('refuses a zip64 archive', () => {
    const bytes = new Uint8Array(42)
    const view = new DataView(bytes.buffer)
    view.setUint32(0, 0x07064b50, true)
    view.setUint32(20, 0x06054b50, true)
    expect(() => readZip(bytes)).toThrow(/zip64/)
  })

  it('refuses a plain text buffer as zip', () => {
    expect(isZip(new TextEncoder().encode('hello'))).toBe(false)
    expect(() => readZip(new TextEncoder().encode('hello'))).toThrow(/zip archive is damaged/)
  })

  it('inflates raw deflate data and enforces its limit', async () => {
    const data = new TextEncoder().encode('hello '.repeat(100))
    const compressed = new Uint8Array(deflateRawSync(data))
    expect(await inflateRaw(compressed, 10_000)).toEqual(data)
    await expect(inflateRaw(compressed, 10)).rejects.toThrow(/uncompressed size limit/)
  })
})
