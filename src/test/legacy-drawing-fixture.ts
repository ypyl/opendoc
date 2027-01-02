import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { openCompoundFile } from '../doc/cfb'
import { buildCompoundFile, type CfbStreamInput } from './cfb-builder'
import { ROOT } from './reference'

function fixtureStreams(name: string, streamNames: string[]): Map<string, Uint8Array> {
  const bytes = new Uint8Array(readFileSync(resolve(ROOT, 'fixtures/phase-11', name)))
  const compound = openCompoundFile(bytes)
  const streams = new Map<string, Uint8Array>()
  for (const streamName of streamNames) {
    const stream = compound.readStream(streamName)
    if (!stream) throw new Error(`fixture ${name} has no ${streamName} stream`)
    streams.set(streamName, stream.slice())
  }
  return streams
}

function replaceOnce(bytes: Uint8Array, from: Uint8Array, to: Uint8Array): void {
  if (from.length !== to.length) throw new Error('replacement must keep the byte length')
  let found = -1
  outer: for (let index = 0; index + from.length <= bytes.length; index += 1) {
    for (let offset = 0; offset < from.length; offset += 1) {
      if (bytes[index + offset] !== from[offset]) continue outer
    }
    if (found >= 0) throw new Error('pattern is not unique')
    found = index
  }
  if (found < 0) throw new Error('pattern was not found')
  bytes.set(to, found)
}

function little16(value: number): number[] {
  return [value & 0xff, (value >> 8) & 0xff, (value >> 16) & 0xff, (value >> 24) & 0xff]
}

function utf16(text: string): number[] {
  const out: number[] = []
  for (const character of text) {
    const code = character.charCodeAt(0)
    out.push(code & 0xff, code >> 8)
  }
  return out
}

function buildWordArtRecord(): Uint8Array {
  const text = 'WordArt Sample'
  const properties = [0xc0, 0x01, ...little16(0x00ff0000)]
  const tail = [...utf16(text), 0x0d, 0x00, 0x0a, 0x00, 0x00, 0x00, ...utf16('Arial'), 0, 0]
  const foptPayload = [...properties, ...tail]
  const fopt = [0x10, 0, 0x0b, 0xf0, ...little16(foptPayload.length), ...foptPayload]
  const containerPayload = fopt
  return new Uint8Array([0, 0, 4, 0xf0, ...little16(containerPayload.length), ...containerPayload])
}

export function legacyWordArtDocument(): Uint8Array {
  const streams = fixtureStreams('legacy-pictures.doc', ['WordDocument', '1Table', 'Data'])
  const data = streams.get('Data')!
  const record = buildWordArtRecord()
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength)
  view.setUint32(0, 68 + record.length, true)
  view.setUint16(4, 68, true)
  view.setUint16(6, 100, true)
  view.setUint16(28, 7605, true)
  view.setUint16(30, 825, true)
  view.setUint16(32, 777, true)
  view.setUint16(34, 1000, true)
  for (let offset = 36; offset < 44; offset += 2) view.setUint16(offset, 0, true)
  data.set(record, 68)
  const output: CfbStreamInput[] = ['WordDocument', '1Table', 'Data'].map((name) => ({
    name,
    bytes: streams.get(name)!,
  }))
  return buildCompoundFile(output)
}

export function legacyAnchoredLineDocument(): Uint8Array {
  const streams = fixtureStreams('legacy-anchored-pictures.doc', ['WordDocument', '1Table'])
  const table = streams.get('1Table')!
  // Turn the existing line shape 1025 into an arrow-ended line.
  replaceOnce(
    table,
    new Uint8Array([0xc0, 0x01, 0x01, 0x00, 0x00, 0x08]),
    new Uint8Array([0xd5, 0x01, 0x02, 0x00, 0x00, 0x00]),
  )
  replaceOnce(
    table,
    new Uint8Array([0xcb, 0x01, 0x00, 0x00, 0x00, 0x00]),
    new Uint8Array([0xcb, 0x01, 0x9f, 0x6f, 0x00, 0x00]),
  )
  // Turn picture shape 1026 into a plain line without an arrowhead.
  replaceOnce(
    table,
    new Uint8Array([0x04, 0x41, 0x01, 0x00, 0x00, 0x00]),
    new Uint8Array([0xcb, 0x01, 0x9f, 0x6f, 0x00, 0x00]),
  )
  const firstAnchor = table.findIndex(
    (_, index) =>
      index + 26 <= table.length &&
      table[index] === 0x02 &&
      table[index + 1] === 0x04 &&
      table[index + 2] === 0x00 &&
      table[index + 3] === 0x00 &&
      table[index + 4] === 0xa0 &&
      table[index + 5] === 0x05,
  )
  if (firstAnchor < 0) throw new Error('first anchor record was not found')
  table.set(
    new Uint8Array([
      0x02,
      0x04,
      0,
      0,
      ...little16(357),
      ...little16(8),
      ...little16(357),
      ...little16(4189),
      0x74,
      0,
      0,
      0,
      0,
      0,
    ]),
    firstAnchor,
  )
  const secondAnchor = table.findIndex(
    (_, index) =>
      index + 26 <= table.length &&
      table[index] === 0x03 &&
      table[index + 1] === 0x04 &&
      table[index + 2] === 0x00 &&
      table[index + 3] === 0x00 &&
      table[index + 4] === 0x02 &&
      table[index + 5] === 0x18,
  )
  if (secondAnchor < 0) throw new Error('second anchor record was not found')
  table.set(
    new Uint8Array([
      0x01,
      0x04,
      0,
      0,
      ...little16(8000),
      ...little16(8),
      ...little16(8003),
      ...little16(4369),
      0x74,
      0,
      0,
      0,
      0,
      0,
    ]),
    secondAnchor,
  )
  const output: CfbStreamInput[] = ['WordDocument', '1Table'].map((name) => ({
    name,
    bytes: streams.get(name)!,
  }))
  return buildCompoundFile(output)
}
