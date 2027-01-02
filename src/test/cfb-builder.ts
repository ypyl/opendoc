/**
 * Build a small compound file in memory for legacy `.doc` tests. Streams are
 * padded to the mini-stream cutoff so every stream lives in regular sectors.
 */

export type CfbStreamInput = { name: string; bytes: Uint8Array }

const ENDOFCHAIN = 0xfffffffe
const FREESECT = 0xffffffff
const NOSTREAM = 0xffffffff
const SECTOR_SIZE = 512
const MIN_REGULAR_STREAM = 4096

function writeU16(view: DataView, offset: number, value: number): void {
  view.setUint16(offset, value, true)
}

function writeU32(view: DataView, offset: number, value: number): void {
  view.setUint32(offset, value >>> 0, true)
}

export function buildCompoundFile(streams: CfbStreamInput[]): Uint8Array {
  const padded = streams.map((stream) => {
    const size = Math.max(
      MIN_REGULAR_STREAM,
      Math.ceil(Math.max(1, stream.bytes.length) / SECTOR_SIZE) * SECTOR_SIZE,
    )
    const bytes = new Uint8Array(size)
    bytes.set(stream.bytes)
    return { name: stream.name, bytes, sectorCount: size / SECTOR_SIZE }
  })
  const sectors: Uint8Array[] = [new Uint8Array(SECTOR_SIZE), new Uint8Array(SECTOR_SIZE)]
  const fat: number[] = [ENDOFCHAIN, ENDOFCHAIN]
  let nextSector = sectors.length
  const streamStarts: number[] = []
  for (const stream of padded) {
    streamStarts.push(nextSector)
    stream.bytes.forEach((_, index) => {
      if (index % SECTOR_SIZE !== 0) return
      sectors.push(stream.bytes.slice(index, index + SECTOR_SIZE))
    })
    for (let index = 0; index < stream.sectorCount; index += 1) {
      const sector = nextSector + index
      fat[sector] = index === stream.sectorCount - 1 ? ENDOFCHAIN : sector + 1
    }
    nextSector += stream.sectorCount
  }
  const fatView = new DataView(sectors[0]!.buffer)
  for (let index = 0; index < 128; index += 1) {
    writeU32(fatView, index * 4, fat[index] ?? FREESECT)
  }

  const directory = new DataView(sectors[1]!.buffer)
  const writeEntry = (
    index: number,
    name: string,
    type: number,
    startSector: number,
    size: number,
    left: number,
    right: number,
    child: number,
  ): void => {
    const base = index * 128
    const nameLength = (name.length + 1) * 2
    for (let letter = 0; letter < name.length; letter += 1) {
      writeU16(directory, base + letter * 2, name.charCodeAt(letter))
    }
    writeU16(directory, base + name.length * 2, 0)
    writeU16(directory, base + 64, nameLength)
    directory.setUint8(base + 66, type)
    directory.setUint8(base + 67, 1)
    writeU32(directory, base + 68, left)
    writeU32(directory, base + 72, right)
    writeU32(directory, base + 76, child)
    writeU32(directory, base + 116, startSector)
    writeU32(directory, base + 120, size)
    writeU32(directory, base + 124, 0)
  }
  writeEntry(0, 'Root Entry', 5, ENDOFCHAIN, 0, NOSTREAM, NOSTREAM, 1)
  padded.forEach((stream, index) => {
    const entryIndex = index + 1
    writeEntry(
      entryIndex,
      stream.name,
      2,
      streamStarts[index]!,
      stream.bytes.length,
      NOSTREAM,
      entryIndex < padded.length ? entryIndex + 1 : NOSTREAM,
      NOSTREAM,
    )
  })

  const out = new Uint8Array(512 + sectors.length * SECTOR_SIZE)
  const header = new DataView(out.buffer)
  out.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1], 0)
  writeU16(header, 24, 0x003e)
  writeU16(header, 26, 3)
  writeU16(header, 28, 0xfffe)
  writeU16(header, 30, 9)
  writeU16(header, 32, 6)
  writeU32(header, 40, 0)
  writeU32(header, 44, 1)
  writeU32(header, 48, 1)
  writeU32(header, 52, 0)
  writeU32(header, 56, MIN_REGULAR_STREAM)
  writeU32(header, 60, ENDOFCHAIN)
  writeU32(header, 64, 0)
  writeU32(header, 68, ENDOFCHAIN)
  writeU32(header, 72, 0)
  writeU32(header, 76, 0)
  for (let index = 1; index < 109; index += 1) writeU32(header, 76 + index * 4, FREESECT)
  sectors.forEach((sector, index) => out.set(sector, 512 + index * SECTOR_SIZE))
  return out
}
