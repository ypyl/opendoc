import { LIMITS, overLimit, refuse } from '../limits'

const CFB_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]
const FREESECT = 0xffffffff
const ENDOFCHAIN = 0xfffffffe
const MAXREGSECT = 0xfffffffa
const NOSTREAM = 0xffffffff

export function isCompoundFile(bytes: Uint8Array): boolean {
  return bytes.length >= 8 && CFB_MAGIC.every((byte, index) => bytes[index] === byte)
}

function bad(detail: string): never {
  return refuse(`This file is not a readable legacy .doc document: ${detail}.`)
}

type DirectoryEntry = {
  name: string
  type: number
  startSector: number
  size: number
  left: number
  right: number
  child: number
}

export type CompoundFile = {
  hasStream(name: string): boolean
  readStream(name: string): Uint8Array | undefined
}

function decodeUtf16(view: DataView, offset: number, bytes: number): string {
  let text = ''
  for (let index = 0; index + 1 < bytes; index += 2) {
    const code = view.getUint16(offset + index, true)
    if (code === 0) break
    text += String.fromCharCode(code)
  }
  return text
}

export function openCompoundFile(bytes: Uint8Array): CompoundFile {
  if (bytes.length === 0) refuse('This file is empty, not a Word document.')
  if (!isCompoundFile(bytes)) bad('it is not a compound file')
  if (bytes.length < 512) bad('the compound file header is cut short')
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const major = view.getUint16(26, true)
  const sectorShift = view.getUint16(30, true)
  const miniShift = view.getUint16(32, true)
  if (
    (major !== 3 && major !== 4) ||
    !(sectorShift === 9 || sectorShift === 12) ||
    miniShift !== 6
  ) {
    bad('the compound-file header is not valid')
  }
  const sectorSize = 1 << sectorShift
  const miniSectorSize = 1 << miniShift
  const miniCutoff = view.getUint32(56, true)
  const numFatSectors = view.getUint32(44, true)
  const firstDirSector = view.getUint32(48, true)
  const firstMiniFatSector = view.getUint32(60, true)
  const numMiniFatSectors = view.getUint32(64, true)
  const firstDifatSector = view.getUint32(68, true)
  const numDifatSectors = view.getUint32(72, true)
  const maxSectors = Math.ceil((bytes.length - sectorSize) / sectorSize) + 1
  if (
    numFatSectors > maxSectors ||
    numDifatSectors > maxSectors ||
    numMiniFatSectors > maxSectors
  ) {
    bad('the compound-file sector table is out of bounds')
  }

  const readSector = (sector: number): DataView => {
    if (sector >= MAXREGSECT || sector >= maxSectors + 2)
      bad('a sector link points outside the file')
    const offset = (sector + 1) * sectorSize
    if (offset + sectorSize > bytes.length) bad('a sector is cut short')
    return new DataView(bytes.buffer, bytes.byteOffset + offset, sectorSize)
  }

  const fatSectorIds: number[] = []
  for (let index = 0; index < 109; index += 1) {
    const value = view.getUint32(76 + index * 4, true)
    if (value < MAXREGSECT) fatSectorIds.push(value)
  }
  const seenDifat = new Set<number>()
  let difatSector = firstDifatSector
  let difatWalk = 0
  while (difatSector !== ENDOFCHAIN && difatSector !== FREESECT && difatWalk < numDifatSectors) {
    if (seenDifat.has(difatSector)) bad('the compound-file DIFAT chain loops')
    seenDifat.add(difatSector)
    const sector = readSector(difatSector)
    const perSector = sectorSize / 4
    for (let index = 0; index < perSector - 1; index += 1) {
      const value = sector.getUint32(index * 4, true)
      if (value < MAXREGSECT) fatSectorIds.push(value)
    }
    difatSector = sector.getUint32((perSector - 1) * 4, true)
    difatWalk += 1
  }
  if (difatSector !== ENDOFCHAIN && difatSector !== FREESECT)
    bad('the compound-file DIFAT chain is too long')
  if (fatSectorIds.length < numFatSectors) bad('the compound-file FAT is cut short')
  const fat: number[] = []
  const perSector = sectorSize / 4
  for (let index = 0; index < numFatSectors; index += 1) {
    const sector = readSector(fatSectorIds[index])
    for (let entry = 0; entry < perSector; entry += 1) {
      fat.push(sector.getUint32(entry * 4, true))
    }
  }

  const chain = (start: number, table: number[], what: string): number[] => {
    if (start === ENDOFCHAIN || start === FREESECT) return []
    const result: number[] = []
    const seen = new Set<number>()
    let current = start
    while (current !== ENDOFCHAIN) {
      if (current >= MAXREGSECT || current >= table.length)
        bad(`the ${what} chain points outside the sector table`)
      if (seen.has(current)) bad(`the ${what} chain loops`)
      seen.add(current)
      result.push(current)
      current = table[current]
    }
    return result
  }

  const readChain = (start: number, table: number[], what: string, size?: number): Uint8Array => {
    const sectors = chain(start, table, what)
    const expected = size ?? sectors.length * sectorSize
    if (expected > LIMITS.uncompressedBytes)
      overLimit('uncompressed document byte', LIMITS.uncompressedBytes)
    if (size !== undefined && sectors.length * sectorSize < size) {
      bad(`the ${what} stream is cut short`)
    }
    const output = new Uint8Array(sectors.length * sectorSize)
    for (let index = 0; index < sectors.length; index += 1) {
      const sector = readSector(sectors[index])
      const source = new Uint8Array(sector.buffer, sector.byteOffset, sectorSize)
      output.set(source, index * sectorSize)
    }
    return size === undefined ? output : output.slice(0, size)
  }

  const directoryBytes = readChain(firstDirSector, fat, 'directory')
  const entries: DirectoryEntry[] = []
  for (let offset = 0; offset + 128 <= directoryBytes.length; offset += 128) {
    const dirView = new DataView(directoryBytes.buffer, directoryBytes.byteOffset + offset, 128)
    const type = directoryBytes[offset + 66]
    const nameLength = dirView.getUint16(64, true)
    if (nameLength > 64 || nameLength % 2 !== 0) bad('a directory entry name is malformed')
    const name = type === 0 ? '' : decodeUtf16(dirView, 0, nameLength)
    const low = dirView.getUint32(120, true)
    const high = dirView.getUint32(124, true)
    if (high !== 0) overLimit('uncompressed document byte', LIMITS.uncompressedBytes)
    entries.push({
      name,
      type,
      left: dirView.getUint32(68, true),
      right: dirView.getUint32(72, true),
      child: dirView.getUint32(76, true),
      startSector: dirView.getUint32(116, true),
      size: low,
    })
  }
  if (entries.length > LIMITS.entries) overLimit('directory entry', LIMITS.entries)
  const rootIndex = entries.findIndex((entry) => entry.type === 5)
  if (rootIndex < 0) bad('the compound file has no root directory entry')
  const root = entries[rootIndex]

  const streams = new Map<string, DirectoryEntry>()
  const visitedTree = new Set<number>()
  const walkTree = (index: number): void => {
    if (index === NOSTREAM || index === FREESECT || index >= entries.length) return
    if (visitedTree.has(index)) bad('the compound-file directory tree loops')
    visitedTree.add(index)
    const entry = entries[index]
    walkTree(entry.left)
    walkTree(entry.right)
    if (entry.type === 2 && entry.name) {
      if (!streams.has(entry.name)) streams.set(entry.name, entry)
    }
  }
  walkTree(root.child)

  const miniStreamBytes =
    root.size > 0 ? readChain(root.startSector, fat, 'mini stream', root.size) : new Uint8Array()
  let miniFat: number[] = []
  if (
    firstMiniFatSector !== ENDOFCHAIN &&
    firstMiniFatSector !== FREESECT &&
    numMiniFatSectors > 0
  ) {
    const miniFatSectorIds = chain(firstMiniFatSector, fat, 'mini FAT')
    if (miniFatSectorIds.length < numMiniFatSectors) bad('the compound-file mini FAT is cut short')
    const output: number[] = []
    for (let index = 0; index < numMiniFatSectors; index += 1) {
      const sector = readSector(miniFatSectorIds[index])
      for (let entry = 0; entry < perSector; entry += 1) {
        output.push(sector.getUint32(entry * 4, true))
      }
    }
    miniFat = output
  }

  let totalRead = 0
  const cache = new Map<string, Uint8Array>()
  const readStream = (name: string): Uint8Array | undefined => {
    const cached = cache.get(name)
    if (cached) return cached
    const entry = streams.get(name)
    if (!entry) return undefined
    if (entry.size > LIMITS.uncompressedBytes) {
      overLimit('uncompressed document byte', LIMITS.uncompressedBytes)
    }
    let data: Uint8Array
    if (entry.size === 0) {
      data = new Uint8Array()
    } else if (entry.size < miniCutoff) {
      const sectors = chain(entry.startSector, miniFat, `mini stream ${name}`)
      if (sectors.length * miniSectorSize < entry.size) bad(`the ${name} stream is cut short`)
      data = new Uint8Array(entry.size)
      let written = 0
      for (const sector of sectors) {
        const offset = sector * miniSectorSize
        if (offset + miniSectorSize > miniStreamBytes.length)
          bad(`the ${name} mini stream is cut short`)
        const take = Math.min(miniSectorSize, entry.size - written)
        data.set(miniStreamBytes.slice(offset, offset + take), written)
        written += take
        if (written >= entry.size) break
      }
      if (written < entry.size) bad(`the ${name} stream is cut short`)
    } else {
      data = readChain(entry.startSector, fat, `${name} stream`, entry.size)
    }
    totalRead += data.length
    if (totalRead > LIMITS.uncompressedBytes) {
      overLimit('uncompressed document byte', LIMITS.uncompressedBytes)
    }
    cache.set(name, data)
    return data
  }

  return {
    hasStream: (name) => streams.has(name),
    readStream,
  }
}
