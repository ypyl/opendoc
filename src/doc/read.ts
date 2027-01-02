import { toNotices } from '../docx/notices'
import type {
  Align,
  AnchorPosition,
  BorderEdge,
  CellBorders,
  CellMargins,
  DocumentBlock,
  DocumentModel,
  HeaderFooterSet,
  HeaderFooterVariant,
  ImageAsset,
  ImageCrop,
  ImageMediaType,
  InlineItem,
  LineRule,
  NoticeCount,
  NoticeKind,
  PageGeometry,
  Paragraph,
  ParagraphProperties,
  RunStyle,
  Table,
  TableCell,
  TableRow,
  TabStop,
  VerticalAlign,
} from '../docx/model'
import type { ReadDocument } from '../docx/read'
import { formatNumber, type NumberFormat } from '../docx/numberFormat'
import { LIMITS, overLimit, refuse } from '../limits'
import { openCompoundFile } from './cfb'

const W_IDENT = 0xa5ec
const NORMAL_NAME = [0x4e, 0x00, 0x6f, 0x00, 0x72, 0x00, 0x6d, 0x00, 0x61, 0x00, 0x6c, 0x00, 0, 0]

function bad(detail: string): never {
  return refuse(`This file is not a readable legacy .doc document: ${detail}.`)
}

function legacyParagraphHasVisibleFlowContent(items: readonly InlineItem[]): boolean {
  return items.some(
    (item) =>
      (item.kind === 'text' && item.text.trim().length > 0) ||
      (item.kind !== 'text' && item.kind !== 'anchoredImage' && item.kind !== 'anchoredLine'),
  )
}

function u16(bytes: Uint8Array, offset: number): number {
  if (offset < 0 || offset + 2 > bytes.length) bad('a binary structure is cut short')
  return bytes[offset] | (bytes[offset + 1] << 8)
}

function i16(bytes: Uint8Array, offset: number): number {
  const value = u16(bytes, offset)
  return value >= 0x8000 ? value - 0x10000 : value
}

function u32(bytes: Uint8Array, offset: number): number {
  if (offset < 0 || offset + 4 > bytes.length) bad('a binary structure is cut short')
  return (
    (bytes[offset] |
      (bytes[offset + 1] << 8) |
      (bytes[offset + 2] << 16) |
      (bytes[offset + 3] << 24)) >>>
    0
  )
}

type Fib = {
  nFib: number
  tableName: '0Table' | '1Table'
  ccpText: number
  ccpFtn: number
  ccpHdd: number
  ccpMcr: number
  ccpAtn: number
  ccpEdn: number
  ccpTxbx: number
  ccpHdrTxbx: number
  pairs: Array<{ fc: number; lcb: number }>
}

function readFib(word: Uint8Array): Fib {
  if (word.length < 154) bad('the WordDocument stream is cut short')
  const wIdent = u16(word, 0)
  if (wIdent !== W_IDENT) bad('the WordDocument stream is not a Word binary document')
  const nFib = u16(word, 2)
  if (nFib < 193 || nFib > 0x0112) bad(`Word binary version ${nFib} is not supported`)
  const flags = u16(word, 10)
  if ((flags & 0x0100) !== 0) bad('the document is password protected or encrypted')
  const tableName: '0Table' | '1Table' = (flags & 0x0200) !== 0 ? '1Table' : '0Table'
  const csw = u16(word, 32)
  if (csw !== 14) bad('the Word file information block is not supported')
  let pos = 34 + csw * 2
  const cslw = u16(word, pos)
  if (cslw < 22) bad('the Word file information block is not supported')
  pos += 2
  const ccpText = u32(word, pos + 12)
  const ccpFtn = u32(word, pos + 16)
  const ccpHdd = u32(word, pos + 20)
  const ccpMcr = u32(word, pos + 24)
  const ccpAtn = u32(word, pos + 28)
  const ccpEdn = u32(word, pos + 32)
  const ccpTxbx = u32(word, pos + 36)
  const ccpHdrTxbx = u32(word, pos + 40)
  pos += cslw * 4
  const pairCount = u16(word, pos)
  pos += 2
  if (pairCount < 34 || pos + pairCount * 8 > word.length)
    bad('the Word file information block is cut short')
  const pairs: Array<{ fc: number; lcb: number }> = []
  for (let index = 0; index < pairCount; index += 1) {
    pairs.push({ fc: u32(word, pos + index * 8), lcb: u32(word, pos + index * 8 + 4) })
  }
  return {
    nFib,
    tableName,
    ccpText,
    ccpFtn,
    ccpHdd,
    ccpMcr,
    ccpAtn,
    ccpEdn,
    ccpTxbx,
    ccpHdrTxbx,
    pairs,
  }
}

function tableSlice(table: Uint8Array, pair: { fc: number; lcb: number }): Uint8Array {
  if (pair.lcb === 0) return new Uint8Array()
  if (pair.fc + pair.lcb > table.length) bad('a table stream structure is cut short')
  return table.slice(pair.fc, pair.fc + pair.lcb)
}

function findBytes(bytes: Uint8Array, needle: Uint8Array, start = 0): number {
  outer: for (let index = start; index + needle.length <= bytes.length; index += 1) {
    for (let offset = 0; offset < needle.length; offset += 1) {
      if (bytes[index + offset] !== needle[offset]) continue outer
    }
    return index
  }
  return -1
}

type LegacyPicture =
  | {
      kind: 'image'
      mediaType: ImageMediaType
      bytes: Uint8Array
      widthTwips: number
      heightTwips: number
      crop?: ImageCrop
      flipH?: boolean
      flipV?: boolean
    }
  | {
      kind: 'wordArt'
      text: string
      fontFamily?: string
      color?: string
      widthTwips: number
      heightTwips: number
    }

const PNG_SIGNATURE = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
const JPEG_SIGNATURE = new Uint8Array([0xff, 0xd8, 0xff])
const GIF_SIGNATURES = [
  new Uint8Array([0x47, 0x49, 0x46, 0x38, 0x37, 0x61]),
  new Uint8Array([0x47, 0x49, 0x46, 0x38, 0x39, 0x61]),
]
const WEBP_SIGNATURE = new Uint8Array([0x52, 0x49, 0x46, 0x46])
const BMP_SIGNATURE = new Uint8Array([0x42, 0x4d])

function extractPngBytes(
  data: Uint8Array,
  start: number,
  recordEnd: number,
): Uint8Array | undefined {
  if (start < 0 || recordEnd > data.length || start + 8 > recordEnd) return undefined
  let pos = start + 8
  while (pos + 12 <= recordEnd) {
    const length =
      ((data[pos] << 24) | (data[pos + 1] << 16) | (data[pos + 2] << 8) | data[pos + 3]) >>> 0
    if (length > recordEnd - pos - 12) return undefined
    const type = String.fromCharCode(data[pos + 4], data[pos + 5], data[pos + 6], data[pos + 7])
    pos += 12 + length
    if (type === 'IEND') return data.slice(start, pos)
  }
  return undefined
}

function extractJpegBytes(
  data: Uint8Array,
  start: number,
  recordEnd: number,
): Uint8Array | undefined {
  if (start < 0 || recordEnd > data.length) return undefined
  for (let pos = recordEnd - 2; pos >= start + 2; pos -= 1) {
    if (data[pos] === 0xff && data[pos + 1] === 0xd9) return data.slice(start, pos + 2)
  }
  return undefined
}

function extractGifBytes(
  data: Uint8Array,
  start: number,
  recordEnd: number,
): Uint8Array | undefined {
  if (start < 0 || recordEnd > data.length || start + 13 > recordEnd) return undefined
  const packed = data[start + 10]!
  let pos = start + 13
  if (packed & 0x80) pos += 3 * (1 << ((packed & 0x07) + 1))
  const skipSubBlocks = (): boolean => {
    while (pos < recordEnd) {
      const length = data[pos]!
      pos += 1
      if (length === 0) return true
      pos += length
    }
    return false
  }
  while (pos < recordEnd) {
    const block = data[pos]!
    if (block === 0x3b) return data.slice(start, pos + 1)
    if (block === 0x21) {
      pos += 2
      if (!skipSubBlocks()) return undefined
    } else if (block === 0x2c) {
      if (pos + 10 > recordEnd) return undefined
      const flags = data[pos + 9]!
      pos += 10
      if (flags & 0x80) pos += 3 * (1 << ((flags & 0x07) + 1))
      if (pos >= recordEnd) return undefined
      pos += 1
      if (!skipSubBlocks()) return undefined
    } else {
      return undefined
    }
  }
  return undefined
}

function extractBmpBytes(
  data: Uint8Array,
  start: number,
  recordEnd: number,
): Uint8Array | undefined {
  if (start < 0 || recordEnd > data.length || start + 18 > recordEnd) return undefined
  const size = artU32(data, start + 2)
  const pixelOffset = artU32(data, start + 10)
  const dibSize = artU32(data, start + 14)
  if (size === undefined || pixelOffset === undefined || dibSize === undefined) return undefined
  if (size < 26 || start + size > recordEnd || dibSize < 12 || dibSize > size - 14) return undefined
  if (pixelOffset < 14 + dibSize || pixelOffset > size) return undefined
  return data.slice(start, start + size)
}

function extractWebpBytes(
  data: Uint8Array,
  start: number,
  recordEnd: number,
): Uint8Array | undefined {
  if (start < 0 || recordEnd > data.length || start + 12 > recordEnd) return undefined
  if (
    data[start + 8] !== 0x57 ||
    data[start + 9] !== 0x45 ||
    data[start + 10] !== 0x42 ||
    data[start + 11] !== 0x50
  ) {
    return undefined
  }
  const size = artU32(data, start + 4)
  if (size === undefined || size < 4 || start + 8 + size > recordEnd) return undefined
  return data.slice(start, start + 8 + size)
}

type SupportedImage = {
  mediaType: ImageMediaType
  bytes: Uint8Array
}

function extractSupportedImage(
  data: Uint8Array,
  start: number,
  end: number,
): SupportedImage | undefined {
  if (start < 0 || end > data.length || start >= end) return undefined
  const region = data.subarray(start, end)
  const pngAt = findBytes(region, PNG_SIGNATURE)
  if (pngAt >= 0) {
    const bytes = extractPngBytes(data, start + pngAt, end)
    if (bytes) return { mediaType: 'image/png', bytes }
  }
  const jpegAt = findBytes(region, JPEG_SIGNATURE)
  if (jpegAt >= 0) {
    const bytes = extractJpegBytes(data, start + jpegAt, end)
    if (bytes) return { mediaType: 'image/jpeg', bytes }
  }
  for (const signature of GIF_SIGNATURES) {
    const gifAt = findBytes(region, signature)
    if (gifAt >= 0) {
      const bytes = extractGifBytes(data, start + gifAt, end)
      if (bytes) return { mediaType: 'image/gif', bytes }
    }
  }
  for (let offset = 0; offset + 12 <= region.length; offset += 1) {
    const at = findBytes(region, WEBP_SIGNATURE, offset)
    if (at < 0) break
    const bytes = extractWebpBytes(data, start + at, end)
    if (bytes) return { mediaType: 'image/webp', bytes }
    offset = at
  }
  for (let offset = 0; offset + 2 <= region.length; offset += 1) {
    const at = findBytes(region, BMP_SIGNATURE, offset)
    if (at < 0) break
    const bytes = extractBmpBytes(data, start + at, end)
    if (bytes) return { mediaType: 'image/bmp', bytes }
    offset = at
  }
  return undefined
}

function extractLegacyWordArt(
  data: Uint8Array,
  start: number,
  end: number,
): { text: string; fontFamily?: string; color?: string } | undefined {
  const container = readOfficeArtRecord(data, start, end)
  if (!container || container.type !== 0xf004) return undefined
  let fopt: OfficeArtRecord | undefined
  let pos = container.payloadStart
  while (pos + 8 <= container.payloadEnd) {
    const child = readOfficeArtRecord(data, pos, container.payloadEnd)
    if (!child) break
    if (child.type === 0xf00b) {
      fopt = child
      break
    }
    pos = child.next
  }
  if (!fopt) return undefined
  const props = readOfficeArtProps(data, fopt)
  const fixedCount = Math.min(fopt.instance, Math.floor((fopt.payloadEnd - fopt.payloadStart) / 6))
  let cursor = fopt.payloadStart + fixedCount * 6
  const readText = (): string => {
    let text = ''
    while (cursor + 1 < fopt.payloadEnd) {
      const code = artU16(data, cursor)
      if (code === undefined) break
      cursor += 2
      if (code === 0 || code === 0x0a || code === 0x0d) break
      text += String.fromCharCode(code)
    }
    return text
  }
  const text = readText().trim()
  if (!text) return undefined
  while (cursor + 1 < fopt.payloadEnd) {
    const code = artU16(data, cursor)
    if (code !== 0 && code !== 0x0a && code !== 0x0d) break
    cursor += 2
  }
  const fontFamily = readText().trim() || undefined
  const rawColor = props.get(0x01c0)
  let color: string | undefined
  if (rawColor !== undefined && rawColor !== 0) {
    const red = rawColor & 0xff
    const green = (rawColor >> 8) & 0xff
    const blue = (rawColor >> 16) & 0xff
    if (red !== 0 || green !== 0 || blue !== 0) {
      color = `#${hexByte(red)}${hexByte(green)}${hexByte(blue)}`
    }
  }
  return { text, ...(fontFamily ? { fontFamily } : {}), ...(color ? { color } : {}) }
}

function readLegacyPicture(
  data: Uint8Array | undefined,
  offset: number,
): LegacyPicture | undefined {
  if (!data || !Number.isInteger(offset) || offset < 0 || offset + 68 > data.length)
    return undefined
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength)
  const lcb = view.getUint32(offset, true)
  const cbHeader = view.getUint16(offset + 4, true)
  const mm = view.getUint16(offset + 6, true)
  if (mm !== 100 || cbHeader < 68 || lcb < cbHeader || offset + lcb > data.length) return undefined
  const nativeWidth = view.getUint16(offset + 28, true)
  const nativeHeight = view.getUint16(offset + 30, true)
  const scaleX = view.getUint16(offset + 32, true)
  const scaleY = view.getUint16(offset + 34, true)
  if (nativeWidth === 0 || nativeHeight === 0 || scaleX === 0 || scaleY === 0) return undefined
  const cropLeft = view.getUint16(offset + 36, true)
  const cropTop = view.getUint16(offset + 38, true)
  const cropRight = view.getUint16(offset + 40, true)
  const cropBottom = view.getUint16(offset + 42, true)
  if (cropLeft + cropRight >= nativeWidth || cropTop + cropBottom >= nativeHeight) return undefined
  const widthTwips = Math.round(((nativeWidth - cropLeft - cropRight) * scaleX) / 1000)
  const heightTwips = Math.round(((nativeHeight - cropTop - cropBottom) * scaleY) / 1000)
  if (widthTwips <= 0 || heightTwips <= 0) return undefined
  const crop =
    cropLeft !== 0 || cropRight !== 0 || cropTop !== 0 || cropBottom !== 0
      ? {
          left: cropLeft / nativeWidth,
          right: cropRight / nativeWidth,
          top: cropTop / nativeHeight,
          bottom: cropBottom / nativeHeight,
        }
      : undefined
  const headerEnd = offset + cbHeader
  const recordEnd = offset + lcb
  const flips = embeddedPictureFlips(data, headerEnd, recordEnd)
  const image = extractSupportedImage(data, headerEnd, recordEnd)
  if (image) {
    return {
      kind: 'image',
      ...image,
      widthTwips,
      heightTwips,
      ...(crop ? { crop } : {}),
      ...flips,
    }
  }
  const wordArt = extractLegacyWordArt(data, headerEnd, recordEnd)
  if (!wordArt) return undefined
  return {
    kind: 'wordArt',
    ...wordArt,
    widthTwips,
    heightTwips,
  }
}

function embeddedPictureFlips(
  data: Uint8Array,
  start: number,
  end: number,
): { flipH?: boolean; flipV?: boolean } {
  const container = readOfficeArtRecord(data, start, end)
  if (!container || container.type !== 0xf004) return {}
  let pos = container.payloadStart
  while (pos + 8 <= container.payloadEnd) {
    const child = readOfficeArtRecord(data, pos, container.payloadEnd)
    if (!child) break
    if (child.type === 0xf00a && child.payloadEnd - child.payloadStart >= 8) {
      const flags = artU32(data, child.payloadStart + 4) ?? 0
      return {
        ...(flags & 0x40 ? { flipH: true } : {}),
        ...(flags & 0x80 ? { flipV: true } : {}),
      }
    }
    pos = child.next
  }
  return {}
}

function artU16(bytes: Uint8Array, offset: number): number | undefined {
  if (offset < 0 || offset + 2 > bytes.length) return undefined
  return bytes[offset] | (bytes[offset + 1] << 8)
}

function artU32(bytes: Uint8Array, offset: number): number | undefined {
  if (offset < 0 || offset + 4 > bytes.length) return undefined
  return (
    (bytes[offset] |
      (bytes[offset + 1] << 8) |
      (bytes[offset + 2] << 16) |
      (bytes[offset + 3] << 24)) >>>
    0
  )
}

function artI32(bytes: Uint8Array, offset: number): number | undefined {
  const value = artU32(bytes, offset)
  if (value === undefined) return undefined
  return value >= 0x80000000 ? value - 0x100000000 : value
}

type OfficeArtRecord = {
  instance: number
  type: number
  payloadStart: number
  payloadEnd: number
  next: number
}

function readOfficeArtRecord(
  bytes: Uint8Array,
  offset: number,
  limit: number,
): OfficeArtRecord | undefined {
  if (offset < 0 || limit > bytes.length || offset + 8 > limit) return undefined
  const vi = artU16(bytes, offset)
  const type = artU16(bytes, offset + 2)
  const length = artU32(bytes, offset + 4)
  if (vi === undefined || type === undefined || length === undefined) return undefined
  const payloadStart = offset + 8
  if (length > limit - payloadStart) return undefined
  const payloadEnd = payloadStart + length
  return {
    instance: vi >> 4,
    type,
    payloadStart,
    payloadEnd,
    next: payloadEnd,
  }
}

function readOfficeArtProps(bytes: Uint8Array, record: OfficeArtRecord): Map<number, number> {
  const props = new Map<number, number>()
  const count = Math.min(record.instance, Math.floor((record.payloadEnd - record.payloadStart) / 6))
  for (let index = 0; index < count; index += 1) {
    const offset = record.payloadStart + index * 6
    const opid = artU16(bytes, offset)
    const value = artU32(bytes, offset + 2)
    if (opid === undefined || value === undefined) break
    props.set(opid & 0x3fff, value)
  }
  return props
}

type OfficeArtImage = SupportedImage

function readOfficeArtImage(word: Uint8Array, offset: number): OfficeArtImage | undefined {
  const record = readOfficeArtRecord(word, offset, word.length)
  if (!record) return undefined
  return extractSupportedImage(word, record.payloadStart, record.payloadEnd)
}

type LegacyOfficeShape = {
  pib?: number
  line?: { widthTwips: number; color: string; arrow: boolean }
  behindDoc: boolean
  crop?: ImageCrop
  rotation?: number
  flipH?: boolean
  flipV?: boolean
  hPos?: number
  hRel?: number
  vPos?: number
  vRel?: number
  distL?: number
  distT?: number
  distR?: number
  distB?: number
}

function artFixedFraction(value: number | undefined): number {
  if (value === undefined) return 0
  const signed = value >= 0x80000000 ? value - 0x100000000 : value
  return signed / 65536
}

function parseOfficeArtDggInfo(
  info: Uint8Array,
  word: Uint8Array,
): { blips: Map<number, OfficeArtImage>; shapes: Map<number, LegacyOfficeShape> } {
  const blips = new Map<number, OfficeArtImage>()
  const shapes = new Map<number, LegacyOfficeShape>()

  const parseBStore = (record: OfficeArtRecord): void => {
    let pib = 1
    let pos = record.payloadStart
    while (pos + 8 <= record.payloadEnd) {
      const child = readOfficeArtRecord(info, pos, record.payloadEnd)
      if (!child) break
      if (child.type === 0xf007) {
        if (child.payloadEnd - child.payloadStart >= 36) {
          const foDelay = artU32(info, child.payloadStart + 28)
          const image = foDelay === undefined ? undefined : readOfficeArtImage(word, foDelay)
          if (image) blips.set(pib, image)
        }
        pib += 1
      }
      pos = child.next
    }
  }

  const parseShape = (record: OfficeArtRecord, depth = 0): void => {
    if (depth > 8) return
    let spid: number | undefined
    let shapeFlags: number | undefined
    let primary: Map<number, number> | undefined
    let secondary: Map<number, number> | undefined
    let pos = record.payloadStart
    while (pos + 8 <= record.payloadEnd) {
      const child = readOfficeArtRecord(info, pos, record.payloadEnd)
      if (!child) break
      if (child.type === 0xf00a && child.payloadEnd - child.payloadStart >= 8) {
        if (spid === undefined) spid = artU32(info, child.payloadStart)
        if (shapeFlags === undefined) shapeFlags = artU32(info, child.payloadStart + 4)
      } else if (child.type === 0xf00b) {
        primary = readOfficeArtProps(info, child)
      } else if (child.type === 0xf122) {
        secondary = readOfficeArtProps(info, child)
      } else if (child.type === 0xf004) {
        parseShape(child, depth + 1)
      }
      pos = child.next
    }
    if (spid === undefined || !primary) return
    const pib = primary.get(0x0104)
    const lineWidthEmu = primary.get(0x01cb)
    if ((pib === undefined || pib === 0) && lineWidthEmu !== undefined) {
      const rawColor = primary.get(0x01c0) ?? 0
      const red = rawColor & 0xff
      const green = (rawColor >> 8) & 0xff
      const blue = (rawColor >> 16) & 0xff
      const color =
        red !== 0 || green !== 0 || blue !== 0
          ? `#${hexByte(red)}${hexByte(green)}${hexByte(blue)}`
          : '#000000'
      shapes.set(spid, {
        behindDoc: (primary.get(0x03bf) ?? 0) !== 0,
        line: {
          widthTwips: Math.max(1, Math.round(lineWidthEmu / 635)),
          color,
          arrow: (primary.get(0x01d5) ?? 0) !== 0,
        },
        ...(shapeFlags !== undefined && shapeFlags & 0x40 ? { flipH: true } : {}),
        ...(shapeFlags !== undefined && shapeFlags & 0x80 ? { flipV: true } : {}),
        hPos: secondary?.get(0x038f),
        hRel: secondary?.get(0x0390),
        vPos: secondary?.get(0x0391),
        vRel: secondary?.get(0x0392),
      })
      return
    }
    if (!secondary || pib === undefined || pib === 0) return
    const cropTop = artFixedFraction(primary.get(0x0100))
    const cropBottom = artFixedFraction(primary.get(0x0101))
    const cropLeft = artFixedFraction(primary.get(0x0102))
    const cropRight = artFixedFraction(primary.get(0x0103))
    if (
      cropTop < 0 ||
      cropBottom < 0 ||
      cropLeft < 0 ||
      cropRight < 0 ||
      cropTop + cropBottom >= 1 ||
      cropLeft + cropRight >= 1
    ) {
      return
    }
    const crop =
      cropTop !== 0 || cropBottom !== 0 || cropLeft !== 0 || cropRight !== 0
        ? { left: cropLeft, right: cropRight, top: cropTop, bottom: cropBottom }
        : undefined
    const rawRotation = artFixedFraction(primary.get(0x0004))
    const rotation = rawRotation === 0 ? undefined : ((rawRotation % 360) + 360) % 360
    shapes.set(spid, {
      pib,
      behindDoc: (primary.get(0x03bf) ?? 0) !== 0,
      ...(crop ? { crop } : {}),
      ...(rotation !== undefined && rotation !== 0 ? { rotation } : {}),
      ...(shapeFlags !== undefined && shapeFlags & 0x40 ? { flipH: true } : {}),
      ...(shapeFlags !== undefined && shapeFlags & 0x80 ? { flipV: true } : {}),
      hPos: secondary.get(0x038f),
      hRel: secondary.get(0x0390),
      vPos: secondary.get(0x0391),
      vRel: secondary.get(0x0392),
      distL: primary.get(0x0384),
      distT: primary.get(0x0385),
      distR: primary.get(0x0386),
      distB: primary.get(0x0387),
    })
  }

  const walkDrawing = (start: number, end: number, depth = 0): void => {
    if (depth > 8) return
    let pos = start
    while (pos + 8 <= end) {
      const record = readOfficeArtRecord(info, pos, end)
      if (!record) break
      if (record.type === 0xf002 || record.type === 0xf003)
        walkDrawing(record.payloadStart, record.payloadEnd, depth + 1)
      else if (record.type === 0xf004) parseShape(record)
      pos = record.next
    }
  }

  let pos = 0
  while (pos + 8 <= info.length) {
    const record = readOfficeArtRecord(info, pos, info.length)
    if (!record) {
      pos += 1
      continue
    }
    if (record.type === 0xf000) {
      let childPos = record.payloadStart
      while (childPos + 8 <= record.payloadEnd) {
        const child = readOfficeArtRecord(info, childPos, record.payloadEnd)
        if (!child) break
        if (child.type === 0xf001) parseBStore(child)
        childPos = child.next
      }
    } else if (record.type === 0xf002) {
      walkDrawing(record.payloadStart, record.payloadEnd)
    }
    pos = record.next
  }
  return { blips, shapes }
}

function optionalTableSlice(
  table: Uint8Array,
  pair: { fc: number; lcb: number } | undefined,
): Uint8Array | undefined {
  if (!pair || pair.lcb === 0 || pair.fc < 0 || pair.fc + pair.lcb > table.length) return undefined
  return table.slice(pair.fc, pair.fc + pair.lcb)
}

function relativeFromCode(code: number | undefined): 'page' | 'margin' | undefined {
  if (code === 0) return 'margin'
  if (code === 1) return 'page'
  return undefined
}

function anchorPosition(
  horizontal: { left: number; pos: number | undefined; rel: 'page' | 'margin' },
  vertical: { top: number; pos: number | undefined; rel: 'page' | 'margin' },
): AnchorPosition | undefined {
  const horizontalAlign = ['left', 'center', 'right'] as const
  const verticalAlign = ['top', 'center', 'bottom'] as const
  let h: AnchorPosition['horizontal']
  if (horizontal.pos === 0) h = { relativeFrom: horizontal.rel, offsetTwips: horizontal.left }
  else if (horizontal.pos !== undefined && horizontal.pos >= 1 && horizontal.pos <= 3) {
    h = { relativeFrom: horizontal.rel, align: horizontalAlign[horizontal.pos - 1] }
  } else return undefined
  let v: AnchorPosition['vertical']
  if (vertical.pos === 0) v = { relativeFrom: vertical.rel, offsetTwips: vertical.top }
  else if (vertical.pos !== undefined && vertical.pos >= 1 && vertical.pos <= 3) {
    v = { relativeFrom: vertical.rel, align: verticalAlign[vertical.pos - 1] }
  } else return undefined
  return { horizontal: h, vertical: v }
}

type LegacyAnchoredPicture = {
  pib: number
  image: OfficeArtImage
  widthTwips: number
  heightTwips: number
  behindDoc: boolean
  crop?: ImageCrop
  rotation?: number
  legacyRotation?: boolean
  flipH?: boolean
  flipV?: boolean
  position: AnchorPosition
  wrap: 'none' | 'topAndBottom' | 'square'
  distanceTopTwips: number
  distanceBottomTwips: number
  distanceLeftTwips: number
  distanceRightTwips: number
}

const DEFAULT_ROTATED_WRAP_DISTANCE_TWIPS = 181

function emuToTwips(value: number | undefined, fallback = 0): number {
  if (value === undefined) return fallback
  return value > 0 ? Math.round(value / 635) : 0
}

function parseLegacyAnchoredPictures(
  word: Uint8Array,
  table: Uint8Array,
  fib: Fib,
  pairIndex: number,
  cpOffset = 0,
): Map<number, LegacyAnchoredPicture> {
  const result = new Map<number, LegacyAnchoredPicture>()
  const spaSlice = optionalTableSlice(table, fib.pairs[pairIndex])
  const dggSlice = optionalTableSlice(table, fib.pairs[50])
  if (!spaSlice || !dggSlice || spaSlice.length < 34 || (spaSlice.length - 4) % 30 !== 0) {
    return result
  }
  const { blips, shapes } = parseOfficeArtDggInfo(dggSlice, word)
  if (blips.size === 0 || shapes.size === 0) return result
  const count = (spaSlice.length - 4) / 30
  const recordBase = 4 * (count + 1)
  for (let index = 0; index < count; index += 1) {
    const cpStart = artU32(spaSlice, index * 4)
    const cpEnd = artU32(spaSlice, (index + 1) * 4)
    const base = recordBase + index * 26
    const spid = artU32(spaSlice, base)
    const left = artI32(spaSlice, base + 4)
    const top = artI32(spaSlice, base + 8)
    const right = artI32(spaSlice, base + 12)
    const bottom = artI32(spaSlice, base + 16)
    const flags = artU16(spaSlice, base + 20)
    if (
      cpStart === undefined ||
      cpEnd === undefined ||
      spid === undefined ||
      left === undefined ||
      top === undefined ||
      right === undefined ||
      bottom === undefined ||
      flags === undefined ||
      cpEnd <= cpStart
    ) {
      continue
    }
    const wrapBits = (flags >> 5) & 7
    const wrap =
      wrapBits === 3
        ? 'none'
        : wrapBits === 1
          ? 'topAndBottom'
          : wrapBits === 0 || wrapBits === 2 || wrapBits === 4
            ? 'square'
            : undefined
    if (!wrap) continue
    const shape = shapes.get(spid)
    if (!shape || shape.pib === undefined) continue
    const image = blips.get(shape.pib)
    if (!image) continue
    const hRel = relativeFromCode(shape.hRel)
    const vRel = relativeFromCode(shape.vRel)
    if (!hRel || !vRel) continue
    const rawWidthTwips = right - left + 1
    const rawHeightTwips = bottom - top + 1
    let widthTwips = rawWidthTwips
    let heightTwips = rawHeightTwips
    if (shape.rotation !== undefined) {
      const radians = (shape.rotation * Math.PI) / 180
      if (Math.abs(Math.sin(radians)) >= Math.abs(Math.cos(radians)) - 1e-9) {
        widthTwips = rawHeightTwips
        heightTwips = rawWidthTwips
      }
    }
    const frameLeft = left + (rawWidthTwips - widthTwips) / 2
    const frameTop = top + (rawHeightTwips - heightTwips) / 2
    const position = anchorPosition(
      { left: frameLeft, pos: shape.hPos, rel: hRel },
      { top: frameTop, pos: shape.vPos, rel: vRel },
    )
    if (!position || widthTwips <= 0 || heightTwips <= 0) continue
    const defaultHorizontalDistance =
      shape.rotation !== undefined ? DEFAULT_ROTATED_WRAP_DISTANCE_TWIPS : 0
    result.set(cpOffset + cpStart, {
      pib: shape.pib,
      image,
      widthTwips,
      heightTwips,
      behindDoc: shape.behindDoc,
      ...(shape.crop ? { crop: shape.crop } : {}),
      ...(shape.rotation !== undefined ? { rotation: shape.rotation, legacyRotation: true } : {}),
      ...(shape.flipH ? { flipH: true } : {}),
      ...(shape.flipV ? { flipV: true } : {}),
      position,
      wrap,
      distanceTopTwips: wrap === 'none' ? 0 : emuToTwips(shape.distT),
      distanceBottomTwips: wrap === 'none' ? 0 : emuToTwips(shape.distB),
      distanceLeftTwips: wrap === 'none' ? 0 : emuToTwips(shape.distL, defaultHorizontalDistance),
      distanceRightTwips: wrap === 'none' ? 0 : emuToTwips(shape.distR, defaultHorizontalDistance),
    })
  }
  return result
}

type LegacyAnchoredLine = {
  xTwips: number
  yTwips: number
  widthTwips: number
  heightTwips: number
  color: string
  strokeWidthTwips: number
  arrowStart?: boolean
  arrowEnd?: boolean
}

function parseLegacyAnchoredLines(
  word: Uint8Array,
  table: Uint8Array,
  fib: Fib,
  pairIndex: number,
  cpOffset = 0,
): Map<number, LegacyAnchoredLine> {
  const result = new Map<number, LegacyAnchoredLine>()
  const spaSlice = optionalTableSlice(table, fib.pairs[pairIndex])
  const dggSlice = optionalTableSlice(table, fib.pairs[50])
  if (!spaSlice || !dggSlice || spaSlice.length < 34 || (spaSlice.length - 4) % 30 !== 0) {
    return result
  }
  const { shapes } = parseOfficeArtDggInfo(dggSlice, word)
  if (shapes.size === 0) return result
  const count = (spaSlice.length - 4) / 30
  const recordBase = 4 * (count + 1)
  for (let index = 0; index < count; index += 1) {
    const cpStart = artU32(spaSlice, index * 4)
    const cpEnd = artU32(spaSlice, (index + 1) * 4)
    const base = recordBase + index * 26
    const spid = artU32(spaSlice, base)
    const left = artI32(spaSlice, base + 4)
    const top = artI32(spaSlice, base + 8)
    const right = artI32(spaSlice, base + 12)
    const bottom = artI32(spaSlice, base + 16)
    if (
      cpStart === undefined ||
      cpEnd === undefined ||
      spid === undefined ||
      left === undefined ||
      top === undefined ||
      right === undefined ||
      bottom === undefined ||
      cpEnd <= cpStart
    ) {
      continue
    }
    const shape = shapes.get(spid)
    if (!shape?.line) continue
    const widthTwips = Math.max(0, right - left)
    const heightTwips = Math.max(0, bottom - top)
    if (widthTwips <= 0 && heightTwips <= 0) continue
    const flipped = shape.flipH === true || shape.flipV === true
    result.set(cpOffset + cpStart, {
      xTwips: left,
      yTwips: top,
      widthTwips,
      heightTwips,
      color: shape.line.color,
      strokeWidthTwips: shape.line.widthTwips,
      ...(shape.line.arrow && flipped ? { arrowStart: true } : {}),
      ...(shape.line.arrow && !flipped ? { arrowEnd: true } : {}),
    })
  }
  return result
}

type LegacyInlineRotatedPicture = {
  pib: number
  image: OfficeArtImage
  widthTwips: number
  heightTwips: number
  crop?: ImageCrop
  rotation?: number
  legacyRotation?: boolean
  flipH?: boolean
  flipV?: boolean
}

function parseLegacyInlineRotatedPictures(
  word: Uint8Array,
  table: Uint8Array,
  fib: Fib,
  pairIndex: number,
  cpOffset = 0,
): Map<number, LegacyInlineRotatedPicture> {
  const result = new Map<number, LegacyInlineRotatedPicture>()
  const spaSlice = optionalTableSlice(table, fib.pairs[pairIndex])
  const dggSlice = optionalTableSlice(table, fib.pairs[50])
  if (!spaSlice || !dggSlice || spaSlice.length < 34 || (spaSlice.length - 4) % 30 !== 0) {
    return result
  }
  const { blips, shapes } = parseOfficeArtDggInfo(dggSlice, word)
  if (blips.size === 0 || shapes.size === 0) return result
  const count = (spaSlice.length - 4) / 30
  const recordBase = 4 * (count + 1)
  for (let index = 0; index < count; index += 1) {
    const cpStart = artU32(spaSlice, index * 4)
    const cpEnd = artU32(spaSlice, (index + 1) * 4)
    const base = recordBase + index * 26
    const spid = artU32(spaSlice, base)
    const left = artI32(spaSlice, base + 4)
    const top = artI32(spaSlice, base + 8)
    const right = artI32(spaSlice, base + 12)
    const bottom = artI32(spaSlice, base + 16)
    const flags = artU16(spaSlice, base + 20)
    if (
      cpStart === undefined ||
      cpEnd === undefined ||
      spid === undefined ||
      left === undefined ||
      top === undefined ||
      right === undefined ||
      bottom === undefined ||
      flags === undefined ||
      cpEnd <= cpStart ||
      (flags & 0x8000) === 0
    ) {
      continue
    }
    const shape = shapes.get(spid)
    if (!shape || shape.pib === undefined || shape.hRel !== 3 || shape.vRel !== 3) continue
    if (shape.rotation === undefined && !shape.flipH && !shape.flipV) continue
    const image = blips.get(shape.pib)
    if (!image) continue
    const rawWidthTwips = right - left + 1
    const rawHeightTwips = bottom - top + 1
    const radians = ((shape.rotation ?? 0) * Math.PI) / 180
    const swapped = Math.abs(Math.sin(radians)) >= Math.abs(Math.cos(radians)) - 1e-9
    const widthTwips = swapped ? rawHeightTwips : rawWidthTwips
    const heightTwips = swapped ? rawWidthTwips : rawHeightTwips
    if (widthTwips <= 0 || heightTwips <= 0) continue
    result.set(cpOffset + cpStart, {
      pib: shape.pib,
      image,
      widthTwips,
      heightTwips,
      ...(shape.crop ? { crop: shape.crop } : {}),
      ...(shape.rotation !== undefined ? { rotation: shape.rotation, legacyRotation: true } : {}),
      ...(shape.flipH ? { flipH: true } : {}),
      ...(shape.flipV ? { flipV: true } : {}),
    })
  }
  return result
}

function decodeCompressed(bytes: Uint8Array): string {
  try {
    return new TextDecoder('windows-1252').decode(bytes)
  } catch {
    return Array.from(bytes, (byte) => String.fromCharCode(byte)).join('')
  }
}

type Piece = {
  cpStart: number
  cpEnd: number
  fcBase: number
  compressed: boolean
}

function readTextStories(
  word: Uint8Array,
  table: Uint8Array,
  fib: Fib,
): { text: string; pieces: Piece[] } {
  const clxSlice = tableSlice(table, fib.pairs[33])
  let pos = 0
  while (pos < clxSlice.length && clxSlice[pos] === 1) {
    if (pos + 3 > clxSlice.length) bad('the piece table is cut short')
    const size = u16(clxSlice, pos + 1)
    pos += 3 + size
  }
  if (pos >= clxSlice.length || clxSlice[pos] !== 2) bad('the piece table is missing')
  if (pos + 5 > clxSlice.length) bad('the piece table is cut short')
  const plcSize = u32(clxSlice, pos + 1)
  const plcStart = pos + 5
  if (plcStart + plcSize > clxSlice.length || plcSize < 4 || (plcSize - 4) % 12 !== 0) {
    bad('the piece table is malformed')
  }
  const count = (plcSize - 4) / 12
  const cps: number[] = []
  for (let index = 0; index <= count; index += 1) {
    cps.push(u32(clxSlice, plcStart + index * 4))
  }
  const pcdStart = plcStart + (count + 1) * 4
  let text = ''
  const pieces: Piece[] = []
  let total = 0
  for (let index = 0; index < count; index += 1) {
    const cpStart = cps[index]
    const cpEnd = cps[index + 1]
    if (cpEnd < cpStart) bad('the piece table character positions go backwards')
    const chars = cpEnd - cpStart
    total += chars
    const pcd = pcdStart + index * 8
    if (pcd + 8 > plcStart + plcSize) bad('the piece table is cut short')
    const rawFc = u32(clxSlice, pcd + 2)
    const compressed = (rawFc & 0x40000000) !== 0
    const fcBase = compressed ? Math.floor((rawFc & 0x3fffffff) / 2) : rawFc & 0x3fffffff
    const bytesNeeded = compressed ? chars : chars * 2
    if (fcBase + bytesNeeded > word.length) bad('a text piece points past the WordDocument stream')
    const pieceBytes = word.slice(fcBase, fcBase + bytesNeeded)
    let pieceText: string
    if (compressed) {
      pieceText = decodeCompressed(pieceBytes)
    } else {
      let decoded = ''
      for (let offset = 0; offset < pieceBytes.length; offset += 2) {
        decoded += String.fromCharCode(pieceBytes[offset] | (pieceBytes[offset + 1] << 8))
      }
      pieceText = decoded
    }
    if (pieceText.length < chars) bad('a text piece is cut short')
    text += pieceText.slice(0, chars)
    pieces.push({ cpStart, cpEnd, fcBase, compressed })
  }
  if (total < fib.ccpText) bad('the piece table does not cover the document text')
  if (text.length < fib.ccpText) bad('the piece table does not cover the document text')
  return { text, pieces }
}

function fcForCp(pieces: Piece[], cp: number): number {
  let low = 0
  let high = pieces.length - 1
  while (low <= high) {
    const mid = (low + high) >> 1
    const piece = pieces[mid]
    if (cp < piece.cpStart) high = mid - 1
    else if (cp >= piece.cpEnd) low = mid + 1
    else {
      return piece.fcBase + (piece.compressed ? cp - piece.cpStart : (cp - piece.cpStart) * 2)
    }
  }
  return pieces[pieces.length - 1]?.fcBase ?? 0
}

type PartialRunProps = {
  familyIndex?: number
  sizePt?: number
  characterStyleIstd?: number
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strike?: boolean
  revision?: 'insertion' | 'deletion'
  revisionAuthor?: number
  pictureLocation?: number
  color?: string
}

type PartialParaProps = {
  align?: Align
  spacingBefore?: number
  spacingAfter?: number
  line?: number
  lineRule?: LineRule
  indentLeft?: number
  indentRight?: number
  firstLine?: number
  pageBreakBefore?: boolean
  keepNext?: boolean
  keepLines?: boolean
  contextualSpacing?: boolean
  tabs?: TabStop[]
}

type LegacyTableCellDef = {
  rgf: number
  widthTwips: number
  borders: CellBorders
}

type LegacyTableCellPadding = {
  first: number
  limit: number
  mask: number
  value: number
}

type LegacyTableCellBorder = {
  first: number
  limit: number
  mask: number
  border: BorderEdge | undefined
}

type LegacyTableCellOverride = {
  verticalMerge?: 'restart' | 'continue' | 'none'
  verticalAlign?: VerticalAlign
  widthTwips?: number
}

type LegacyTableBorders = Partial<
  Record<'top' | 'left' | 'bottom' | 'right' | 'insideH' | 'insideV', BorderEdge>
>

type ParaExtras = {
  listId?: number
  listLevel?: number
  inTable?: boolean
  rowEnd?: boolean
  tableGridTwips?: number[]
  tableStartTwips?: number
  tableDepth?: number
  tableFloating?: boolean
  tableFloatingLeftTwips?: number
  tableFloatingTopTwips?: number
  tableFloatingDistanceLeftTwips?: number
  tableFloatingDistanceRightTwips?: number
  tableFloatingDistanceTopTwips?: number
  tableFloatingDistanceBottomTwips?: number
  tableCells?: LegacyTableCellDef[]
  tableRowHeightTwips?: number
  tableRowHeightRule?: 'atLeast' | 'exact'
  tableRowCantSplit?: boolean
  tableRowHeader?: boolean
  tableAlign?: 'left' | 'center' | 'right'
  tableCellPaddings?: LegacyTableCellPadding[]
  tableShading?: Array<string | undefined>
  tableBorders?: LegacyTableBorders
  tableBorderOverrides?: LegacyTableCellBorder[]
  tableCellOverrides?: Map<number, LegacyTableCellOverride>
  malformedTable?: boolean
}

type SprmHandler = (code: number, operand: Uint8Array) => void

function operandLength(code: number): number | null {
  const spra = (code >> 13) & 7
  if (spra === 0 || spra === 1) return 1
  if (spra === 2 || spra === 4 || spra === 5) return 2
  if (spra === 3) return 4
  if (spra === 7) return 3
  return null
}

function eachSprm(data: Uint8Array, handler: SprmHandler): void {
  let pos = 0
  while (pos + 2 <= data.length) {
    const code = data[pos] | (data[pos + 1] << 8)
    pos += 2
    if (((code >> 13) & 7) === 6) {
      if (code === 0xd608) {
        if (pos + 2 > data.length) return
        const cb = data[pos] | (data[pos + 1] << 8)
        if (cb < 3) return
        const end = pos + 1 + cb
        if (end > data.length) return
        handler(code, data.subarray(pos + 2, end))
        pos = end
        continue
      }
      if (pos >= data.length) return
      const cb = data[pos]
      pos += 1
      if (pos + cb > data.length) return
      handler(code, data.subarray(pos, pos + cb))
      pos += cb
      continue
    }
    const length = operandLength(code)
    if (length === null || pos + length > data.length) return
    handler(code, data.subarray(pos, pos + length))
    pos += length
  }
}

function parseRunSprms(data: Uint8Array, out: PartialRunProps): void {
  let paletteColor: string | undefined
  let explicitColor: string | undefined
  eachSprm(data, (code, operand) => {
    if (code === 0x4a43) {
      out.sizePt = u16(operand, 0) / 2
    } else if (code === 0x4a30) {
      out.characterStyleIstd = u16(operand, 0)
    } else if (code === 0x4a4f || code === 0x4a51 || code === 0x4a50) {
      if (code === 0x4a4f || out.familyIndex === undefined) out.familyIndex = u16(operand, 0)
    } else if (code === 0x0835) {
      out.bold = (operand[0] & 1) !== 0
    } else if (code === 0x0836) {
      out.italic = (operand[0] & 1) !== 0
    } else if (code === 0x0837) {
      out.strike = (operand[0] & 1) !== 0
    } else if (code === 0x2a3e) {
      out.underline = operand[0] !== 0
    } else if ((code === 0x0800 || code === 0x0801) && operand[0] !== 0) {
      out.revision = code === 0x0801 ? 'insertion' : 'deletion'
    } else if (code === 0x4804 || code === 0x4863) {
      out.revisionAuthor = u16(operand, 0)
    } else if (code === 0x6a03) {
      out.pictureLocation = u32(operand, 0)
    } else if (code === 0x2a42) {
      const ico = operand[0]
      paletteColor = ico === 0 ? undefined : ICO_COLORS[ico]
    } else if (code === 0x6870 && operand.length >= 4) {
      if (operand[0] === 0 && operand[1] === 0 && operand[2] === 0) explicitColor = undefined
      else explicitColor = colorFromBytes(operand, 0)
    }
  })
  if (explicitColor !== undefined) out.color = explicitColor
  else if (paletteColor !== undefined) out.color = paletteColor
}

function borderStyleName(type: number): string {
  const names: Record<number, string> = {
    1: 'single',
    2: 'thick',
    3: 'double',
    5: 'hairline',
    6: 'dotted',
    7: 'dashed',
    8: 'dotDash',
    9: 'dotDotDash',
    10: 'triple',
    20: 'wave',
    21: 'doubleWave',
  }
  return names[type] ?? 'single'
}

const ICO_COLORS = [
  '#000000',
  '#000000',
  '#0000ff',
  '#00ffff',
  '#00ff00',
  '#ff00ff',
  '#ff0000',
  '#ffff00',
  '#ffffff',
  '#000080',
  '#008080',
  '#008000',
  '#800080',
  '#800000',
  '#808000',
  '#808080',
  '#c0c0c0',
]

function hexByte(value: number): string {
  return value.toString(16).padStart(2, '0')
}

function colorFromBytes(bytes: Uint8Array, offset: number): string {
  return `#${hexByte(bytes[offset])}${hexByte(bytes[offset + 1])}${hexByte(bytes[offset + 2])}`
}

function parseBorderCode(bytes: Uint8Array, offset: number, wide: boolean): BorderEdge | undefined {
  if (wide) {
    if (offset + 8 > bytes.length) return undefined
    if (
      bytes[offset] === 0xff &&
      bytes[offset + 1] === 0xff &&
      bytes[offset + 2] === 0xff &&
      bytes[offset + 3] === 0xff &&
      bytes[offset + 4] === 0xff &&
      bytes[offset + 5] === 0xff &&
      bytes[offset + 6] === 0xff &&
      bytes[offset + 7] === 0xff
    ) {
      return undefined
    }
    const width = bytes[offset + 4]
    const type = bytes[offset + 5]
    if (width === 0 || type === 0) return undefined
    return {
      style: borderStyleName(type),
      widthEighths: width,
      color: colorFromBytes(bytes, offset),
    }
  }
  if (offset + 4 > bytes.length) return undefined
  const width = bytes[offset]
  const type = bytes[offset + 1]
  const ico = bytes[offset + 2]
  if (width === 0 || type === 0) return undefined
  return {
    style: borderStyleName(type),
    widthEighths: width,
    color: ICO_COLORS[ico] ?? '#000000',
  }
}

function parseShadingColor(bytes: Uint8Array, offset: number, length: number): string | undefined {
  if (length === 10) {
    if (offset + 10 > bytes.length) return undefined
    if (bytes[offset + 4] === 0 && bytes[offset + 5] === 0 && bytes[offset + 6] === 0)
      return undefined
    return `#${hexByte(bytes[offset + 4])}${hexByte(bytes[offset + 5])}${hexByte(bytes[offset + 6])}`
  }
  if (length === 2) {
    if (offset + 2 > bytes.length) return undefined
    const value = bytes[offset] | (bytes[offset + 1] << 8)
    const icoBack = (value >> 5) & 0x1f
    if (icoBack === 0) return undefined
    return ICO_COLORS[icoBack] ?? undefined
  }
  return undefined
}

function parseParagraphSprms(
  data: Uint8Array,
  out: PartialParaProps,
  extras: ParaExtras,
  hugeData?: Uint8Array,
  depth = 0,
): void {
  eachSprm(data, (code, operand) => {
    if (code === 0x6646) {
      if (!hugeData || operand.length < 4 || depth >= 4) return
      const fc = u32(operand, 0)
      if (fc + 2 > hugeData.length) return
      const length = u16(hugeData, fc)
      if (fc + 2 + length > hugeData.length) return
      parseParagraphSprms(
        hugeData.subarray(fc + 2, fc + 2 + length),
        out,
        extras,
        hugeData,
        depth + 1,
      )
      return
    }
    if (code === 0x2403) {
      const value = operand[0]
      out.align = value === 1 ? 'center' : value === 2 ? 'right' : value === 3 ? 'justify' : 'left'
    } else if (code === 0x2407) {
      out.pageBreakBefore = operand[0] !== 0
    } else if (code === 0x2405) {
      out.keepLines = operand[0] !== 0
    } else if (code === 0x2406) {
      out.keepNext = operand[0] !== 0
    } else if (code === 0x246d) {
      out.contextualSpacing = operand[0] !== 0
    } else if (code === 0xc60d) {
      applyLegacyTabChanges(out, operand)
    } else if (code === 0x8460) {
      out.firstLine = i16(operand, 0)
    } else if (code === 0x845e) {
      out.indentLeft = i16(operand, 0)
    } else if (code === 0x845d) {
      out.indentRight = i16(operand, 0)
    } else if (code === 0x6412) {
      const dyaLine = i16(operand, 0)
      const multiple = u16(operand, 2)
      if (multiple !== 0) {
        const percent = Math.floor((dyaLine * 100) / 240)
        out.lineRule = 'auto'
        out.line = percent * 2.4
      } else if (dyaLine < 0) {
        out.lineRule = 'exact'
        out.line = -dyaLine
      } else if (dyaLine > 0) {
        out.lineRule = 'atLeast'
        out.line = dyaLine
      }
    } else if (code === 0xa413) {
      out.spacingBefore = u16(operand, 0)
    } else if (code === 0xa414) {
      out.spacingAfter = u16(operand, 0)
    } else if (code === 0x460b) {
      extras.listId = u16(operand, 0)
    } else if (code === 0x260a) {
      extras.listLevel = operand[0]
    } else if (code === 0x2416) {
      extras.inTable = operand[0] !== 0
    } else if (code === 0x2417) {
      extras.rowEnd = operand[0] !== 0
    } else if (code === 0x3404) {
      extras.tableRowHeader = operand[0] !== 0
    } else if (code === 0x3403 || code === 0x3466) {
      extras.tableRowCantSplit = operand[0] !== 0
    } else if (code === 0x5400 || code === 0x548a) {
      const value = u16(operand, 0)
      extras.tableAlign = value === 1 ? 'center' : value === 2 ? 'right' : 'left'
    } else if (code === 0x9407) {
      const rawHeight = i16(operand, 0)
      if (rawHeight !== 0) {
        extras.tableRowHeightTwips = Math.abs(rawHeight)
        extras.tableRowHeightRule = rawHeight < 0 ? 'exact' : 'atLeast'
      }
    } else if (code === 0x6649) {
      extras.tableDepth = u32(operand, 0)
    } else if (code === 0x360d) {
      extras.tableFloating = true
    } else if (code === 0x3465) {
      if (operand[0] !== 0) extras.tableFloating = true
    } else if (code === 0x940e) {
      extras.tableFloatingLeftTwips = i16(operand, 0)
    } else if (code === 0x940f) {
      extras.tableFloatingTopTwips = i16(operand, 0)
    } else if (code === 0x9410) {
      extras.tableFloatingDistanceLeftTwips = i16(operand, 0)
    } else if (code === 0x9411) {
      extras.tableFloatingDistanceTopTwips = i16(operand, 0)
    } else if (code === 0x941e) {
      extras.tableFloatingDistanceRightTwips = i16(operand, 0)
    } else if (code === 0x941f) {
      extras.tableFloatingDistanceBottomTwips = i16(operand, 0)
    } else if (code === 0xd608) {
      const columnCount = operand[0] ?? 0
      if (columnCount < 1 || columnCount > 63) {
        extras.malformedTable = true
        return
      }
      if (1 + (columnCount + 1) * 2 > operand.length) {
        extras.malformedTable = true
        return
      }
      const boundaries: number[] = []
      for (let index = 0; index <= columnCount; index += 1) {
        boundaries.push(i16(operand, 1 + index * 2))
      }
      const grid: number[] = []
      for (let index = 1; index < boundaries.length; index += 1) {
        grid.push(boundaries[index] - boundaries[index - 1])
      }
      if (grid.every((width) => width > 0)) extras.tableGridTwips = grid
      else extras.malformedTable = true
      if (boundaries.length > 0) extras.tableStartTwips = boundaries[0]
      const cells: LegacyTableCellDef[] = []
      const tcBase = 1 + (columnCount + 1) * 2
      for (let index = 0; index < columnCount; index += 1) {
        const offset = tcBase + index * 20
        if (offset + 20 > operand.length) break
        const width = boundaries[index + 1] - boundaries[index]
        const borders: CellBorders = {}
        const top = parseBorderCode(operand, offset + 4, false)
        const left = parseBorderCode(operand, offset + 8, false)
        const bottom = parseBorderCode(operand, offset + 12, false)
        const right = parseBorderCode(operand, offset + 16, false)
        if (top) borders.top = top
        if (left) borders.left = left
        if (bottom) borders.bottom = bottom
        if (right) borders.right = right
        cells.push({
          rgf: u16(operand, offset),
          widthTwips: width > 0 ? width : u16(operand, offset + 2),
          borders,
        })
      }
      if (cells.length > 0) extras.tableCells = cells
    } else if (code === 0xd634 || code === 0xd638 || code === 0xd632) {
      if (operand.length < 6) return
      const isDefault = code !== 0xd632
      const first = isDefault ? 0 : operand[0]
      const limit = isDefault ? 0xffff : operand[1]
      const mask = operand[2]
      const value = i16(operand, 4)
      if (value >= 0) {
        if (!extras.tableCellPaddings) extras.tableCellPaddings = []
        extras.tableCellPaddings.push({ first, limit, mask, value })
      }
    } else if (code === 0xd605 || code === 0xd613) {
      const wide = code === 0xd613
      const stride = wide ? 8 : 4
      if (operand.length < stride * 6) return
      const sides = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'] as const
      const borders: LegacyTableBorders = { ...(extras.tableBorders ?? {}) }
      for (let index = 0; index < 6; index += 1) {
        const edge = parseBorderCode(operand, index * stride, wide)
        if (edge) borders[sides[index]] = edge
      }
      extras.tableBorders = borders
    } else if (code === 0xd62f) {
      if (operand.length < 11) return
      const border = parseBorderCode(operand, 3, true)
      if (!extras.tableBorderOverrides) extras.tableBorderOverrides = []
      extras.tableBorderOverrides.push({
        first: operand[0],
        limit: operand[1],
        mask: operand[2],
        border,
      })
    } else if (code === 0xd62b || code === 0xd62c || code === 0xd635) {
      if (operand.length < 4) return
      const first = operand[0]
      const limit = operand[1]
      for (let cellIndex = first; cellIndex < limit; cellIndex += 1) {
        const overrides = extras.tableCellOverrides ?? new Map<number, LegacyTableCellOverride>()
        const override = overrides.get(cellIndex) ?? {}
        if (code === 0xd62b) {
          const value = operand[2] & 3
          override.verticalMerge = value === 3 ? 'restart' : value === 1 ? 'continue' : 'none'
        } else if (code === 0xd62c) {
          const value = operand[2]
          override.verticalAlign = value === 1 ? 'center' : value === 2 ? 'bottom' : 'top'
        } else {
          const width = i16(operand, 3)
          if (width > 0) override.widthTwips = width
        }
        overrides.set(cellIndex, override)
        extras.tableCellOverrides = overrides
      }
    } else if (code === 0xd612 || code === 0xd616 || code === 0xd60c) {
      const base = code === 0xd616 ? 21 : code === 0xd60c ? 43 : 0
      const length =
        operand.length > 0 && operand.length % 10 === 0
          ? 10
          : operand.length > 0 && operand.length % 2 === 0
            ? 2
            : 0
      if (length > 0) {
        const count = operand.length / length
        const shading = extras.tableShading ? [...extras.tableShading] : []
        for (let index = 0; index < count; index += 1) {
          shading[base + index] = parseShadingColor(operand, index * length, length)
        }
        extras.tableShading = shading
      }
    }
  })
}

function applyLegacyTabChanges(out: PartialParaProps, operand: Uint8Array): void {
  if (operand.length < 2) return
  const deleteCount = operand[0]!
  const addCount = operand[1]!
  const needed = 2 + deleteCount * 2 + addCount * 3
  if (needed > operand.length) return
  let cursor = 2
  const deleted = new Set<number>()
  for (let index = 0; index < deleteCount; index += 1) {
    deleted.add(u16(operand, cursor))
    cursor += 2
  }
  const positions: number[] = []
  for (let index = 0; index < addCount; index += 1) {
    positions.push(u16(operand, cursor))
    cursor += 2
  }
  const entries: Array<{ kind: TabStop['kind']; leader?: TabStop['leader'] } | undefined> = []
  for (let index = 0; index < addCount; index += 1) {
    const value = operand[cursor]!
    cursor += 1
    const kindCode = value & 7
    const leaderCode = value >> 3
    const kind =
      kindCode === 0
        ? 'left'
        : kindCode === 1
          ? 'center'
          : kindCode === 2
            ? 'right'
            : kindCode === 3
              ? 'decimal'
              : kindCode === 4
                ? 'bar'
                : undefined
    if (!kind || leaderCode > 5) {
      entries.push(undefined)
    } else if (leaderCode === 1) {
      entries.push({ kind, leader: 'dot' })
    } else if (leaderCode === 2) {
      entries.push({ kind, leader: 'hyphen' })
    } else if (leaderCode === 3) {
      entries.push({ kind, leader: 'underscore' })
    } else if (leaderCode === 4) {
      entries.push({ kind, leader: 'heavy' })
    } else if (leaderCode === 5) {
      entries.push({ kind, leader: 'middleDot' })
    } else {
      entries.push({ kind })
    }
  }
  const tabs = (out.tabs ?? []).filter((tab) => !deleted.has(tab.posTwips))
  for (let index = 0; index < addCount; index += 1) {
    const entry = entries[index]
    const posTwips = positions[index]!
    if (!entry) continue
    const existing = tabs.findIndex((tab) => tab.posTwips === posTwips)
    if (existing >= 0) tabs.splice(existing, 1)
    tabs.push({ kind: entry.kind, posTwips, ...(entry.leader ? { leader: entry.leader } : {}) })
  }
  out.tabs = tabs.sort((a, b) => a.posTwips - b.posTwips)
}

function applyCellPadding(margins: CellMargins, mask: number, value: number): void {
  if (mask & 1) margins.top = value
  if (mask & 2) margins.left = value
  if (mask & 4) margins.bottom = value
  if (mask & 8) margins.right = value
}

function parseFontTable(table: Uint8Array, pair: { fc: number; lcb: number }): string[] {
  const slice = tableSlice(table, pair)
  if (slice.length < 4) return []
  const count = u16(slice, 0)
  let pos = 4
  const names: string[] = []
  for (let index = 0; index < count; index += 1) {
    if (pos >= slice.length) break
    const size = slice[pos] + 1
    if (pos + size > slice.length) break
    const record = slice.subarray(pos, pos + size)
    let name = ''
    if (record.length > 42) {
      let cursor = 40
      while (cursor + 1 < record.length && !(record[cursor] === 0 && record[cursor + 1] === 0)) {
        name += String.fromCharCode(record[cursor] | (record[cursor + 1] << 8))
        cursor += 2
      }
    }
    names.push(name)
    pos += size
  }
  return names
}

function parseNormalStyle(
  table: Uint8Array,
  pair: { fc: number; lcb: number },
): { run: PartialRunProps; para: PartialParaProps } {
  const name: PartialRunProps = {}
  const para: PartialParaProps = {}
  const slice = tableSlice(table, pair)
  if (slice.length === 0) return { run: name, para }
  const at = findBytes(slice, Uint8Array.from(NORMAL_NAME))
  if (at < 0) return { run: name, para }
  let pos = at + NORMAL_NAME.length
  const groups: Uint8Array[] = []
  for (let group = 0; group < 2; group += 1) {
    if (pos % 2 !== 0) pos += 1
    if (pos + 2 > slice.length) break
    const length = u16(slice, pos)
    pos += 2
    if (pos + length > slice.length) break
    groups.push(slice.slice(pos, pos + length))
    pos += length
  }
  if (groups[0] && groups[0].length >= 2) {
    parseParagraphSprms(groups[0].subarray(2), para, {})
  }
  if (groups[1]) parseRunSprms(groups[1], name)
  return { run: name, para }
}

type LegacyResolvedStyle = {
  para: PartialParaProps
  run: PartialRunProps
}

function parseLegacyStyleSheet(
  table: Uint8Array,
  pair: { fc: number; lcb: number },
):
  | {
      styles: Map<number, LegacyResolvedStyle>
      characterStyles: Map<number, PartialRunProps>
      characterStyleNames: Map<number, string>
      normalIstd: number
    }
  | undefined {
  const slice = optionalTableSlice(table, pair)
  if (!slice || slice.length < 6) return undefined
  const cbStshi = u16(slice, 0)
  const cstd = u16(slice, 2)
  const cbBase = u16(slice, 4)
  if (cbStshi < 4 || cbBase < 6 || cstd === 0 || 2 + cbStshi > slice.length) return undefined
  const raw = new Map<
    number,
    { name: string; baseIstd: number; para: PartialParaProps; run: PartialRunProps }
  >()
  const rawCharacter = new Map<number, { name: string; baseIstd: number; run: PartialRunProps }>()
  let pos = 2 + cbStshi
  for (let istd = 0; istd < cstd; istd += 1) {
    if (pos + 2 > slice.length) return undefined
    const cbStd = u16(slice, pos)
    pos += 2
    if (cbStd === 0) continue
    if (pos + cbStd > slice.length) return undefined
    const stdStart = pos
    const stdEnd = pos + cbStd
    pos = stdEnd
    if (cbStd < cbBase + 2) return undefined
    const word1 = u16(slice, stdStart + 2)
    const word2 = u16(slice, stdStart + 4)
    const stk = word1 & 0xf
    if (stk !== 1 && stk !== 2) continue
    const baseIstd = (word1 >> 4) & 0xfff
    const cupx = word2 & 0xf
    const nameAt = stdStart + cbBase
    const cch = u16(slice, nameAt)
    const nameEnd = nameAt + 2 + cch * 2 + 2
    if (nameEnd > stdEnd) return undefined
    let name = ''
    for (let index = 0; index < cch; index += 1) {
      name += String.fromCharCode(u16(slice, nameAt + 2 + index * 2))
    }
    let groupPos = nameEnd
    const groups: Uint8Array[] = []
    for (let group = 0; group < cupx; group += 1) {
      if (groupPos % 2 !== 0) groupPos += 1
      if (groupPos + 2 > stdEnd) return undefined
      const length = u16(slice, groupPos)
      groupPos += 2
      if (groupPos + length > stdEnd) return undefined
      if (group < 2) groups.push(slice.slice(groupPos, groupPos + length))
      groupPos += length
    }
    if (stk === 1) {
      const para: PartialParaProps = {}
      const run: PartialRunProps = {}
      if (groups[0] && groups[0].length >= 2) {
        parseParagraphSprms(groups[0].subarray(2), para, {})
      }
      if (groups[1]) parseRunSprms(groups[1], run)
      raw.set(istd, { name, baseIstd, para, run })
    } else {
      const run: PartialRunProps = {}
      if (groups[0]) parseRunSprms(groups[0], run)
      rawCharacter.set(istd, { name, baseIstd, run })
    }
  }
  const styles = new Map<number, LegacyResolvedStyle>()
  const resolve = (
    istd: number,
    trail: Set<number>,
    depth = 0,
  ): LegacyResolvedStyle | undefined => {
    if (depth > 32) return undefined
    const cached = styles.get(istd)
    if (cached) return cached
    const record = raw.get(istd)
    if (!record) return undefined
    if (trail.has(istd)) return undefined
    trail.add(istd)
    const base =
      record.baseIstd !== 0xfff && record.baseIstd !== istd
        ? resolve(record.baseIstd, trail, depth + 1)
        : undefined
    const para: PartialParaProps = {
      ...(base?.para ?? {}),
      ...record.para,
    }
    if (record.para.tabs !== undefined) {
      para.tabs = record.para.tabs.map((tab) => ({ ...tab }))
    }
    const run: PartialRunProps = {
      ...(base?.run ?? {}),
      ...record.run,
    }
    const resolved = { para, run }
    styles.set(istd, resolved)
    trail.delete(istd)
    return resolved
  }
  for (const istd of raw.keys()) resolve(istd, new Set())
  const characterStyles = new Map<number, PartialRunProps>()
  const resolveCharacter = (
    istd: number,
    trail: Set<number>,
    depth = 0,
  ): PartialRunProps | undefined => {
    if (depth > 32) return undefined
    const cached = characterStyles.get(istd)
    if (cached) return cached
    const record = rawCharacter.get(istd)
    if (!record) return undefined
    if (trail.has(istd)) return undefined
    trail.add(istd)
    const base =
      record.baseIstd !== 0xfff && record.baseIstd !== istd
        ? resolveCharacter(record.baseIstd, trail, depth + 1)
        : undefined
    const run: PartialRunProps = {
      ...(base ?? {}),
      ...record.run,
    }
    characterStyles.set(istd, run)
    trail.delete(istd)
    return run
  }
  for (const istd of rawCharacter.keys()) resolveCharacter(istd, new Set())
  const characterStyleNames = new Map<number, string>()
  for (const [istd, record] of rawCharacter) characterStyleNames.set(istd, record.name)
  let normalIstd = 0
  for (const [istd, style] of raw) {
    if (style.name === 'Normal') {
      normalIstd = istd
      break
    }
  }
  return { styles, characterStyles, characterStyleNames, normalIstd }
}

type RunRecord = {
  fcStart: number
  fcEnd: number
}

type ChpxRun = RunRecord & { props: PartialRunProps }
type PapxRun = RunRecord & { props: PartialParaProps; extras: ParaExtras; istd: number }

function plcfPages(table: Uint8Array, pair: { fc: number; lcb: number }): number[] {
  const slice = tableSlice(table, pair)
  if (slice.length < 4 || (slice.length - 4) % 8 !== 0) return []
  const count = (slice.length - 4) / 8
  const pages: number[] = []
  for (let index = 0; index < count; index += 1) {
    pages.push(u32(slice, 4 * (count + 1) + index * 4))
  }
  return pages
}

function parseChpxRuns(
  word: Uint8Array,
  table: Uint8Array,
  pair: { fc: number; lcb: number },
): ChpxRun[] {
  const runs: ChpxRun[] = []
  for (const pageNumber of plcfPages(table, pair)) {
    const pageStart = pageNumber * 512
    if (pageStart < 0 || pageStart + 512 > word.length)
      bad('a formatting page points outside the WordDocument stream')
    const page = word.subarray(pageStart, pageStart + 512)
    const crun = page[511]
    if (crun === 0) continue
    if (4 * (crun + 1) + crun > 511) bad('a character formatting page is malformed')
    for (let index = 0; index < crun; index += 1) {
      const fcStart = u32(page, index * 4)
      const fcEnd = u32(page, (index + 1) * 4)
      const byteOffset = page[4 * (crun + 1) + index]
      const props: PartialRunProps = {}
      if (byteOffset !== 0) {
        const chpx = pageStart + byteOffset * 2
        if (chpx >= pageStart + 512) bad('a character formatting record points outside its page')
        const size = word[chpx]
        if (chpx + 1 + size > pageStart + 512) bad('a character formatting record is cut short')
        parseRunSprms(word.subarray(chpx + 1, chpx + 1 + size), props)
      }
      runs.push({ fcStart, fcEnd, props })
    }
  }
  return runs.sort((a, b) => a.fcStart - b.fcStart)
}

function parsePapxRuns(
  word: Uint8Array,
  table: Uint8Array,
  pair: { fc: number; lcb: number },
  dataStream?: Uint8Array,
): PapxRun[] {
  const runs: PapxRun[] = []
  for (const pageNumber of plcfPages(table, pair)) {
    const pageStart = pageNumber * 512
    if (pageStart < 0 || pageStart + 512 > word.length)
      bad('a formatting page points outside the WordDocument stream')
    const page = word.subarray(pageStart, pageStart + 512)
    const crun = page[511]
    if (crun === 0) continue
    if (4 * (crun + 1) + crun * 13 > 511) bad('a paragraph formatting page is malformed')
    for (let index = 0; index < crun; index += 1) {
      const fcStart = u32(page, index * 4)
      const fcEnd = u32(page, (index + 1) * 4)
      const bxOffset = page[4 * (crun + 1) + index * 13]
      let payload = word.subarray(0, 0)
      if (bxOffset !== 0) {
        const papx = pageStart + bxOffset * 2
        if (papx >= pageStart + 512) bad('a paragraph formatting record points outside its page')
        const cb = word[papx]
        if (cb === 0) {
          if (papx + 2 > pageStart + 512) bad('a paragraph formatting record is cut short')
          const size = word[papx + 1] * 2
          if (papx + 2 + size > pageStart + 512) bad('a paragraph formatting record is cut short')
          payload = word.subarray(papx + 2, papx + 2 + size)
        } else {
          const size = cb * 2 - 1
          if (papx + 1 + size > pageStart + 512) bad('a paragraph formatting record is cut short')
          payload = word.subarray(papx + 1, papx + 1 + size)
        }
      }
      const istd = payload.length >= 2 ? u16(payload, 0) : 0
      const props: PartialParaProps = {}
      const extras: ParaExtras = {}
      if (payload.length > 2) parseParagraphSprms(payload.subarray(2), props, extras, dataStream)
      runs.push({ fcStart, fcEnd, props, extras, istd })
    }
  }
  return runs.sort((a, b) => a.fcStart - b.fcStart)
}

function findRun<T extends RunRecord>(runs: T[], fc: number): number {
  let low = 0
  let high = runs.length - 1
  let candidate = -1
  while (low <= high) {
    const mid = (low + high) >> 1
    if (runs[mid].fcStart <= fc) {
      candidate = mid
      low = mid + 1
    } else {
      high = mid - 1
    }
  }
  if (candidate >= 0 && fc < runs[candidate].fcEnd) return candidate
  return -1
}

const BASE_RUN: RunStyle = {
  family: 'Times New Roman',
  sizePt: 10,
  bold: false,
  italic: false,
  underline: false,
  strike: false,
}

const BASE_PARA: ParagraphProperties = {
  align: 'left',
  spacingBefore: 0,
  spacingAfter: 0,
  line: 240,
  lineRule: 'auto',
  indentLeft: 0,
  indentRight: 0,
  firstLine: 0,
  tabs: [],
  pageBreakBefore: false,
  keepNext: false,
  keepLines: false,
  contextualSpacing: false,
}

function applyRunStyle(base: RunStyle, partial: PartialRunProps, fonts: string[]): RunStyle {
  let family = base.family
  if (partial.familyIndex !== undefined) {
    const found = fonts[partial.familyIndex]
    if (found) family = found
  }
  return {
    family,
    sizePt: partial.sizePt ?? base.sizePt,
    bold: partial.bold ?? base.bold,
    italic: partial.italic ?? base.italic,
    underline: partial.underline ?? base.underline,
    strike: partial.strike ?? base.strike,
    ...(partial.color !== undefined
      ? { color: partial.color }
      : base.color !== undefined
        ? { color: base.color }
        : {}),
  }
}

const REVISION_COLORS = [
  '#0646a2',
  '#579d1c',
  '#692b9d',
  '#c5000b',
  '#008080',
  '#8c8400',
  '#35556b',
  '#d17600',
  '#c69200',
]

function applyRevisionStyle(style: RunStyle, partial: PartialRunProps): RunStyle {
  if (!partial.revision) return style
  const author = Math.max(1, partial.revisionAuthor ?? 1)
  return {
    ...style,
    color: REVISION_COLORS[(author - 1) % REVISION_COLORS.length],
    ...(partial.revision === 'insertion' ? { underline: true } : { strike: true }),
  }
}

function applyParaProps(base: ParagraphProperties, partial: PartialParaProps): ParagraphProperties {
  return {
    ...base,
    ...(partial.align !== undefined ? { align: partial.align } : {}),
    ...(partial.spacingBefore !== undefined ? { spacingBefore: partial.spacingBefore } : {}),
    ...(partial.spacingAfter !== undefined ? { spacingAfter: partial.spacingAfter } : {}),
    ...(partial.line !== undefined ? { line: partial.line } : {}),
    ...(partial.lineRule !== undefined ? { lineRule: partial.lineRule } : {}),
    ...(partial.indentLeft !== undefined ? { indentLeft: partial.indentLeft } : {}),
    ...(partial.indentRight !== undefined ? { indentRight: partial.indentRight } : {}),
    ...(partial.firstLine !== undefined ? { firstLine: partial.firstLine } : {}),
    ...(partial.pageBreakBefore !== undefined ? { pageBreakBefore: partial.pageBreakBefore } : {}),
    ...(partial.keepNext !== undefined ? { keepNext: partial.keepNext } : {}),
    ...(partial.keepLines !== undefined ? { keepLines: partial.keepLines } : {}),
    ...(partial.contextualSpacing !== undefined
      ? { contextualSpacing: partial.contextualSpacing }
      : {}),
    ...(partial.tabs !== undefined ? { tabs: partial.tabs.map((tab) => ({ ...tab })) } : {}),
  }
}

function sameRun(a: RunStyle, b: RunStyle): boolean {
  return (
    a.family === b.family &&
    a.sizePt === b.sizePt &&
    a.bold === b.bold &&
    a.italic === b.italic &&
    a.underline === b.underline &&
    a.underlineStyle === b.underlineStyle &&
    a.underlineThickness === b.underlineThickness &&
    a.underlineWords === b.underlineWords &&
    a.underlineColor === b.underlineColor &&
    a.strike === b.strike &&
    a.strikeStyle === b.strikeStyle &&
    a.color === b.color &&
    a.highlight === b.highlight &&
    a.caps === b.caps &&
    a.language === b.language &&
    a.letterSpacingPt === b.letterSpacingPt &&
    a.characterScale === b.characterScale &&
    a.fitTextTwips === b.fitTextTwips &&
    a.smallCaps === b.smallCaps &&
    a.verticalAlign === b.verticalAlign &&
    a.positionPt === b.positionPt &&
    a.hidden === b.hidden
  )
}

type LegacySectionBreak =
  | 'nextPage'
  | 'continuous'
  | 'nextColumn'
  | 'evenPage'
  | 'oddPage'
  | 'unsupported'

type LegacySection = {
  geometry: PageGeometry
  columns: number
  differentFirstPage: boolean
  pageNumberFormat: NumberFormat
  pageNumberStart?: number
  breakType: LegacySectionBreak
  /** Exclusive body CP where this section ends. */
  endCp: number
}

function defaultPageGeometry(): PageGeometry {
  return {
    widthTwips: 12240,
    heightTwips: 15840,
    marginTop: 1440,
    marginRight: 1440,
    marginBottom: 1440,
    marginLeft: 1440,
    headerDistanceTwips: 720,
    footerDistanceTwips: 720,
  }
}

function legacyPageNumberFormat(code: number): NumberFormat | undefined {
  if (code === 0) return 'decimal'
  if (code === 1) return 'upperRoman'
  if (code === 2) return 'lowerRoman'
  if (code === 3) return 'upperLetter'
  if (code === 4) return 'lowerLetter'
  if (code === 5) return 'ordinal'
  if (code === 6) return 'cardinalText'
  if (code === 7) return 'ordinalText'
  if (code === 18) return 'decimalEnclosedCircle'
  if (code === 22) return 'decimalZero'
  return undefined
}

function parseSections(
  word: Uint8Array,
  table: Uint8Array,
  pair: { fc: number; lcb: number },
  ccpText: number,
): LegacySection[] {
  const fallback = (): LegacySection => ({
    geometry: defaultPageGeometry(),
    columns: 1,
    differentFirstPage: false,
    pageNumberFormat: 'decimal',
    breakType: 'nextPage',
    endCp: ccpText,
  })
  const slice = tableSlice(table, pair)
  if (slice.length < 20) return [fallback()]
  const sectionCount = Math.max(1, Math.floor((slice.length - 4) / 16))
  const sedStart = 4 * (sectionCount + 1)
  if (sedStart + sectionCount * 12 > slice.length) return [fallback()]
  const cps: number[] = []
  for (let index = 0; index <= sectionCount; index += 1) {
    cps.push(u32(slice, index * 4))
  }
  for (let index = 1; index < cps.length; index += 1) {
    if (cps[index] < cps[index - 1]) return [fallback()]
  }
  const sections: LegacySection[] = []
  for (let index = 0; index < sectionCount; index += 1) {
    const geometry = defaultPageGeometry()
    let columns = 1
    let differentFirstPage = false
    let breakType: LegacySectionBreak = 'nextPage'
    let pageNumberStart: number | undefined
    let pageNumberRestart = false
    let pageNumberCode: number | undefined
    const fcSepx = u32(slice, sedStart + index * 12 + 2)
    if (fcSepx !== 0xffffffff && fcSepx + 2 <= word.length) {
      const size = u16(word, fcSepx)
      if (fcSepx + 2 + size <= word.length) {
        const grpprl = word.subarray(fcSepx + 2, fcSepx + 2 + size)
        let breakCode: number | undefined
        eachSprm(grpprl, (code, operand) => {
          if (code === 0xb01f) geometry.widthTwips = u16(operand, 0)
          else if (code === 0xb020) geometry.heightTwips = u16(operand, 0)
          else if (code === 0xb021) geometry.marginLeft = u16(operand, 0)
          else if (code === 0xb022) geometry.marginRight = u16(operand, 0)
          else if (code === 0xb017) geometry.headerDistanceTwips = u16(operand, 0)
          else if (code === 0xb018) geometry.footerDistanceTwips = u16(operand, 0)
          else if (code === 0x9023) geometry.marginTop = u16(operand, 0)
          else if (code === 0x9024) geometry.marginBottom = u16(operand, 0)
          else if (code === 0x500b) columns = u16(operand, 0) + 1
          else if (code === 0x300a) differentFirstPage = operand[0] !== 0
          else if (code === 0x3009) breakCode = operand[0]
          else if (code === 0x3011) pageNumberRestart = operand[0] !== 0
          else if (code === 0x501c) pageNumberStart = u16(operand, 0)
          else if (code === 0x300e) pageNumberCode = operand[0]
        })
        if (
          breakCode === undefined &&
          grpprl.length >= 3 &&
          grpprl[grpprl.length - 3] === 0x09 &&
          grpprl[grpprl.length - 2] === 0x30
        ) {
          breakCode = grpprl[grpprl.length - 1]
        }
        if (breakCode !== undefined) {
          breakType =
            breakCode === 0
              ? 'continuous'
              : breakCode === 1
                ? 'nextPage'
                : breakCode === 2
                  ? 'nextColumn'
                  : breakCode === 3
                    ? 'evenPage'
                    : breakCode === 4
                      ? 'oddPage'
                      : 'unsupported'
        }
      }
    }
    if (pageNumberRestart) {
      pageNumberStart = pageNumberStart && pageNumberStart > 0 ? pageNumberStart : 1
    } else {
      pageNumberStart = undefined
    }
    const pageNumberFormat =
      pageNumberCode === undefined
        ? 'decimal'
        : (legacyPageNumberFormat(pageNumberCode) ?? 'decimal')
    const endCp =
      index === sectionCount - 1 ? ccpText : Math.max(0, Math.min(cps[index + 1], ccpText))
    sections.push({
      geometry,
      columns,
      differentFirstPage,
      pageNumberFormat,
      breakType,
      endCp,
      ...(pageNumberStart !== undefined ? { pageNumberStart } : {}),
    })
  }
  return sections
}

function parseEvenAndOddHeaders(table: Uint8Array, pair: { fc: number; lcb: number }): boolean {
  if (pair.lcb === 0 || pair.fc + pair.lcb > table.length) return false
  return (table[pair.fc] & 1) !== 0
}

type LegacyListFormat = 'bullet' | NumberFormat | 'unsupported'

function legacyListFormat(nfc: number): LegacyListFormat {
  if (nfc === 0x17) return 'bullet'
  if (nfc === 0) return 'decimal'
  if (nfc === 1) return 'upperRoman'
  if (nfc === 2) return 'lowerRoman'
  if (nfc === 3) return 'upperLetter'
  if (nfc === 4) return 'lowerLetter'
  if (nfc === 5) return 'ordinal'
  if (nfc === 6) return 'cardinalText'
  if (nfc === 7) return 'ordinalText'
  return 'decimal'
}

type LegacyListLevel = {
  format: LegacyListFormat
  start: number
  text: string
  placeholderOffsets: number[]
  follow: number
  legal: boolean
  runProps: PartialRunProps
  paraProps: PartialParaProps
}

type LegacyList = {
  levels: Map<number, LegacyListLevel>
  hasOverrides: boolean
}

function parseLegacyLists(
  table: Uint8Array,
  lstPair: { fc: number; lcb: number },
  lfoPair: { fc: number; lcb: number },
): Map<number, LegacyList> {
  const result = new Map<number, LegacyList>()
  const slice = tableSlice(table, lstPair)
  if (slice.length < 2) return result
  const listCount = u16(slice, 0)
  if (2 + listCount * 28 > slice.length) return result
  const listsByLsid = new Map<number, Map<number, LegacyListLevel>>()
  let levelPos = lstPair.fc + lstPair.lcb
  for (let listIndex = 0; listIndex < listCount; listIndex += 1) {
    const offset = 2 + listIndex * 28
    const lsid = u32(slice, offset)
    const flags = slice[offset + 26]
    const levelCount = (flags & 1) !== 0 ? 1 : 9
    const levels = new Map<number, LegacyListLevel>()
    for (let levelIndex = 0; levelIndex < levelCount; levelIndex += 1) {
      if (levelPos + 28 > table.length) break
      const lvlfStart = levelPos
      const start = u32(table, lvlfStart)
      const nfc = table[lvlfStart + 4]
      const legal = (table[lvlfStart + 5] & 0x04) !== 0
      const rgbx = table.subarray(lvlfStart + 6, lvlfStart + 15)
      const follow = table[lvlfStart + 15]
      const cbGrpprlChpx = table[lvlfStart + 24]
      const cbGrpprlPapx = table[lvlfStart + 25]
      let cursor = lvlfStart + 28
      if (cursor + cbGrpprlPapx + cbGrpprlChpx + 2 > table.length) break
      const papx = table.subarray(cursor, cursor + cbGrpprlPapx)
      cursor += cbGrpprlPapx
      const chpx = table.subarray(cursor, cursor + cbGrpprlChpx)
      cursor += cbGrpprlChpx
      const cch = u16(table, cursor)
      cursor += 2
      if (cursor + cch * 2 > table.length) break
      let text = ''
      for (let index = 0; index < cch; index += 1) {
        text += String.fromCharCode(u16(table, cursor + index * 2))
      }
      cursor += cch * 2
      const paraProps: PartialParaProps = {}
      parseParagraphSprms(papx, paraProps, {})
      const runProps: PartialRunProps = {}
      parseRunSprms(chpx, runProps)
      const placeholderOffsets: number[] = []
      for (const value of rgbx) {
        if (value === 0) break
        placeholderOffsets.push(value)
      }
      const format = legacyListFormat(nfc)
      levels.set(levelIndex, {
        format,
        start,
        text,
        placeholderOffsets,
        follow,
        legal,
        runProps,
        paraProps,
      })
      levelPos = cursor
    }
    listsByLsid.set(lsid, levels)
  }

  const lfoSlice = tableSlice(table, lfoPair)
  if (lfoSlice.length < 4) return result
  const lfoMac = u32(lfoSlice, 0)
  const lfoCount = Math.min(lfoMac, Math.floor((lfoSlice.length - 4) / 16))
  for (let index = 0; index < lfoCount; index += 1) {
    const offset = 4 + index * 16
    const lsid = u32(lfoSlice, offset)
    const clfolvl = lfoSlice[offset + 12]
    const levels = listsByLsid.get(lsid) ?? new Map<number, LegacyListLevel>()
    result.set(index + 1, { levels, hasOverrides: clfolvl > 0 })
  }
  return result
}

function legacyBulletFallback(level: LegacyListLevel, fonts: string[]): boolean {
  if (level.format !== 'bullet') return false
  const family =
    level.runProps.familyIndex !== undefined ? fonts[level.runProps.familyIndex] : undefined
  return (
    !level.text.trim() ||
    (family !== undefined && /symbol|wingdings/i.test(family)) ||
    /[\uE000-\uF8FF]/.test(level.text)
  )
}

function legacyLevelSupported(level: LegacyListLevel, fonts: string[]): boolean {
  if (level.format === 'unsupported' || level.follow > 2) return false
  if (level.format === 'bullet') return true
  if (level.runProps.familyIndex !== undefined) {
    const family = fonts[level.runProps.familyIndex]
    if (!family || /symbol|wingdings/i.test(family)) return false
  }
  return true
}

function formatLegacyNumber(value: number, format: LegacyListFormat): string | undefined {
  if (format === 'bullet' || format === 'unsupported') return undefined
  return formatNumber(value, format)
}

function formatLegacyMarker(
  level: LegacyListLevel,
  levels: Map<number, LegacyListLevel>,
  counters: Map<number, number>,
  fonts: string[],
): string | undefined {
  if (level.format === 'bullet') {
    return legacyBulletFallback(level, fonts) ? '\u2022' : level.text
  }
  let marker = ''
  for (let index = 0; index < level.text.length; index += 1) {
    const offset = index + 1
    const character = level.text[index]
    if (level.placeholderOffsets.includes(offset)) {
      const target = character.charCodeAt(0)
      const targetLevel = levels.get(target)
      if (!targetLevel) return undefined
      const value = counters.get(target) ?? targetLevel.start
      const formatted = formatLegacyNumber(value, level.legal ? 'decimal' : targetLevel.format)
      if (formatted === undefined) return undefined
      marker += formatted
    } else {
      if (character.charCodeAt(0) < 0x09) return undefined
      marker += character
    }
  }
  return marker
}

export function readDoc(bytes: Uint8Array): ReadDocument {
  if (bytes.length > LIMITS.fileBytes) overLimit('file byte', LIMITS.fileBytes)
  const compound = openCompoundFile(bytes)
  const word = compound.readStream('WordDocument')
  if (!word) bad('the compound file has no WordDocument stream')
  const fib = readFib(word)
  const table = compound.readStream(fib.tableName)
  if (!table) bad(`the compound file has no ${fib.tableName} stream`)
  const dataStream = compound.readStream('Data')

  const counts = new Map<NoticeKind, number>()
  const note = (kind: NoticeKind, count = 1): void => {
    counts.set(kind, (counts.get(kind) ?? 0) + count)
  }

  const fonts = parseFontTable(table, fib.pairs[15])
  const parsedStyleSheet = parseLegacyStyleSheet(table, fib.pairs[1])
  const styleMap = parsedStyleSheet?.styles ?? new Map<number, LegacyResolvedStyle>()
  const characterStyleMap = parsedStyleSheet?.characterStyles ?? new Map<number, PartialRunProps>()
  const characterStyleNames = parsedStyleSheet?.characterStyleNames ?? new Map<number, string>()
  const normalIstd = parsedStyleSheet?.normalIstd ?? 0
  const normal = styleMap.get(normalIstd) ?? parseNormalStyle(table, fib.pairs[1])
  const normalRun = applyRunStyle(BASE_RUN, normal.run, fonts)
  const normalPara: ParagraphProperties = {
    ...applyParaProps(BASE_PARA, normal.para),
    paragraphStyleId: `legacy-${normalIstd}`,
  }
  const chpxRuns = parseChpxRuns(word, table, fib.pairs[12])
  const papxRuns = parsePapxRuns(word, table, fib.pairs[13], dataStream)
  const lists = parseLegacyLists(table, fib.pairs[73], fib.pairs[74])
  const sections = parseSections(word, table, fib.pairs[6], fib.ccpText)
  const evenAndOddHeaders = parseEvenAndOddHeaders(table, fib.pairs[31])
  if (fib.ccpMcr > 0) note('other')
  const { text: fullText, pieces } = readTextStories(word, table, fib)
  const textboxStart = fib.ccpText + fib.ccpFtn + fib.ccpHdd + fib.ccpMcr + fib.ccpAtn + fib.ccpEdn
  const hasTextboxStory = (start: number, count: number): boolean =>
    count > 0 &&
    start < fullText.length &&
    /[^\s]/.test(fullText.slice(start, Math.min(fullText.length, start + count)))
  if (
    hasTextboxStory(textboxStart, fib.ccpTxbx) ||
    hasTextboxStory(textboxStart + fib.ccpTxbx, fib.ccpHdrTxbx)
  ) {
    note('drawing')
  }
  const text = fullText.slice(0, fib.ccpText)
  const styleBaseRun = (istd: number | undefined): RunStyle => {
    const key = istd ?? normalIstd
    if (key === normalIstd) return normalRun
    const style = styleMap.get(key)
    return style ? applyRunStyle(normalRun, style.run, fonts) : normalRun
  }
  const resolvedStyleParas = new Map<number, ParagraphProperties>()
  const styleBasePara = (istd: number | undefined): ParagraphProperties => {
    const key = istd ?? normalIstd
    if (key === normalIstd) return normalPara
    let base = resolvedStyleParas.get(key)
    if (!base) {
      const style = styleMap.get(key)
      base = style
        ? {
            ...applyParaProps(normalPara, style.para),
            paragraphStyleId: `legacy-${key}`,
          }
        : normalPara
      resolvedStyleParas.set(key, base)
    }
    return base
  }
  const resolvedStyles = new Map<string, RunStyle>()
  const styleAtFc = (fc: number): RunStyle => {
    const papxIndex = findRun(papxRuns, fc)
    const istd = papxIndex >= 0 ? papxRuns[papxIndex].istd : undefined
    const runIndex = findRun(chpxRuns, fc)
    if (runIndex < 0) return styleBaseRun(istd)
    const runProps = chpxRuns[runIndex].props
    const cacheKey = `${runIndex}:${istd ?? normalIstd}`
    let style = resolvedStyles.get(cacheKey)
    if (!style) {
      let base = styleBaseRun(istd)
      const characterStyle =
        runProps.characterStyleIstd !== undefined
          ? characterStyleMap.get(runProps.characterStyleIstd)
          : undefined
      if (characterStyle) base = applyRunStyle(base, characterStyle, fonts)
      style = applyRevisionStyle(applyRunStyle(base, runProps, fonts), runProps)
      resolvedStyles.set(cacheKey, style)
    }
    return style
  }

  const chpxPropsAtFc = (fc: number): PartialRunProps | undefined => {
    const runIndex = findRun(chpxRuns, fc)
    return runIndex >= 0 ? chpxRuns[runIndex].props : undefined
  }
  const legacyParagraphStyle = (
    items: readonly InlineItem[],
    markFc: number,
    directIstd: number | undefined,
  ): RunStyle => {
    if (legacyParagraphHasVisibleFlowContent(items)) return styleBaseRun(directIstd)
    const markProps = chpxPropsAtFc(markFc)
    if (markProps && Object.keys(markProps).length > 0) return styleAtFc(markFc)
    let whitespaceStyle: RunStyle | undefined
    for (const item of items) {
      if (item.kind !== 'text') continue
      if (!whitespaceStyle || item.style.sizePt > whitespaceStyle.sizePt) {
        whitespaceStyle = item.style
      }
    }
    return whitespaceStyle ?? styleAtFc(markFc)
  }
  const noteReferenceKindAtFc = (fc: number): 'footnote' | 'endnote' | 'comment' | undefined => {
    const istd = chpxPropsAtFc(fc)?.characterStyleIstd
    const name = istd === undefined ? undefined : characterStyleNames.get(istd)
    const lower = name?.toLowerCase() ?? ''
    if (lower.includes('footnote')) return 'footnote'
    if (lower.includes('endnote')) return 'endnote'
    if (lower.includes('annotation') || lower.includes('comment')) return 'comment'
    return undefined
  }
  const imageAssets: ImageAsset[] = []
  const imageAssetByLocation = new Map<number, string>()
  const anchoredAssetByPib = new Map<number, string>()
  const anchoredPictures = parseLegacyAnchoredPictures(word, table, fib, 40)
  const anchoredLines = parseLegacyAnchoredLines(word, table, fib, 40)
  const inlineRotatedPictures = parseLegacyInlineRotatedPictures(word, table, fib, 40)
  const headerAnchoredPictures = parseLegacyAnchoredPictures(
    word,
    table,
    fib,
    41,
    fib.ccpText + fib.ccpFtn,
  )
  const headerAnchoredLines = parseLegacyAnchoredLines(
    word,
    table,
    fib,
    41,
    fib.ccpText + fib.ccpFtn,
  )
  const headerInlineRotatedPictures = parseLegacyInlineRotatedPictures(
    word,
    table,
    fib,
    41,
    fib.ccpText + fib.ccpFtn,
  )

  const inlinePictureItem = (fc: number, style: RunStyle): InlineItem | undefined => {
    const location = chpxPropsAtFc(fc)?.pictureLocation
    const picture = location === undefined ? undefined : readLegacyPicture(dataStream, location)
    if (!picture || location === undefined) return undefined
    if (picture.kind === 'wordArt') {
      return {
        kind: 'text',
        text: picture.text,
        style: {
          family: picture.fontFamily ?? 'Arial',
          sizePt: Math.max(1, Math.round((picture.heightTwips / 20 / 1.15) * 100) / 100),
          bold: true,
          italic: false,
          underline: false,
          strike: false,
          ...(picture.color ? { color: picture.color } : {}),
        },
      }
    }
    let assetId = imageAssetByLocation.get(location)
    if (!assetId) {
      assetId = `image-${imageAssets.length + 1}`
      imageAssets.push({ id: assetId, mediaType: picture.mediaType, bytes: picture.bytes })
      imageAssetByLocation.set(location, assetId)
    }
    return {
      kind: 'image',
      assetId,
      widthTwips: picture.widthTwips,
      heightTwips: picture.heightTwips,
      ...(picture.crop ? { crop: picture.crop } : {}),
      ...(picture.flipH ? { flipH: true } : {}),
      ...(picture.flipV ? { flipV: true } : {}),
      style,
    }
  }

  const anchoredLineItem = (
    cp: number,
    style: RunStyle,
    headerStory = false,
  ): InlineItem | undefined => {
    const line = (headerStory ? headerAnchoredLines : anchoredLines).get(cp)
    if (!line) return undefined
    return { kind: 'anchoredLine', ...line, style }
  }

  const anchoredPictureItem = (
    cp: number,
    style: RunStyle,
    allowWrapped: boolean,
    headerStory = false,
  ): InlineItem | undefined => {
    const anchored = (headerStory ? headerAnchoredPictures : anchoredPictures).get(cp)
    if (!anchored || (!allowWrapped && anchored.wrap !== 'none')) return undefined
    let assetId = anchoredAssetByPib.get(anchored.pib)
    if (!assetId) {
      assetId = `image-${imageAssets.length + 1}`
      imageAssets.push({
        id: assetId,
        mediaType: anchored.image.mediaType,
        bytes: anchored.image.bytes,
      })
      anchoredAssetByPib.set(anchored.pib, assetId)
    }
    return {
      kind: 'anchoredImage',
      assetId,
      widthTwips: anchored.widthTwips,
      heightTwips: anchored.heightTwips,
      ...(anchored.crop ? { crop: anchored.crop } : {}),
      ...(anchored.rotation !== undefined
        ? { rotation: anchored.rotation, legacyRotation: true }
        : {}),
      ...(anchored.flipH ? { flipH: true } : {}),
      ...(anchored.flipV ? { flipV: true } : {}),
      style,
      behindDoc: anchored.behindDoc,
      position: anchored.position,
      wrap: anchored.wrap,
      distanceTopTwips: anchored.distanceTopTwips,
      distanceBottomTwips: anchored.distanceBottomTwips,
      distanceLeftTwips: anchored.distanceLeftTwips,
      distanceRightTwips: anchored.distanceRightTwips,
    }
  }

  const inlineRotatedPictureItem = (
    cp: number,
    style: RunStyle,
    pictures: Map<number, LegacyInlineRotatedPicture> = inlineRotatedPictures,
  ): InlineItem | undefined => {
    const rotated = pictures.get(cp)
    if (!rotated) return undefined
    let assetId = anchoredAssetByPib.get(rotated.pib)
    if (!assetId) {
      assetId = `image-${imageAssets.length + 1}`
      imageAssets.push({
        id: assetId,
        mediaType: rotated.image.mediaType,
        bytes: rotated.image.bytes,
      })
      anchoredAssetByPib.set(rotated.pib, assetId)
    }
    return {
      kind: 'image',
      assetId,
      widthTwips: rotated.widthTwips,
      heightTwips: rotated.heightTwips,
      ...(rotated.crop ? { crop: rotated.crop } : {}),
      ...(rotated.rotation !== undefined
        ? { rotation: rotated.rotation, legacyRotation: true }
        : {}),
      ...(rotated.flipH ? { flipH: true } : {}),
      ...(rotated.flipV ? { flipV: true } : {}),
      style,
    }
  }

  const appendText = (target: InlineItem[], character: string, style: RunStyle): void => {
    const last = target[target.length - 1]
    if (last && last.kind === 'text' && sameRun(last.style, style)) {
      last.text += character
    } else {
      target.push({ kind: 'text', text: character, style })
    }
  }

  const applyLegacyListMarker = (
    props: ParagraphProperties,
    items: InlineItem[],
    direct: PapxRun | undefined,
    counters: Map<number, Map<number, number>>,
    reported: Set<number>,
  ): void => {
    const extras = direct?.extras ?? {}
    if (extras.listId === undefined || extras.listId === 0) return
    const listId = extras.listId
    const levelIndex = extras.listLevel ?? 0
    const list = lists.get(listId)
    const level = list?.levels.get(levelIndex)
    if (!list || !level) return
    if (!legacyLevelSupported(level, fonts)) {
      reported.add(listId)
      return
    }
    const nextCounters = new Map(counters.get(listId) ?? [])
    const previous = nextCounters.get(levelIndex)
    nextCounters.set(levelIndex, previous === undefined ? level.start : previous + 1)
    for (const key of Array.from(nextCounters.keys())) {
      if (key > levelIndex) nextCounters.delete(key)
    }
    const marker = formatLegacyMarker(level, list.levels, nextCounters, fonts)
    if (marker === undefined || marker.length === 0) return
    counters.set(listId, nextCounters)
    const markerRunProps =
      legacyBulletFallback(level, fonts) && level.runProps.familyIndex !== undefined
        ? { ...level.runProps, familyIndex: undefined }
        : level.runProps
    const markerStyle = applyRunStyle(styleBaseRun(direct?.istd), markerRunProps, fonts)
    if (level.paraProps.indentLeft !== undefined && direct?.props.indentLeft === undefined) {
      props.indentLeft = level.paraProps.indentLeft
    }
    if (level.paraProps.firstLine !== undefined && direct?.props.firstLine === undefined) {
      props.firstLine = level.paraProps.firstLine
    }
    const tabs = props.tabs.filter(
      (tab) => !(tab.kind === 'left' && Math.abs(tab.posTwips - props.indentLeft) < 0.01),
    )
    tabs.push({ kind: 'left', posTwips: props.indentLeft })
    props.tabs = tabs.sort((a, b) => a.posTwips - b.posTwips)
    if (level.follow === 0) {
      items.unshift(
        { kind: 'text', text: marker, style: markerStyle },
        { kind: 'tab', style: markerStyle },
      )
    } else {
      items.unshift({
        kind: 'text',
        text: level.follow === 1 ? `${marker} ` : marker,
        style: markerStyle,
      })
    }
  }

  const parseHeaderFooterStories = ():
    | Array<{ headers: HeaderFooterSet; footers: HeaderFooterSet }>
    | undefined => {
    if (fib.ccpHdd === 0) {
      return sections.map(() => ({ headers: {}, footers: {} }))
    }
    const hddPair = fib.pairs[11]
    if (hddPair.fc + hddPair.lcb > table.length) return undefined
    const cpCount = 6 * sections.length + 8
    if (hddPair.lcb !== cpCount * 4) return undefined
    const hddSlice = tableSlice(table, hddPair)
    const cps: number[] = []
    for (let index = 0; index < cpCount; index += 1) cps.push(u32(hddSlice, index * 4))
    for (let index = 1; index < cps.length; index += 1) {
      if (cps[index] < cps[index - 1]) return undefined
    }
    const storyStart = fib.ccpText + fib.ccpFtn
    if (storyStart + cps[6 + 6 * sections.length] > fullText.length) return undefined
    const slots: Array<{
      kind: 'header' | 'footer'
      variant: HeaderFooterVariant
      offset: number
    }> = [
      { kind: 'header', variant: 'even', offset: 0 },
      { kind: 'header', variant: 'default', offset: 1 },
      { kind: 'footer', variant: 'even', offset: 2 },
      { kind: 'footer', variant: 'default', offset: 3 },
      { kind: 'header', variant: 'first', offset: 4 },
      { kind: 'footer', variant: 'first', offset: 5 },
    ]
    const parsed = sections.map(() => ({
      headers: {} as HeaderFooterSet,
      footers: {} as HeaderFooterSet,
    }))
    const reportedStoryLists = new Set<number>()
    for (let sectionIndex = 0; sectionIndex < sections.length; sectionIndex += 1) {
      const current = parsed[sectionIndex]
      const previous = sectionIndex > 0 ? parsed[sectionIndex - 1] : undefined
      for (const slot of slots) {
        const interval = 6 + sectionIndex * 6 + slot.offset
        const target = slot.kind === 'header' ? current.headers : current.footers
        if (cps[interval + 1] === cps[interval]) {
          const inherited =
            slot.kind === 'header'
              ? previous?.headers[slot.variant]
              : previous?.footers[slot.variant]
          if (inherited) target[slot.variant] = inherited
          continue
        }
        const start = storyStart + cps[interval]
        const end = storyStart + cps[interval + 1]
        let story = fullText.slice(start, end)
        if (story.endsWith('\r')) story = story.slice(0, -1)
        const paragraphs: Paragraph[] = []
        let paragraphItems: InlineItem[] = []
        let paragraphStartFc: number | undefined
        type FieldFrame = {
          phase: 'instruction' | 'result'
          instruction: string
          resultItems: InlineItem[]
          style: RunStyle
          handledShape?: boolean
        }
        const fields: FieldFrame[] = []
        let skipInlinePicturePlaceholder = false
        const storyListCounters = new Map<number, Map<number, number>>()
        const targetItems = (): InlineItem[] => {
          const top = fields[fields.length - 1]
          return top && top.phase === 'result' ? top.resultItems : paragraphItems
        }
        const flushParagraph = (markFc: number, allowEmpty: boolean): void => {
          const startFc = paragraphStartFc ?? markFc
          const runIndex = findRun(papxRuns, startFc)
          const direct = runIndex >= 0 ? papxRuns[runIndex] : undefined
          const items = paragraphItems
          paragraphItems = []
          paragraphStartFc = undefined
          if (!allowEmpty && items.length === 0) return
          const props = applyParaProps(styleBasePara(direct?.istd), direct?.props ?? {})
          applyLegacyListMarker(props, items, direct, storyListCounters, reportedStoryLists)
          paragraphs.push({
            props,
            style: legacyParagraphStyle(items, markFc, direct?.istd),
            items,
          })
        }
        for (let index = 0; index < story.length; index += 1) {
          const cp = start + index
          const fc = fcForCp(pieces, cp)
          const code = story.charCodeAt(index)
          if (code === 0x13) {
            fields.push({
              phase: 'instruction',
              instruction: '',
              resultItems: [],
              style: styleAtFc(fc),
            })
            continue
          }
          if (code === 0x14) {
            const top = fields[fields.length - 1]
            if (top) top.phase = 'result'
            continue
          }
          if (code === 0x15) {
            const frame = fields.pop()
            if (frame) {
              const token = (frame.instruction.trim().split(/\s+/)[0] ?? '').toUpperCase()
              const fieldTarget = targetItems()
              if (token === 'PAGE' || token === 'NUMPAGES') {
                fieldTarget.push({
                  kind: 'pageField',
                  field: token === 'PAGE' ? 'page' : 'totalPages',
                  style: frame.resultItems[0]?.style ?? frame.style,
                })
              } else if (
                token === 'SHAPE' ? frame.handledShape === true : frame.resultItems.length > 0
              ) {
                fieldTarget.push(...frame.resultItems)
              } else {
                note('fields')
                fieldTarget.push(...frame.resultItems)
              }
            }
            continue
          }
          const topField = fields[fields.length - 1]
          if (topField && topField.phase === 'instruction') {
            if (code >= 0x20) topField.instruction += story[index]
            continue
          }
          if (skipInlinePicturePlaceholder) {
            skipInlinePicturePlaceholder = false
            if (code === 0x01) continue
          }
          if (code === 0x0d) {
            flushParagraph(fc, true)
            continue
          }
          if (code === 0x07) {
            flushParagraph(fc, false)
            continue
          }
          const style = styleAtFc(fc)
          const itemTarget = targetItems()
          if (code === 0x09) {
            if (paragraphStartFc === undefined) paragraphStartFc = fc
            itemTarget.push({ kind: 'tab', style })
            continue
          }
          if (code === 0x0b) {
            if (paragraphStartFc === undefined) paragraphStartFc = fc
            itemTarget.push({ kind: 'break', style })
            continue
          }
          if (code === 0x0c) {
            if (paragraphStartFc === undefined) paragraphStartFc = fc
            itemTarget.push({ kind: 'break', style })
            continue
          }
          if (code === 0x01 || code === 0x08 || code === 0x02) {
            if (code === 0x02) continue
            if (code === 0x08) {
              const rotated = inlineRotatedPictureItem(cp, style, headerInlineRotatedPictures)
              if (rotated) {
                const top = fields[fields.length - 1]
                if (top && top.phase === 'result') top.handledShape = true
                if (paragraphStartFc === undefined) paragraphStartFc = fc
                itemTarget.push(rotated)
                skipInlinePicturePlaceholder = true
                continue
              }
            }
            const picture =
              code === 0x08
                ? anchoredPictureItem(cp, style, true, true)
                : inlinePictureItem(fc, style)
            if (!picture) {
              const line = code === 0x08 ? anchoredLineItem(cp, style, true) : undefined
              if (line) {
                if (paragraphStartFc === undefined) paragraphStartFc = fc
                itemTarget.push(line)
                continue
              }
              if (paragraphStartFc === undefined) paragraphStartFc = fc
              appendText(itemTarget, '[Picture]', style)
              continue
            }
            if (paragraphStartFc === undefined) paragraphStartFc = fc
            itemTarget.push(picture)
            continue
          }
          if (code === 0x05) continue
          if (code === 0x0e) {
            if (paragraphStartFc === undefined) paragraphStartFc = fc
            itemTarget.push({ kind: 'break', style })
            continue
          }
          if (code === 0x1e) {
            if (paragraphStartFc === undefined) paragraphStartFc = fc
            appendText(itemTarget, '-', style)
            continue
          }
          if (code === 0x1f) continue
          if (code < 0x20 && code !== 0x0a) continue
          if (paragraphStartFc === undefined) paragraphStartFc = fc
          appendText(itemTarget, code === 0x0a ? ' ' : story[index], style)
        }
        if (paragraphStartFc !== undefined || paragraphItems.length > 0) {
          const lastFc = fcForCp(pieces, start + Math.max(0, story.length - 1))
          flushParagraph(lastFc, false)
        }
        target[slot.variant] = { paragraphs }
      }
    }
    if (reportedStoryLists.size > 0) note('numbering', reportedStoryLists.size)
    return parsed
  }

  const sectionHeaderFooters = parseHeaderFooterStories()
  if (fib.ccpHdd > 0 && !sectionHeaderFooters) note('headersFooters')

  const sectionBlocks: DocumentBlock[][] = []
  let blocks: DocumentBlock[] = []
  let sectionIndex = 0
  const reportedLists = new Set<number>()
  const listCounters = new Map<number, Map<number, number>>()
  type BodyFieldFrame = {
    phase: 'instruction' | 'result'
    instruction: string
    hasResult: boolean
    handledShape?: boolean
  }
  const bodyFields: BodyFieldFrame[] = []
  const DEFAULT_CELL_MARGINS: CellMargins = { top: 0, right: 108, bottom: 0, left: 108 }
  let paragraphItems: InlineItem[] = []
  let paragraphStartFc: number | undefined
  let tableRows: TableRow[] = []
  let tableGrid: number[] | undefined
  let tableAlignment: Table['alignment'] | undefined
  let tableIndentTwips: number | undefined
  let tableFloating: Table['floating'] | undefined
  let tableMargins: CellMargins = { ...DEFAULT_CELL_MARGINS }
  type RawRowCell = { paragraphs: Paragraph[]; blocks?: DocumentBlock[] }
  let rawRowCells: RawRowCell[] = []
  let pendingCellParagraphs: Paragraph[] = []
  let pendingCellBlocks: DocumentBlock[] = []
  let nestedRowParagraphs: Paragraph[] = []
  let nestedTable: Table | undefined
  let malformedTableNoted = false
  let outerTableDepth: number | undefined

  const rowGridFitsTableGrid = (tableGrid: number[], rowGrid: number[]): boolean => {
    let gridIndex = 0
    for (const width of rowGrid) {
      let accumulated = 0
      while (gridIndex < tableGrid.length && accumulated < width - 5) {
        accumulated += tableGrid[gridIndex] ?? 0
        gridIndex += 1
      }
      if (Math.abs(accumulated - width) > 5) return false
    }
    return gridIndex === tableGrid.length
  }

  const buildRowCells = (
    rawCells: RawRowCell[],
    extras: ParaExtras,
    activeGrid: number[],
    defaultMargins: CellMargins,
    paddings: LegacyTableCellPadding[],
    firstRow: boolean,
  ): TableCell[] => {
    const storedCells = extras.tableCells ?? []
    let gridIndex = 0
    return rawCells.map((raw, index) => {
      const def = storedCells[index]
      const override = extras.tableCellOverrides?.get(index)
      const targetWidth = override?.widthTwips ?? def?.widthTwips ?? activeGrid[gridIndex] ?? 0
      let colSpan = 1
      if (activeGrid.length > 0) {
        colSpan = 0
        let accumulated = 0
        while (gridIndex + colSpan < activeGrid.length) {
          accumulated += activeGrid[gridIndex + colSpan] ?? 0
          colSpan += 1
          if (accumulated >= targetWidth - 5) break
        }
        if (colSpan === 0) colSpan = 1
      }
      const colStart = gridIndex
      gridIndex += colSpan
      const gridWidth = activeGrid
        .slice(colStart, colStart + colSpan)
        .reduce((sum, width) => sum + width, 0)
      const widthTwips = gridWidth > 0 ? gridWidth : targetWidth
      const margins = { ...defaultMargins }
      for (const padding of paddings) {
        if (padding.first === 0 && padding.limit === 0xffff) continue
        if (index >= padding.first && index < padding.limit) {
          applyCellPadding(margins, padding.mask, padding.value)
        }
      }
      const rgf = def?.rgf ?? 0
      const vertBits = (rgf >> 5) & 3
      let vMerge: TableCell['vMerge'] =
        vertBits === 3 ? 'restart' : vertBits === 1 ? 'continue' : 'none'
      if (override?.verticalMerge) vMerge = override.verticalMerge
      const alignBits = (rgf >> 7) & 3
      let verticalAlign: VerticalAlign =
        alignBits === 1 ? 'center' : alignBits === 2 ? 'bottom' : 'top'
      if (override?.verticalAlign) verticalAlign = override.verticalAlign
      const borders: CellBorders = def ? { ...def.borders } : {}
      if (extras.tableBorders) {
        const top = firstRow ? extras.tableBorders.top : extras.tableBorders.insideH
        const bottom = extras.tableBorders.insideH ?? extras.tableBorders.bottom
        const left = colStart === 0 ? extras.tableBorders.left : extras.tableBorders.insideV
        if (top && !borders.top) borders.top = top
        if (bottom && !borders.bottom) borders.bottom = bottom
        if (left && !borders.left) borders.left = left
        const right = extras.tableBorders.insideV ?? extras.tableBorders.right
        if (right && !borders.right) borders.right = right
      }
      for (const borderOverride of extras.tableBorderOverrides ?? []) {
        if (index < borderOverride.first || index >= borderOverride.limit) continue
        if (borderOverride.mask & 1) {
          if (borderOverride.border) borders.top = borderOverride.border
          else delete borders.top
        }
        if (borderOverride.mask & 2) {
          if (borderOverride.border) borders.left = borderOverride.border
          else delete borders.left
        }
        if (borderOverride.mask & 4) {
          if (borderOverride.border) borders.bottom = borderOverride.border
          else delete borders.bottom
        }
        if (borderOverride.mask & 8) {
          if (borderOverride.border) borders.right = borderOverride.border
          else delete borders.right
        }
      }
      const shading = extras.tableShading?.[index]
      // Legacy table rows round their trailing cell spacing one twip short.
      const lastParagraph = raw.paragraphs[raw.paragraphs.length - 1]
      const adjust = (paragraph: Paragraph): Paragraph =>
        paragraph === lastParagraph && paragraph.props.spacingAfter > 0
          ? {
              ...paragraph,
              props: { ...paragraph.props, spacingAfter: paragraph.props.spacingAfter - 1 },
            }
          : paragraph
      const paragraphs = raw.paragraphs.map(adjust)
      const blocks = raw.blocks?.map((block) =>
        block.kind === 'paragraph'
          ? { kind: 'paragraph' as const, paragraph: adjust(block.paragraph) }
          : block,
      )
      return {
        colStart,
        colSpan,
        vMerge,
        widthTwips,
        margins,
        borders,
        ...(shading ? { shading } : {}),
        verticalAlign,
        paragraphs,
        ...(blocks ? { blocks } : {}),
      }
    })
  }

  const resetCellContent = (): void => {
    pendingCellParagraphs = []
    pendingCellBlocks = []
    nestedRowParagraphs = []
    nestedTable = undefined
  }

  const flushTable = (): void => {
    if (tableRows.length > 0) {
      const table: Table = {
        gridTwips: tableGrid ? [...tableGrid] : [],
        rows: tableRows,
        margins: { ...tableMargins },
        ...(tableAlignment ? { alignment: tableAlignment } : {}),
        ...(tableIndentTwips !== undefined ? { indentTwips: tableIndentTwips } : {}),
        ...(tableFloating ? { floating: tableFloating } : {}),
      }
      blocks.push({ kind: 'table', table })
    }
    tableRows = []
    tableGrid = undefined
    tableAlignment = undefined
    tableIndentTwips = undefined
    tableFloating = undefined
    tableMargins = { ...DEFAULT_CELL_MARGINS }
    rawRowCells = []
    resetCellContent()
    outerTableDepth = undefined
  }

  const makeParagraph = (
    markFc: number,
    allowEmpty: boolean,
  ): { paragraph?: Paragraph; extras: ParaExtras } => {
    const startFc = paragraphStartFc ?? markFc
    const runIndex = findRun(papxRuns, startFc)
    const direct = runIndex >= 0 ? papxRuns[runIndex] : undefined
    const extras = direct?.extras ?? {}
    if (extras.malformedTable && !malformedTableNoted) {
      malformedTableNoted = true
      note('table')
    }
    const items = paragraphItems
    paragraphItems = []
    paragraphStartFc = undefined
    if (!allowEmpty && items.length === 0) return { extras }
    let props = applyParaProps(styleBasePara(direct?.istd), direct?.props ?? {})
    const outputItems = items
    applyLegacyListMarker(props, outputItems, direct, listCounters, reportedLists)
    return {
      paragraph: {
        props,
        style: legacyParagraphStyle(outputItems, markFc, direct?.istd),
        items: outputItems,
      },
      extras,
    }
  }

  const nestedTableParagraph = (extras: ParaExtras): boolean => {
    if (!extras.inTable) return false
    const depth = extras.tableDepth ?? 1
    if (outerTableDepth === undefined) outerTableDepth = depth
    return depth > outerTableDepth
  }

  const handleNestedParagraph = (paragraph: Paragraph | undefined, extras: ParaExtras): void => {
    const isRowDef =
      extras.rowEnd === true ||
      extras.tableCells !== undefined ||
      extras.tableGridTwips !== undefined
    if (!isRowDef) {
      if (paragraph && paragraph.items.length > 0) nestedRowParagraphs.push(paragraph)
      return
    }
    if (paragraph && paragraph.items.length > 0) nestedRowParagraphs.push(paragraph)
    const grid = extras.tableGridTwips
    const buffered = nestedRowParagraphs
    nestedRowParagraphs = []
    if (!grid || grid.length === 0) return
    const paddings = extras.tableCellPaddings ?? []
    const defaultMargins: CellMargins = { ...DEFAULT_CELL_MARGINS }
    for (const padding of paddings) {
      if (padding.first === 0 && padding.limit === 0xffff) {
        applyCellPadding(defaultMargins, padding.mask, padding.value)
      }
    }
    const cellCount = extras.tableCells?.length || grid.length
    const groups: Paragraph[][] = []
    if (buffered.length <= cellCount) {
      for (let index = 0; index < cellCount; index += 1) {
        groups.push(buffered[index] ? [buffered[index]] : [])
      }
    } else {
      for (let index = 0; index < cellCount; index += 1) {
        groups.push(index < cellCount - 1 ? [buffered[index]] : buffered.slice(index))
      }
    }
    const firstRow = nestedTable === undefined
    const cells = buildRowCells(
      groups.map((paragraphs) => ({ paragraphs })),
      extras,
      grid,
      defaultMargins,
      paddings,
      firstRow,
    )
    const row: TableRow = {
      cells,
      ...(extras.tableRowHeightTwips !== undefined
        ? {
            storedHeightTwips: extras.tableRowHeightTwips,
            ...(extras.tableRowHeightRule ? { heightRule: extras.tableRowHeightRule } : {}),
          }
        : {}),
      canSplit: extras.tableRowCantSplit !== true,
      isHeader: extras.tableRowHeader ?? false,
    }
    if (firstRow) {
      const table: Table = {
        gridTwips: [...grid],
        rows: [row],
        margins: { ...defaultMargins },
        ...(extras.tableAlign ? { alignment: extras.tableAlign } : {}),
        ...(extras.tableStartTwips !== undefined
          ? { indentTwips: extras.tableStartTwips + defaultMargins.left }
          : {}),
      }
      nestedTable = table
      pendingCellBlocks.push({ kind: 'table', table })
    } else if (nestedTable) {
      nestedTable.rows.push(row)
    }
  }

  const pushBodyParagraph = (markFc: number, allowEmpty: boolean): void => {
    const result = makeParagraph(markFc, allowEmpty)
    if (nestedTableParagraph(result.extras)) {
      handleNestedParagraph(result.paragraph, result.extras)
      return
    }
    if (result.extras.inTable && !result.extras.rowEnd) {
      nestedTable = undefined
      nestedRowParagraphs = []
      if (result.paragraph) {
        pendingCellParagraphs.push(result.paragraph)
        pendingCellBlocks.push({ kind: 'paragraph', paragraph: result.paragraph })
      }
      return
    }
    flushTable()
    if (result.paragraph) blocks.push({ kind: 'paragraph', paragraph: result.paragraph })
  }

  const pushText = (character: string, style: RunStyle): void => {
    appendText(paragraphItems, character, style)
  }

  let unsupportedBodyFields = 0
  let skipInlinePicturePlaceholder = false
  let footnoteReferenceCount = 0
  let endnoteReferenceCount = 0
  for (let cp = 0; cp < text.length; cp += 1) {
    const code = text.charCodeAt(cp)
    const fc = fcForCp(pieces, cp)
    if (code === 0x13) {
      bodyFields.push({
        phase: 'instruction',
        instruction: '',
        hasResult: false,
      })
      continue
    }
    if (code === 0x14) {
      const top = bodyFields[bodyFields.length - 1]
      if (top) top.phase = 'result'
      continue
    }
    if (code === 0x15) {
      const frame = bodyFields.pop()
      if (frame) {
        const token = (frame.instruction.trim().split(/\s+/)[0] ?? '').toUpperCase()
        const supported = token === 'SHAPE' ? frame.handledShape === true : true
        if (!frame.hasResult || !supported) {
          unsupportedBodyFields += 1
        }
        const parent = bodyFields[bodyFields.length - 1]
        if (parent && parent.phase === 'result' && frame.hasResult) parent.hasResult = true
      }
      continue
    }
    const topField = bodyFields[bodyFields.length - 1]
    if (topField && topField.phase === 'instruction') {
      if (code >= 0x20) topField.instruction += text[cp]
      continue
    }
    if (skipInlinePicturePlaceholder) {
      skipInlinePicturePlaceholder = false
      if (code === 0x01) continue
    }
    if (topField) topField.hasResult = true
    if (code === 0x0d) {
      pushBodyParagraph(fc, true)
      continue
    }
    if (code === 0x07) {
      const result = makeParagraph(fc, true)
      const extras = result.extras
      if (nestedTableParagraph(extras)) {
        handleNestedParagraph(result.paragraph, extras)
        continue
      }
      if (extras.rowEnd) {
        const grid = extras.tableGridTwips
        if (grid && grid.length > 0) {
          if (!tableGrid) tableGrid = grid
        }
        if (extras.tableAlign !== undefined && tableAlignment === undefined) {
          tableAlignment = extras.tableAlign
        }
        if (rawRowCells.length > 0) {
          const rowGrid = grid && grid.length > 0 ? grid : (tableGrid ?? [])
          const activeGrid =
            tableGrid && rowGrid.length > 0 && rowGridFitsTableGrid(tableGrid, rowGrid)
              ? tableGrid
              : rowGrid
          const paddings = extras.tableCellPaddings ?? []
          const defaultMargins: CellMargins = { ...DEFAULT_CELL_MARGINS }
          for (const padding of paddings) {
            if (padding.first === 0 && padding.limit === 0xffff) {
              applyCellPadding(defaultMargins, padding.mask, padding.value)
            }
          }
          if (tableRows.length === 0) {
            tableMargins = { ...defaultMargins }
            if (extras.tableStartTwips !== undefined) {
              tableIndentTwips = extras.tableStartTwips + defaultMargins.left
            }
          }
          if (
            tableFloating === undefined &&
            (extras.tableFloating === true || extras.tableFloatingLeftTwips !== undefined)
          ) {
            const rawLeft = extras.tableFloatingLeftTwips ?? 0
            const horizontalAlign =
              rawLeft === -4
                ? 'center'
                : rawLeft === -8 || rawLeft === -16
                  ? 'right'
                  : rawLeft === -12
                    ? 'left'
                    : undefined
            tableFloating = {
              offsetLeftTwips: horizontalAlign ? 0 : rawLeft,
              offsetTopTwips: extras.tableFloatingTopTwips ?? 0,
              distanceLeftTwips: extras.tableFloatingDistanceLeftTwips ?? 0,
              distanceRightTwips: extras.tableFloatingDistanceRightTwips ?? 0,
              distanceTopTwips: extras.tableFloatingDistanceTopTwips ?? 0,
              distanceBottomTwips: extras.tableFloatingDistanceBottomTwips ?? 0,
              ...(horizontalAlign ? { horizontalAlign } : {}),
            }
          }
          const cells = buildRowCells(
            rawRowCells,
            extras,
            activeGrid,
            defaultMargins,
            paddings,
            tableRows.length === 0,
          )
          const sameGrid =
            tableGrid !== undefined &&
            tableGrid.length === activeGrid.length &&
            tableGrid.every((width, index) => width === activeGrid[index])
          const row: TableRow = {
            cells,
            ...(activeGrid.length > 0 && !sameGrid ? { gridTwips: [...activeGrid] } : {}),
            ...(extras.tableRowHeightTwips !== undefined
              ? {
                  storedHeightTwips: extras.tableRowHeightTwips,
                  ...(extras.tableRowHeightRule ? { heightRule: extras.tableRowHeightRule } : {}),
                }
              : {}),
            canSplit: extras.tableRowCantSplit !== true,
            isHeader: extras.tableRowHeader ?? false,
          }
          tableRows.push(row)
          rawRowCells = []
        }
        resetCellContent()
      } else {
        const paragraphs = [...pendingCellParagraphs]
        const blocks = [...pendingCellBlocks]
        if (result.paragraph) {
          paragraphs.push(result.paragraph)
          blocks.push({ kind: 'paragraph', paragraph: result.paragraph })
        }
        const hasTable = blocks.some((block) => block.kind === 'table')
        rawRowCells.push({ paragraphs, ...(hasTable ? { blocks } : {}) })
        resetCellContent()
      }
      continue
    }
    const style = styleAtFc(fc)
    if (code === 0x0b) {
      if (paragraphStartFc === undefined) paragraphStartFc = fc
      paragraphItems.push({ kind: 'break', style })
      continue
    }
    if (code === 0x0c) {
      if (sectionIndex < sections.length - 1 && cp === sections[sectionIndex].endCp - 1) {
        pushBodyParagraph(fc, true)
        flushTable()
        sectionBlocks.push(blocks)
        blocks = []
        sectionIndex += 1
        continue
      }
      if (paragraphStartFc === undefined) paragraphStartFc = fc
      paragraphItems.push({ kind: 'pageBreak', style })
      continue
    }
    if (code === 0x09) {
      if (paragraphStartFc === undefined) paragraphStartFc = fc
      paragraphItems.push({ kind: 'tab', style })
      continue
    }
    if (code === 0x01 || code === 0x08) {
      if (code === 0x08) {
        const rotated = inlineRotatedPictureItem(cp, style)
        if (rotated) {
          const frame = bodyFields[bodyFields.length - 1]
          if (frame && frame.phase === 'result') frame.handledShape = true
          if (paragraphStartFc === undefined) paragraphStartFc = fc
          paragraphItems.push(rotated)
          skipInlinePicturePlaceholder = true
          continue
        }
      }
      const picture =
        code === 0x08 ? anchoredPictureItem(cp, style, true) : inlinePictureItem(fc, style)
      if (!picture) {
        const line = code === 0x08 ? anchoredLineItem(cp, style) : undefined
        if (line) {
          if (paragraphStartFc === undefined) paragraphStartFc = fc
          paragraphItems.push(line)
          continue
        }
        if (paragraphStartFc === undefined) paragraphStartFc = fc
        appendText(paragraphItems, '[Picture]', style)
        continue
      }
      if (paragraphStartFc === undefined) paragraphStartFc = fc
      paragraphItems.push(picture)
      continue
    }
    if (code === 0x02) {
      const kind = noteReferenceKindAtFc(fc)
      if (kind === 'footnote' || kind === 'endnote') {
        if (paragraphStartFc === undefined) paragraphStartFc = fc
        let marker: string
        if (kind === 'footnote') {
          footnoteReferenceCount += 1
          marker = String(footnoteReferenceCount)
        } else {
          endnoteReferenceCount += 1
          marker =
            formatNumber(endnoteReferenceCount, 'lowerRoman') ?? String(endnoteReferenceCount)
        }
        paragraphItems.push({
          kind: 'text',
          text: marker,
          style: { ...style, verticalAlign: 'superscript' },
        })
      }
      continue
    }
    if (code === 0x05) continue
    if (code === 0x0e) {
      if (paragraphStartFc === undefined) paragraphStartFc = fc
      paragraphItems.push({ kind: 'pageBreak', style })
      continue
    }
    if (code === 0x1e) {
      if (paragraphStartFc === undefined) paragraphStartFc = fc
      pushText('-', style)
      continue
    }
    if (code === 0x1f) continue
    if (code < 0x20 && code !== 0x0a) continue
    if (paragraphStartFc === undefined) paragraphStartFc = fc
    pushText(code === 0x0a ? ' ' : text[cp], style)
  }
  if (paragraphStartFc !== undefined || paragraphItems.length > 0) {
    const lastFc = fcForCp(pieces, Math.max(0, text.length - 1))
    pushBodyParagraph(lastFc, false)
  }
  flushTable()
  unsupportedBodyFields += bodyFields.length
  while (sectionBlocks.length < sections.length - 1) sectionBlocks.push([])
  sectionBlocks.push(blocks)
  // shortcut: legacy note stories attach to the last section, split them per section when multi-section legacy note fixtures exist
  const footnotesBySection: Paragraph[][] = sections.map(() => [])
  const appendLegacyNoteStories = (): void => {
    const lastIndex = sectionBlocks.length - 1
    const target = sectionBlocks[lastIndex]
    if (!target) return
    const geometry = sections[lastIndex]?.geometry ?? defaultPageGeometry()
    const textWidth = geometry.widthTwips - geometry.marginLeft - geometry.marginRight
    const separatorIndentRight = Math.max(0, textWidth - 2880)
    const separatorBorder = {
      top: { style: 'single' as const, widthEighths: 4, color: '#000000', spacePt: 4.9 },
    }
    const readStory = (offset: number, count: number): string[][] => {
      if (count <= 0 || offset >= fullText.length) return []
      const end = Math.min(fullText.length, offset + count)
      const notes: string[][] = []
      let current: string[] | undefined
      for (const raw of fullText.slice(offset, end).split('\r')) {
        let hasMarker = false
        let text = ''
        for (const character of raw) {
          const code = character.charCodeAt(0)
          if (code === 0x02 || code === 0x05) hasMarker = true
          else if (code === 0x09) text += ' '
          else if (code >= 0x20) text += character
        }
        const cleaned = text.trim()
        if (hasMarker) {
          current = []
          notes.push(current)
        }
        if (cleaned) {
          if (!current) {
            current = []
            notes.push(current)
          }
          current.push(cleaned)
        }
      }
      return notes.filter((note) => note.length > 0)
    }
    const noteParagraphs = (notes: string[][], kind: 'footnote' | 'endnote'): Paragraph[] => {
      const paragraphs: Paragraph[] = []
      notes.forEach((note, noteIndex) => {
        const ordinal = noteIndex + 1
        const marker =
          kind === 'footnote'
            ? String(ordinal)
            : (formatNumber(ordinal, 'lowerRoman') ?? String(ordinal))
        note.forEach((text, paragraphIndex) => {
          const first = paragraphs.length === 0
          const items: InlineItem[] = []
          if (paragraphIndex === 0) {
            items.push({
              kind: 'text',
              text: marker,
              style: { ...normalRun, verticalAlign: 'superscript' },
            })
          }
          items.push({ kind: 'text', text, style: { ...normalRun } })
          paragraphs.push({
            props: {
              ...normalPara,
              spacingBefore: kind === 'endnote' && first ? -17 : 0,
              spacingAfter: 0,
              ...(first ? { indentRight: separatorIndentRight, borders: separatorBorder } : {}),
            },
            style: { ...normalRun },
            items,
          })
        })
      })
      return paragraphs
    }
    const commentStart = fib.ccpText + fib.ccpFtn + fib.ccpHdd + fib.ccpMcr
    const endnoteStart = commentStart + fib.ccpAtn
    footnotesBySection[lastIndex].push(
      ...noteParagraphs(readStory(fib.ccpText, fib.ccpFtn), 'footnote'),
    )
    for (const paragraph of noteParagraphs(readStory(endnoteStart, fib.ccpEdn), 'endnote')) {
      target.push({ kind: 'paragraph', paragraph })
    }
  }
  appendLegacyNoteStories()
  if (unsupportedBodyFields > 0) note('fields', unsupportedBodyFields)
  if (reportedLists.size > 0) note('numbering', reportedLists.size)

  const document: DocumentModel = {
    sections: sections.map((legacySection, index) => ({
      page: legacySection.geometry,
      blocks: sectionBlocks[index] ?? [],
      headers: sectionHeaderFooters?.[index]?.headers ?? {},
      footers: sectionHeaderFooters?.[index]?.footers ?? {},
      differentFirstPage: legacySection.differentFirstPage,
      pageNumberFormat: legacySection.pageNumberFormat,
      ...(footnotesBySection[index]?.length ? { footnotes: footnotesBySection[index] } : {}),
      ...(legacySection.pageNumberStart !== undefined
        ? { pageNumberStart: legacySection.pageNumberStart }
        : {}),
      ...(index < sections.length - 1
        ? {
            breakAfter:
              legacySection.breakType === 'continuous'
                ? ('continuous' as const)
                : legacySection.breakType === 'evenPage'
                  ? ('evenPage' as const)
                  : legacySection.breakType === 'oddPage'
                    ? ('oddPage' as const)
                    : ('nextPage' as const),
          }
        : {}),
    })),
    evenAndOddHeaders,
    assets: imageAssets,
  }
  const notices: NoticeCount[] = toNotices(counts).map(({ kind, count }) => ({ kind, count }))
  return { document, notices }
}
