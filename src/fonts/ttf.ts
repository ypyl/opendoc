import { DocumentError, refuse } from '../limits'

export type FontKey = { family: string; bold: boolean; italic: boolean }

export type ParsedFont = {
  family: string
  bold: boolean
  italic: boolean
  unitsPerEm: number
  ascender: number
  descender: number
  lineGap: number
  advanceUnits(codePoint: number): number
  widthPt(text: string, sizePt: number): number
  widthTwips(text: string, sizePt: number): number
  ascentTwips(sizePt: number): number
  naturalHeightTwips(sizePt: number): number
}

type Cmap =
  | {
      format: 4
      segments: Array<{
        end: number
        start: number
        delta: number
        rangeOffset: number
        rangeOffsetIndex: number
      }>
      bytes: Uint8Array
    }
  | { format: 12; groups: Array<{ start: number; end: number; glyph: number }> }

const TTF = 0x00010000
const OTTO = 0x4f54544f
const TRUE = 0x74727565

/**
 * Read the metrics and the code point map of a TrueType or OpenType font.
 *
 * shortcut: no kerning, ligatures, GSUB shaping, variable fonts, TTC
 * collections or cmap formats other than 4 and 12; upgrade when a reference
 * fixture mismatches on kerning or a non-Latin document is targeted.
 */
export function parseFont(bytes: Uint8Array, key: FontKey): ParsedFont {
  const label = `The font "${key.family}" could not be read`
  try {
    return parseFontTables(bytes, key, label)
  } catch (error) {
    if (error instanceof DocumentError) throw error
    return refuse(`${label}: the font file is damaged.`)
  }
}

function parseFontTables(bytes: Uint8Array, key: FontKey, label: string): ParsedFont {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  if (bytes.length < 12) refuse(`${label}: the file is too short.`)
  const magic = view.getUint32(0, false)
  if (magic !== TTF && magic !== OTTO && magic !== TRUE)
    refuse(`${label}: it is not a TrueType or OpenType font.`)
  const tableCount = view.getUint16(4, false)
  const tables = new Map<string, { offset: number; length: number }>()
  for (let i = 0; i < tableCount; i += 1) {
    const at = 12 + i * 16
    if (at + 16 > bytes.length) refuse(`${label}: its table directory is cut short.`)
    const tag = String.fromCharCode(bytes[at], bytes[at + 1], bytes[at + 2], bytes[at + 3])
    tables.set(tag, {
      offset: view.getUint32(at + 8, false),
      length: view.getUint32(at + 12, false),
    })
  }
  const table = (tag: string): { offset: number; length: number } => {
    const found = tables.get(tag)
    if (!found || found.offset + found.length > bytes.length)
      refuse(`${label}: its ${tag} table is missing or damaged.`)
    return found
  }

  const head = table('head')
  if (head.length < 20) refuse(`${label}: its head table is cut short.`)
  const unitsPerEm = view.getUint16(head.offset + 18, false)
  if (!unitsPerEm) refuse(`${label}: its units per em is zero.`)

  const hhea = table('hhea')
  if (hhea.length < 36) refuse(`${label}: its hhea table is cut short.`)
  let ascender = view.getInt16(hhea.offset + 4, false)
  let descender = view.getInt16(hhea.offset + 6, false)
  let lineGap = view.getInt16(hhea.offset + 8, false)
  const numberOfHMetrics = view.getUint16(hhea.offset + 34, false)
  if (numberOfHMetrics === 0) refuse(`${label}: it has no horizontal metrics.`)

  // Carlito carries its Calibri-compatible vertical metrics in OS/2 typo
  // values while its hhea holds different numbers, and LibreOffice measures
  // Calibri from the hhea values that equal these typo values. Substitution
  // families that LibreOffice measures from hhea (Times New Roman, Arial,
  // Tahoma and Arial Narrow) keep the hhea values instead.
  const useTypoMetrics = ![
    'arial',
    'arial narrow',
    'courier new',
    'consolas',
    'helvetica',
    'liberation mono',
    'liberation sans',
    'liberation sans narrow',
    'liberation serif',
    'segoe ui',
    'tahoma',
    'times',
    'times new roman',
    'trebuchet ms',
    'verdana',
  ].includes(key.family.toLowerCase())
  if (useTypoMetrics && tables.has('OS/2')) {
    const os2 = table('OS/2')
    if (os2.length >= 78) {
      const typoAscender = view.getInt16(os2.offset + 68, false)
      const typoDescender = view.getInt16(os2.offset + 70, false)
      const typoLineGap = view.getInt16(os2.offset + 72, false)
      if (typoAscender !== 0 || typoDescender !== 0) {
        ascender = typoAscender
        descender = typoDescender
        lineGap = typoLineGap
      }
    }
  }

  const hmtx = table('hmtx')
  const advanceForGlyph = (glyph: number): number => {
    const index = Math.min(glyph, numberOfHMetrics - 1)
    const at = hmtx.offset + index * 4
    if (at + 2 > hmtx.offset + hmtx.length) return 0
    return view.getUint16(at, false)
  }

  const cmap = parseCmap(table('cmap'), bytes, view, label)
  const glyphFor = (codePoint: number): number => {
    if (cmap.format === 4) {
      if (codePoint > 0xffff) return 0
      for (const seg of cmap.segments) {
        if (codePoint < seg.start) break
        if (codePoint > seg.end) continue
        if (seg.rangeOffset === 0) return (codePoint + seg.delta) & 0xffff
        const glyphAt = seg.rangeOffsetIndex + (codePoint - seg.start) * 2 + seg.rangeOffset
        if (glyphAt + 2 > cmap.bytes.length) return 0
        const glyph = ((cmap.bytes[glyphAt] << 8) | cmap.bytes[glyphAt + 1]) & 0xffff
        return glyph === 0 ? 0 : (glyph + seg.delta) & 0xffff
      }
      return 0
    }
    let low = 0
    let high = cmap.groups.length - 1
    while (low <= high) {
      const mid = (low + high) >> 1
      const group = cmap.groups[mid]
      if (codePoint < group.start) high = mid - 1
      else if (codePoint > group.end) low = mid + 1
      else return group.glyph + (codePoint - group.start)
    }
    return 0
  }

  const advanceCache = new Map<number, number>()
  const advanceUnits = (codePoint: number): number => {
    const cached = advanceCache.get(codePoint)
    if (cached !== undefined) return cached
    const advance = advanceForGlyph(glyphFor(codePoint))
    advanceCache.set(codePoint, advance)
    return advance
  }
  const widthUnits = (text: string): number => {
    let total = 0
    for (const char of text) total += advanceUnits(char.codePointAt(0) ?? 0)
    return total
  }

  return {
    family: key.family,
    bold: key.bold,
    italic: key.italic,
    unitsPerEm,
    ascender,
    descender,
    lineGap,
    advanceUnits,
    widthPt(text, sizePt) {
      return (widthUnits(text) * sizePt) / unitsPerEm
    },
    widthTwips(text, sizePt) {
      return (widthUnits(text) * sizePt * 20) / unitsPerEm
    },
    ascentTwips(sizePt) {
      return ((ascender + lineGap) * sizePt * 20) / unitsPerEm
    },
    naturalHeightTwips(sizePt) {
      return ((ascender - descender + lineGap) * sizePt * 20) / unitsPerEm
    },
  }
}

function parseCmap(
  table: { offset: number; length: number },
  bytes: Uint8Array,
  view: DataView,
  label: string,
): Cmap {
  const base = table.offset
  if (table.length < 4) refuse(`${label}: its character map table is cut short.`)
  const count = view.getUint16(base + 2, false)
  let format4At = 0
  let format12At = 0
  for (let i = 0; i < count; i += 1) {
    const record = base + 4 + i * 8
    if (record + 8 > bytes.length) break
    const platform = view.getUint16(record, false)
    const encoding = view.getUint16(record + 2, false)
    const offset = base + view.getUint32(record + 4, false)
    if (offset + 4 > bytes.length) continue
    const format = view.getUint16(offset, false)
    if (format === 12 && (platform === 3 && encoding === 10 ? true : platform === 0)) {
      if (!format12At && platform === 3 && encoding === 10) format12At = offset
      else if (!format12At) format12At = offset
    } else if (format === 4 && (platform === 3 && encoding === 1 ? true : platform === 0)) {
      if (!format4At && platform === 3 && encoding === 1) format4At = offset
      else if (!format4At) format4At = offset
    }
  }
  if (format12At) {
    const nGroups = view.getUint32(format12At + 12, false)
    const groups: Array<{ start: number; end: number; glyph: number }> = []
    for (let i = 0; i < nGroups; i += 1) {
      const at = format12At + 16 + i * 12
      if (at + 12 > bytes.length) break
      groups.push({
        start: view.getUint32(at, false),
        end: view.getUint32(at + 4, false),
        glyph: view.getUint32(at + 8, false),
      })
    }
    return { format: 12, groups }
  }
  if (!format4At) refuse(`${label}: it has no Unicode character map this reader supports.`)
  const at = format4At
  const segCount = view.getUint16(at + 6, false) / 2
  const endCodes = at + 14
  const startCodes = endCodes + segCount * 2 + 2
  const deltas = startCodes + segCount * 2
  const rangeOffsets = deltas + segCount * 2
  if (segCount === 0 || rangeOffsets + segCount * 2 > bytes.length) {
    refuse(`${label}: its character map table is damaged.`)
  }
  const segments = []
  for (let i = 0; i < segCount; i += 1) {
    segments.push({
      end: view.getUint16(endCodes + i * 2, false),
      start: view.getUint16(startCodes + i * 2, false),
      delta: view.getInt16(deltas + i * 2, false),
      rangeOffset: view.getUint16(rangeOffsets + i * 2, false),
      rangeOffsetIndex: rangeOffsets + i * 2,
    })
  }
  return { format: 4, segments, bytes }
}

export type FontSource = { family: string; bold: boolean; italic: boolean; bytes: Uint8Array }

export type FontSet = {
  require(family: string, bold: boolean, italic: boolean): ParsedFont
}

export function createFontSet(sources: FontSource[]): FontSet {
  const fonts = new Map<string, ParsedFont>()
  for (const source of sources) {
    const key = `${source.family.toLowerCase()}|${source.bold ? 'bold' : 'normal'}|${source.italic ? 'italic' : 'normal'}`
    if (!fonts.has(key)) {
      fonts.set(
        key,
        parseFont(source.bytes, {
          family: source.family,
          bold: source.bold,
          italic: source.italic,
        }),
      )
    }
  }
  const families = new Set(sources.map((source) => source.family.toLowerCase()))
  return {
    require(family, bold, italic) {
      const key = `${family.toLowerCase()}|${bold ? 'bold' : 'normal'}|${italic ? 'italic' : 'normal'}`
      const found = fonts.get(key)
      if (found) return found
      if (families.has(family.toLowerCase())) {
        throw new DocumentError(
          `This document uses the font "${family}" in a ${bold ? 'bold ' : ''}${italic ? 'italic ' : ''}style that was not supplied.`,
        )
      }
      throw new DocumentError(`This document uses the font "${family}", which was not supplied.`)
    },
  }
}
