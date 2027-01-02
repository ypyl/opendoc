import { refuse } from '../limits'
import {
  parseXml,
  attr,
  childElements,
  firstChild,
  textContent,
  type XmlElement,
} from '../xml/parse'
import { isZip, readZip, type Zip } from '../zip/zip'
import type {
  Align,
  AnchorPosition,
  BorderEdge,
  CellBorders,
  CellMargins,
  DocumentBlock,
  DocumentModel,
  HeaderFooterSet,
  HorizontalAnchorPosition,
  HeaderFooterVariant,
  ImageAsset,
  ImageCrop,
  ImageMediaType,
  InlineItem,
  LineRule,
  NoticeCount,
  NoticeKind,
  PageBorders,
  PageGeometry,
  Paragraph,
  ParagraphBorderEdge,
  ParagraphBorderStyle,
  ParagraphBorders,
  ParagraphProperties,
  RunStyle,
  RunVerticalAlign,
  Section,
  SectionBreak,
  SectionLineNumbering,
  TabStop,
  Table,
  TableCell,
  TableRow,
  UnderlineStyle,
  VerticalAlign,
  VerticalAnchorPosition,
} from './model'
import { formatNumber, type NumberFormat } from './numberFormat'
import { toNotices } from './notices'

const CFB_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]
const RELATIONSHIP_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const DRAWING_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
const DRAWINGML_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'

type RawRunProps = {
  family?: string
  sizePt?: number
  bold?: boolean
  italic?: boolean
  underline?: boolean
  underlineStyle?: UnderlineStyle
  underlineThickness?: 'heavy'
  underlineWords?: boolean
  underlineColor?: string
  strike?: boolean
  strikeStyle?: 'double'
  color?: string
  highlight?: string
  caps?: boolean
  smallCaps?: boolean
  language?: string
  letterSpacingTwips?: number
  characterScalePercent?: number
  fitTextTwips?: number
  verticalAlign?: RunVerticalAlign
  positionPt?: number
  hidden?: boolean
}

const HIGHLIGHT_COLORS: Record<string, string> = {
  yellow: '#ffff00',
  green: '#00ff00',
  cyan: '#00ffff',
  magenta: '#ff00ff',
  blue: '#0000ff',
  red: '#ff0000',
  darkBlue: '#000080',
  darkCyan: '#008080',
  darkGreen: '#008000',
  darkMagenta: '#800080',
  darkRed: '#800000',
  darkYellow: '#808000',
  gray: '#808080',
  lightGray: '#c0c0c0',
  black: '#000000',
  white: '#ffffff',
}

type RawTabStop = {
  kind: TabStop['kind'] | 'clear'
  posTwips: number
  leader?: TabStop['leader']
}

type RawParaProps = {
  align?: Align
  before?: number
  after?: number
  beforeLines?: number
  afterLines?: number
  line?: number
  lineRule?: LineRule
  left?: number
  leftChars?: number
  right?: number
  rightChars?: number
  firstLine?: number
  firstLineChars?: number
  hangingChars?: number
  tabs?: RawTabStop[]
  pageBreakBefore?: boolean
  keepNext?: boolean
  keepLines?: boolean
  widowControl?: boolean
  suppressLineNumbers?: boolean
  contextualSpacing?: boolean
  shading?: string
  borders?: ParagraphBorders
  numId?: string
  ilvl?: number
}

type RawStyle = {
  id: string
  type: 'paragraph' | 'character' | 'other'
  basedOn?: string
  isDefault: boolean
  pPr: RawParaProps
  rPr: RawRunProps
}

type RawTableStyleProps = {
  shading?: string
  borders?: TableBorders
  margins?: Partial<CellMargins>
  alignment?: Table['alignment']
  indentTwips?: number
  verticalAlign?: VerticalAlign
}

type RawTableStyle = {
  basedOn?: string
  props: RawTableStyleProps
  conditionals: Map<string, RawTableStyleProps>
}

type StyleSheet = {
  paragraphDefault: RawParaProps
  runDefault: RawRunProps
  styles: Map<string, RawStyle>
  tableStyles: Map<string, RawTableStyle>
  defaultParagraphId?: string
  defaultTableStyleId?: string
}

type NumberingFormat =
  | 'bullet'
  | 'decimal'
  | 'decimalZero'
  | 'decimalEnclosedCircle'
  | 'none'
  | 'lowerLetter'
  | 'upperLetter'
  | 'lowerRoman'
  | 'upperRoman'
  | 'ordinal'
  | 'cardinalText'
  | 'ordinalText'

type NumberingPicture = {
  image: EmbeddedImage
  widthTwips?: number
  heightTwips?: number
}

type NumberingLevel = {
  format: NumberingFormat
  text: string
  start: number
  suffix: 'tab' | 'space' | 'nothing'
  justify?: 'left' | 'center' | 'right'
  legal?: boolean
  left?: number
  hanging?: number
  firstLine?: number
  runProps: RawRunProps
  picture?: NumberingPicture
}

type NumberingSheet = {
  byNumId: Map<string, Map<number, NumberingLevel>>
}

type EmbeddedImage = {
  path: string
  bytes: Uint8Array
  mediaType: ImageMediaType
}

type ThemeColors = Record<string, string>

type ThemeFonts = { major?: string; minor?: string; colors?: ThemeColors }

type ParseContext = {
  w: string
  styles: StyleSheet
  themeFonts: ThemeFonts
  numbering: NumberingSheet
  counters: Map<string, Map<number, number>>
  imageRelations: Map<string, EmbeddedImage>
  imageAssets: ImageAsset[]
  imageAssetByPath: Map<string, string>
  revisionAuthors: Map<string, number>
  counts: Map<NoticeKind, number>
  gutterAtTop: boolean
  placeholderParts: Map<string, XmlElement>
  customXmlStores: Map<string, XmlElement>
  sdtFallbackDepth: number
  storyDrawings: boolean
  drawingTextDepth: number
}

const DOCX_REVISION_COLORS = [
  '#c69200',
  '#0646a2',
  '#579d1c',
  '#692b9d',
  '#c5000b',
  '#008080',
  '#8c8400',
  '#35556b',
  '#d17600',
]

type RevisionMark = {
  kind: 'insertion' | 'deletion' | 'moveFrom' | 'moveTo'
  color: string
}

export type ReadDocument = { document: DocumentModel; notices: NoticeCount[] }

function note(context: ParseContext, kind: NoticeKind, count = 1): void {
  context.counts.set(kind, (context.counts.get(kind) ?? 0) + count)
}

function isCompoundFile(bytes: Uint8Array): boolean {
  return bytes.length >= 8 && CFB_MAGIC.every((byte, index) => bytes[index] === byte)
}

function decodeUtf8(bytes: Uint8Array, what: string): string {
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes)
  } catch {
    return refuse(
      `This file is not a readable .docx document: the ${what} is not valid UTF-8 text.`,
    )
  }
}

function toggle(element: XmlElement, ns: string): boolean {
  const value = attr(element, 'val', ns)
  return !(value === '0' || value === 'false' || value === 'off')
}

function themeFontFamily(value: string | undefined, themeFonts: ThemeFonts | undefined) {
  if (value === 'majorAscii' || value === 'majorHAnsi') return themeFonts?.major
  if (value === 'minorAscii' || value === 'minorHAnsi') return themeFonts?.minor
  return undefined
}

const THEME_COLOR_ALIASES: Record<string, string> = {
  dark1: 'dk1',
  light1: 'lt1',
  dark2: 'dk2',
  light2: 'lt2',
  text1: 'dk1',
  background1: 'lt1',
  text2: 'dk2',
  background2: 'lt2',
  hyperlink: 'hlink',
  followedHyperlink: 'folHlink',
}

function themeColorHex(value: string | undefined, themeFonts: ThemeFonts | undefined) {
  if (!value || value === 'none') return undefined
  const key = THEME_COLOR_ALIASES[value] ?? value
  return themeFonts?.colors?.[key]
}

function applyThemeColorModifiers(hex: string, tint?: string, shade?: string): string {
  const channels = [1, 3, 5].map((index) => Number.parseInt(hex.slice(index, index + 2), 16))
  const apply = (
    modifier: string | undefined,
    blend: (channel: number, factor: number) => number,
  ) => {
    if (!modifier || !/^[0-9a-fA-F]{2}$/.test(modifier)) return
    const factor = Number.parseInt(modifier, 16) / 255
    for (let index = 0; index < channels.length; index += 1) {
      channels[index] = blend(channels[index]!, factor)
    }
  }
  apply(shade, (channel, factor) => Math.round(channel * factor))
  apply(tint, (channel, factor) => Math.round(channel * factor + 255 * (1 - factor)))
  return `#${channels
    .map((channel) => Math.max(0, Math.min(255, channel)).toString(16).padStart(2, '0'))
    .join('')}`
}

function parseRunProps(
  element: XmlElement | undefined,
  ns: string,
  themeFonts?: ThemeFonts,
): RawRunProps {
  if (!element) return {}
  const props: RawRunProps = {}
  const fonts = firstChild(element, 'rFonts', ns)
  if (fonts) {
    const family =
      attr(fonts, 'ascii', ns) ??
      attr(fonts, 'hAnsi', ns) ??
      themeFontFamily(attr(fonts, 'asciiTheme', ns), themeFonts) ??
      themeFontFamily(attr(fonts, 'hAnsiTheme', ns), themeFonts)
    if (family) props.family = family
  }
  const size = firstChild(element, 'sz', ns)
  if (size) {
    const halfPoints = Number(attr(size, 'val', ns))
    if (Number.isFinite(halfPoints) && halfPoints > 0) props.sizePt = halfPoints / 2
  }
  const bold = firstChild(element, 'b', ns)
  if (bold) props.bold = toggle(bold, ns)
  const italic = firstChild(element, 'i', ns)
  if (italic) props.italic = toggle(italic, ns)
  const underline = firstChild(element, 'u', ns)
  if (underline) {
    const value = attr(underline, 'val', ns)
    props.underline = value !== 'none'
    props.underlineWords = value === 'words' ? true : undefined
    props.underlineThickness =
      value === 'thick' ||
      value === 'dottedHeavy' ||
      value === 'dashedHeavy' ||
      value === 'dashLongHeavy' ||
      value === 'wavyHeavy'
        ? 'heavy'
        : undefined
    props.underlineStyle =
      value === 'double'
        ? 'double'
        : value === 'dotted' || value === 'dottedHeavy'
          ? 'dotted'
          : value === 'dash' ||
              value === 'dashedHeavy' ||
              value === 'dashLong' ||
              value === 'dashLongHeavy'
            ? 'dashed'
            : value === 'wave' || value === 'wavyHeavy' || value === 'wavyDouble'
              ? 'wavy'
              : undefined
    const color = attr(underline, 'color', ns)
    const themeBase = themeColorHex(attr(underline, 'themeColor', ns), themeFonts)
    const themeColor = themeBase
      ? applyThemeColorModifiers(
          themeBase,
          attr(underline, 'themeTint', ns),
          attr(underline, 'themeShade', ns),
        )
      : undefined
    const underlineFill = findDescendant(element, 'uFill')
    const fillColor = underlineFill ? underlineFillColor(underlineFill, themeFonts) : undefined
    props.underlineColor =
      value !== 'none'
        ? (fillColor ??
          themeColor ??
          (color && /^[0-9a-fA-F]{6}$/.test(color) ? `#${color.toLowerCase()}` : undefined))
        : undefined
  }
  const strike = firstChild(element, 'strike', ns)
  if (strike) props.strike = toggle(strike, ns)
  const dstrike = firstChild(element, 'dstrike', ns)
  if (dstrike) {
    if (toggle(dstrike, ns)) {
      props.strike = true
      props.strikeStyle = 'double'
    } else {
      props.strikeStyle = undefined
    }
  }
  const color = firstChild(element, 'color', ns)
  if (color) {
    const value = attr(color, 'val', ns)
    if (value === 'auto') props.color = undefined
    else if (value && /^[0-9a-fA-F]{6}$/.test(value)) props.color = `#${value.toLowerCase()}`
  }
  const highlight = firstChild(element, 'highlight', ns)
  if (highlight) {
    const value = attr(highlight, 'val', ns)
    props.highlight = value && value !== 'none' ? HIGHLIGHT_COLORS[value] : undefined
  }
  const shading = firstChild(element, 'shd', ns)
  if (shading) {
    const kind = attr(shading, 'val', ns)
    const fill = attr(shading, 'fill', ns)
    const supported = kind === undefined || kind === 'clear' || kind === 'solid'
    props.highlight =
      supported && fill && /^[0-9a-fA-F]{6}$/.test(fill) ? `#${fill.toLowerCase()}` : undefined
  }
  const caps = firstChild(element, 'caps', ns)
  if (caps) props.caps = toggle(caps, ns)
  const smallCaps = firstChild(element, 'smallCaps', ns)
  if (smallCaps) props.smallCaps = toggle(smallCaps, ns)
  const language = firstChild(element, 'lang', ns)
  if (language) {
    const value = attr(language, 'val', ns)?.trim()
    if (value && value !== 'none') props.language = value
  }
  const spacing = firstChild(element, 'spacing', ns)
  if (spacing) {
    const raw = attr(spacing, 'val', ns)
    const value = raw === undefined ? NaN : Number(raw)
    props.letterSpacingTwips = Number.isFinite(value) ? value : undefined
  }
  const characterScale = firstChild(element, 'w', ns)
  if (characterScale) {
    const raw = attr(characterScale, 'val', ns)
    const value = raw === undefined ? NaN : Number(raw)
    props.characterScalePercent = Number.isFinite(value) ? value : undefined
  }
  const fitText = firstChild(element, 'fitText', ns)
  if (fitText) {
    const raw = attr(fitText, 'val', ns)
    const value = raw === undefined ? NaN : Number(raw)
    props.fitTextTwips = Number.isFinite(value) && value > 0 ? value : undefined
  }
  const vertAlign = firstChild(element, 'vertAlign', ns)
  if (vertAlign) {
    const value = attr(vertAlign, 'val', ns)
    if (value === 'superscript' || value === 'subscript') props.verticalAlign = value
    else if (value === 'baseline') props.verticalAlign = undefined
  }
  const position = firstChild(element, 'position', ns)
  if (position) {
    const raw = attr(position, 'val', ns)
    const value = raw === undefined ? NaN : Number(raw)
    if (Number.isFinite(value)) props.positionPt = value === 0 ? undefined : value / 2
  }
  const vanish = firstChild(element, 'vanish', ns)
  if (vanish) props.hidden = toggle(vanish, ns)
  return props
}

const SYMBOL_RUN_FALLBACK = '\u25A1'

const SYMBOL_GLYPHS: Record<number, string> = {
  0x21: '!',
  0x22: '\u2200',
  0x23: '#',
  0x24: '\u2203',
  0x25: '%',
  0x26: '&',
  0x27: '\u220B',
  0x28: '(',
  0x29: ')',
  0x2a: '\u2217',
  0x2b: '+',
  0x2c: ',',
  0x2d: '\u2212',
  0x2e: '.',
  0x2f: '/',
  0x40: '\u2245',
  0x41: '\u0391',
  0x42: '\u0392',
  0x43: '\u03A7',
  0x44: '\u0394',
  0x45: '\u0395',
  0x46: '\u03A6',
  0x47: '\u0393',
  0x48: '\u0397',
  0x49: '\u0399',
  0x4a: '\u03D1',
  0x4b: '\u039A',
  0x4c: '\u039B',
  0x4d: '\u039C',
  0x4e: '\u039D',
  0x4f: '\u039F',
  0x50: '\u03A0',
  0x51: '\u0398',
  0x52: '\u03A1',
  0x53: '\u03A3',
  0x54: '\u03A4',
  0x55: '\u03A5',
  0x56: '\u03C2',
  0x57: '\u03A9',
  0x58: '\u039E',
  0x59: '\u03A8',
  0x5a: '\u0396',
  0x5c: '\u2234',
  0x5e: '\u22A5',
  0x61: '\u03B1',
  0x62: '\u03B2',
  0x63: '\u03C7',
  0x64: '\u03B4',
  0x65: '\u03B5',
  0x66: '\u03C6',
  0x67: '\u03B3',
  0x68: '\u03B7',
  0x69: '\u03B9',
  0x6a: '\u03D5',
  0x6b: '\u03BA',
  0x6c: '\u03BB',
  0x6d: '\u03BC',
  0x6e: '\u03BD',
  0x6f: '\u03BF',
  0x70: '\u03C0',
  0x71: '\u03B8',
  0x72: '\u03C1',
  0x73: '\u03C3',
  0x74: '\u03C4',
  0x75: '\u03C5',
  0x76: '\u03D6',
  0x77: '\u03C9',
  0x78: '\u03BE',
  0x79: '\u03C8',
  0x7a: '\u03B6',
  0x7e: '\u223C',
  0xa3: '\u2264',
  0xa5: '\u221E',
  0xb0: '\u00B0',
  0xb1: '\u00B1',
  0xb2: '\u2033',
  0xb3: '\u2265',
  0xb4: '\u00D7',
  0xb5: '\u221D',
  0xb6: '\u2202',
  0xb7: '\u2022',
  0xb8: '\u00F7',
  0xb9: '\u2260',
  0xba: '\u2261',
  0xbb: '\u2248',
  0xbc: '\u2026',
  0xbf: '\u2195',
  0xc0: '\u2190',
  0xc1: '\u2191',
  0xc2: '\u2192',
  0xc3: '\u2193',
  0xc4: '\u2194',
  0xd0: '\u2220',
  0xd1: '\u2207',
  0xd2: '\u00AE',
  0xd3: '\u00A9',
  0xd4: '\u2122',
  0xd5: '\u220F',
  0xd6: '\u221A',
  0xd7: '\u22C5',
  0xd8: '\u00AC',
  0xd9: '\u2227',
  0xda: '\u2228',
  0xdb: '\u21D4',
  0xdc: '\u21D0',
  0xdd: '\u21D1',
  0xde: '\u21D2',
  0xdf: '\u21D3',
  0xe0: '\u25CA',
}

const WINGDINGS_GLYPHS: Record<number, string> = {
  0x6c: '\u25CF',
  0x6e: '\u25A0',
  0x6f: '\u25A1',
  0x70: '\u2751',
  0x71: '\u2752',
  0x76: '\u2756',
  0xa7: '\u25AA',
  0xa8: '\u25AB',
  0xd8: '\u27A2',
  0xfc: '\u2713',
}

function symbolRunText(font: string | undefined, raw: string | undefined): string | undefined {
  if (!raw) return undefined
  const parsed = Number.parseInt(raw.trim(), 16)
  if (!Number.isFinite(parsed) || parsed <= 0) return undefined
  const code =
    parsed >= 0xf000 && parsed <= 0xf0ff ? parsed - 0xf000 : parsed <= 0xff ? parsed : undefined
  if (code === undefined) return SYMBOL_RUN_FALLBACK
  const family = (font ?? '').trim().toLowerCase()
  if (family.startsWith('symbol')) return SYMBOL_GLYPHS[code] ?? SYMBOL_RUN_FALLBACK
  if (family.startsWith('wingdings') || family.startsWith('webdings'))
    return WINGDINGS_GLYPHS[code] ?? SYMBOL_RUN_FALLBACK
  return SYMBOL_RUN_FALLBACK
}

const SHADING_PATTERN_DENSITY: Record<string, number> = {
  pct5: 0.05,
  pct10: 0.1,
  pct12: 0.125,
  pct15: 0.15,
  pct20: 0.2,
  pct25: 0.25,
  pct30: 0.3,
  pct35: 0.35,
  pct37: 0.375,
  pct40: 0.4,
  pct45: 0.45,
  pct50: 0.5,
  pct55: 0.55,
  pct60: 0.6,
  pct62: 0.625,
  pct65: 0.65,
  pct70: 0.7,
  pct75: 0.75,
  pct80: 0.8,
  pct85: 0.85,
  pct87: 0.875,
  pct90: 0.9,
  pct95: 0.95,
}

function blendShadingColors(foreground: string, background: string, density: number): string {
  const channels = [1, 3, 5].map((index) => {
    const fg = Number.parseInt(foreground.slice(index, index + 2), 16)
    const bg = Number.parseInt(background.slice(index, index + 2), 16)
    return Math.max(0, Math.min(255, Math.round(fg * density + bg * (1 - density))))
  })
  return `#${channels.map((channel) => channel.toString(16).padStart(2, '0')).join('')}`
}

function averageShadingColors(colors: string[]): string | undefined {
  if (colors.length === 0) return undefined
  const channels = [1, 3, 5].map((index) =>
    Math.round(
      colors.reduce((sum, color) => sum + Number.parseInt(color.slice(index, index + 2), 16), 0) /
        colors.length,
    ),
  )
  return `#${channels.map((channel) => channel.toString(16).padStart(2, '0')).join('')}`
}

function gradientFillColors(element: XmlElement, colors: string[] = []): string[] {
  for (const child of childElements(element)) {
    if (child.local.toLowerCase() === 'gradfill') {
      const collectStops = (stopParent: XmlElement): void => {
        for (const stopChild of childElements(stopParent)) {
          const local = stopChild.local.toLowerCase()
          if (local === 'srgbclr' || local === 'sysclr') {
            const value = local === 'srgbclr' ? attr(stopChild, 'val') : attr(stopChild, 'lastClr')
            if (value && /^[0-9a-fA-F]{6}$/.test(value)) colors.push(`#${value.toLowerCase()}`)
          }
          collectStops(stopChild)
        }
      }
      collectStops(child)
    } else {
      gradientFillColors(child, colors)
    }
  }
  return colors
}

function gradientShadingColor(element: XmlElement): string | undefined {
  return averageShadingColors(gradientFillColors(element))
}

function drawingFillColors(
  element: XmlElement,
  themeFonts: ThemeFonts | undefined,
  colors: string[] = [],
): string[] {
  for (const child of childElements(element)) {
    const local = child.local.toLowerCase()
    if (local === 'srgbclr') {
      const val = attr(child, 'val')
      if (val && /^[0-9a-fA-F]{6}$/.test(val)) colors.push(`#${val.toLowerCase()}`)
    } else if (local === 'sysclr') {
      const val = attr(child, 'lastClr')
      if (val && /^[0-9a-fA-F]{6}$/.test(val)) colors.push(`#${val.toLowerCase()}`)
    } else if (local === 'schemeclr') {
      const base = themeColorHex(attr(child, 'val'), themeFonts)
      if (base) colors.push(base)
    }
    drawingFillColors(child, themeFonts, colors)
  }
  return colors
}

function underlineFillColor(
  fill: XmlElement,
  themeFonts: ThemeFonts | undefined,
): string | undefined {
  const grad = firstChild(fill, 'gradFill')
  if (grad) return averageShadingColors(drawingFillColors(grad, themeFonts))
  const solid = firstChild(fill, 'solidFill')
  if (solid) return drawingFillColors(solid, themeFonts)[0]
  const pattern = firstChild(fill, 'pattFill')
  if (pattern) return averageShadingColors(drawingFillColors(pattern, themeFonts))
  return undefined
}

function patternShadingColor(element: XmlElement, ns: string): string | undefined {
  const kind = attr(element, 'val', ns)
  const density = kind ? SHADING_PATTERN_DENSITY[kind] : undefined
  if (density === undefined) return undefined
  const fill = attr(element, 'fill', ns)
  const color = attr(element, 'color', ns)
  if (!fill || !color) return undefined
  if (!/^[0-9a-fA-F]{6}$/.test(fill) || !/^[0-9a-fA-F]{6}$/.test(color)) return undefined
  return blendShadingColors(`#${color.toLowerCase()}`, `#${fill.toLowerCase()}`, density)
}

function parseParaProps(element: XmlElement | undefined, ns: string): RawParaProps {
  if (!element) return {}
  const props: RawParaProps = {}
  const jc = firstChild(element, 'jc', ns)
  if (jc) {
    const value = attr(jc, 'val', ns)
    const align: Align | undefined =
      value === 'center'
        ? 'center'
        : value === 'right' || value === 'end'
          ? 'right'
          : value === 'both'
            ? 'justify'
            : value === 'distribute'
              ? 'distribute'
              : value === 'left' || value === 'start'
                ? 'left'
                : undefined
    if (align) props.align = align
  }
  const spacing = firstChild(element, 'spacing', ns)
  if (spacing) {
    const before = attr(spacing, 'before', ns)
    const after = attr(spacing, 'after', ns)
    const beforeLines = attr(spacing, 'beforeLines', ns)
    const afterLines = attr(spacing, 'afterLines', ns)
    const line = attr(spacing, 'line', ns)
    const lineRule = attr(spacing, 'lineRule', ns)
    if (before !== undefined && Number.isFinite(Number(before))) {
      props.before = Number(before)
      props.beforeLines = undefined
    } else if (
      beforeLines !== undefined &&
      Number.isFinite(Number(beforeLines)) &&
      Number(beforeLines) >= 0
    ) {
      props.beforeLines = Number(beforeLines)
      props.before = undefined
    }
    if (after !== undefined && Number.isFinite(Number(after))) {
      props.after = Number(after)
      props.afterLines = undefined
    } else if (
      afterLines !== undefined &&
      Number.isFinite(Number(afterLines)) &&
      Number(afterLines) >= 0
    ) {
      props.afterLines = Number(afterLines)
      props.after = undefined
    }
    if (line !== undefined && Number.isFinite(Number(line))) props.line = Number(line)
    if (lineRule === 'auto' || lineRule === 'exact' || lineRule === 'atLeast')
      props.lineRule = lineRule
  }
  const ind = firstChild(element, 'ind', ns)
  if (ind) {
    const left = attr(ind, 'left', ns) ?? attr(ind, 'start', ns)
    const leftChars = attr(ind, 'leftChars', ns)
    const startChars = attr(ind, 'startChars', ns)
    const right = attr(ind, 'right', ns) ?? attr(ind, 'end', ns)
    const rightChars = attr(ind, 'rightChars', ns)
    const endChars = attr(ind, 'endChars', ns)
    const firstLine = attr(ind, 'firstLine', ns)
    const firstLineChars = attr(ind, 'firstLineChars', ns)
    const hanging = attr(ind, 'hanging', ns)
    const hangingChars = attr(ind, 'hangingChars', ns)
    if (leftChars !== undefined && Number.isFinite(Number(leftChars)) && Number(leftChars) >= 0) {
      props.leftChars = Number(leftChars)
    } else if (
      startChars !== undefined &&
      Number.isFinite(Number(startChars)) &&
      Number(startChars) >= 0
    ) {
      props.leftChars = Number(startChars)
    } else if (left !== undefined && Number.isFinite(Number(left))) {
      props.left = Number(left)
      props.leftChars = undefined
    }
    if (
      rightChars !== undefined &&
      Number.isFinite(Number(rightChars)) &&
      Number(rightChars) >= 0
    ) {
      props.rightChars = Number(rightChars)
    } else if (
      endChars !== undefined &&
      Number.isFinite(Number(endChars)) &&
      Number(endChars) >= 0
    ) {
      props.rightChars = Number(endChars)
    } else if (right !== undefined && Number.isFinite(Number(right))) {
      props.right = Number(right)
      props.rightChars = undefined
    }
    if (
      firstLineChars !== undefined &&
      Number.isFinite(Number(firstLineChars)) &&
      Number(firstLineChars) >= 0
    ) {
      props.firstLineChars = Number(firstLineChars)
      props.hangingChars = undefined
    } else if (hanging !== undefined && Number.isFinite(Number(hanging))) {
      props.firstLine = -Number(hanging)
      props.firstLineChars = undefined
      props.hangingChars = undefined
    } else if (
      hangingChars !== undefined &&
      Number.isFinite(Number(hangingChars)) &&
      Number(hangingChars) >= 0
    ) {
      props.hangingChars = Number(hangingChars)
      props.firstLine = undefined
      props.firstLineChars = undefined
    } else if (firstLine !== undefined && Number.isFinite(Number(firstLine))) {
      props.firstLine = Number(firstLine)
      props.firstLineChars = undefined
      props.hangingChars = undefined
    }
  }
  const pageBreakBefore = firstChild(element, 'pageBreakBefore', ns)
  if (pageBreakBefore) props.pageBreakBefore = toggle(pageBreakBefore, ns)
  const keepNext = firstChild(element, 'keepNext', ns)
  if (keepNext) props.keepNext = toggle(keepNext, ns)
  const keepLines = firstChild(element, 'keepLines', ns)
  if (keepLines) props.keepLines = toggle(keepLines, ns)
  const widowControl = firstChild(element, 'widowControl', ns)
  if (widowControl) props.widowControl = toggle(widowControl, ns)
  const suppressLineNumbers = firstChild(element, 'suppressLineNumbers', ns)
  if (suppressLineNumbers) props.suppressLineNumbers = toggle(suppressLineNumbers, ns)
  const contextualSpacing = firstChild(element, 'contextualSpacing', ns)
  if (contextualSpacing) props.contextualSpacing = toggle(contextualSpacing, ns)
  const shading = firstChild(element, 'shd', ns)
  if (shading) {
    const kind = attr(shading, 'val', ns)
    const fill = attr(shading, 'fill', ns)
    const pattern = patternShadingColor(shading, ns)
    const gradient = gradientShadingColor(shading) ?? gradientShadingColor(element)
    props.shading =
      pattern ??
      gradient ??
      (kind !== 'nil' && fill && /^[0-9a-fA-F]{6}$/.test(fill)
        ? `#${fill.toLowerCase()}`
        : undefined)
  }
  const pBdr = firstChild(element, 'pBdr', ns)
  if (pBdr) {
    const borders: ParagraphBorders = {}
    for (const side of ['top', 'left', 'bottom', 'right', 'between'] as const) {
      const edge = firstChild(pBdr, side, ns)
      if (!edge) continue
      const kind = attr(edge, 'val', ns)
      if (!kind || kind === 'none' || kind === 'nil') continue
      const size = Number(attr(edge, 'sz', ns))
      const space = Number(attr(edge, 'space', ns))
      const color = attr(edge, 'color', ns)
      if (!Number.isFinite(size) || size <= 0) continue
      borders[side] = {
        style: borderStyleFallback(kind),
        widthEighths: size,
        ...(color && /^[0-9a-fA-F]{6}$/.test(color) ? { color: `#${color.toLowerCase()}` } : {}),
        spacePt: Number.isFinite(space) && space >= 0 ? space : 0,
      } satisfies ParagraphBorderEdge
    }
    props.borders = Object.keys(borders).length > 0 ? borders : undefined
  }
  const tabsElement = firstChild(element, 'tabs', ns)
  if (tabsElement) {
    const tabs: RawTabStop[] = []
    for (const tab of childElements(tabsElement, 'tab', ns)) {
      const kindValue = attr(tab, 'val', ns)
      const kind = kindValue === 'start' ? 'left' : kindValue === 'end' ? 'right' : kindValue
      const pos = Number(attr(tab, 'pos', ns))
      const leaderValue = attr(tab, 'leader', ns)
      const leader =
        kind !== 'bar' &&
        kind !== 'clear' &&
        (leaderValue === 'dot' ||
          leaderValue === 'hyphen' ||
          leaderValue === 'underscore' ||
          leaderValue === 'heavy' ||
          leaderValue === 'middleDot')
          ? leaderValue
          : undefined
      if (Number.isFinite(pos) && kind === 'clear') {
        tabs.push({ kind, posTwips: pos })
      } else if (
        Number.isFinite(pos) &&
        (kind === 'left' ||
          kind === 'center' ||
          kind === 'right' ||
          kind === 'decimal' ||
          kind === 'bar')
      ) {
        tabs.push({ kind, posTwips: pos, ...(leader ? { leader } : {}) })
      }
    }
    props.tabs = tabs
  }
  const numPr = firstChild(element, 'numPr', ns)
  if (numPr) {
    const numIdElement = firstChild(numPr, 'numId', ns)
    const numId = attr(numIdElement, 'val', ns)
    if (numId !== undefined) props.numId = numId
    const ilvlRaw = Number(attr(firstChild(numPr, 'ilvl', ns), 'val', ns))
    if (Number.isInteger(ilvlRaw) && ilvlRaw >= 0) props.ilvl = ilvlRaw
  }
  return props
}

function mergeRun(base: RawRunProps, next: RawRunProps): RawRunProps {
  return { ...base, ...next }
}

function mergeTabs(
  base: RawTabStop[] | undefined,
  next: RawTabStop[] | undefined,
): RawTabStop[] | undefined {
  if (!next) return base
  const merged = new Map<number, RawTabStop>()
  for (const tab of base ?? []) {
    if (tab.kind === 'clear') continue
    merged.set(tab.posTwips, tab)
  }
  for (const tab of next) {
    if (tab.kind === 'clear') merged.delete(tab.posTwips)
    else merged.set(tab.posTwips, tab)
  }
  return Array.from(merged.values()).sort((a, b) => a.posTwips - b.posTwips)
}

function mergePara(base: RawParaProps, next: RawParaProps): RawParaProps {
  const { tabs, ...rest } = next
  const merged: RawParaProps = { ...base, ...rest }
  const mergedTabs = tabs === undefined ? base.tabs : mergeTabs(base.tabs, tabs)
  if (mergedTabs !== undefined) merged.tabs = mergedTabs
  else delete merged.tabs
  return merged
}

function parseThemeFonts(xml: XmlElement | undefined): ThemeFonts {
  if (!xml) return {}
  const themeElements = firstChild(xml, 'themeElements')
  const fontScheme = firstChild(themeElements, 'fontScheme')
  const typeface = (name: 'majorFont' | 'minorFont'): string | undefined => {
    const font = firstChild(fontScheme, name)
    const latin = firstChild(font, 'latin')
    const value = attr(latin, 'typeface')?.trim()
    return value ? value : undefined
  }
  const major = typeface('majorFont')
  const minor = typeface('minorFont')
  const colors: ThemeColors = {}
  const colorScheme = firstChild(themeElements, 'clrScheme')
  if (colorScheme) {
    for (const entry of childElements(colorScheme)) {
      const srgb = firstChild(entry, 'srgbClr')
      const sys = firstChild(entry, 'sysClr')
      const value = attr(srgb, 'val') ?? attr(sys, 'lastClr')
      if (value && /^[0-9a-fA-F]{6}$/.test(value)) colors[entry.local] = `#${value.toLowerCase()}`
    }
  }
  return {
    ...(major ? { major } : {}),
    ...(minor ? { minor } : {}),
    ...(Object.keys(colors).length > 0 ? { colors } : {}),
  }
}

function parseTableAlignment(value: string | undefined): Table['alignment'] {
  return value === 'center'
    ? 'center'
    : value === 'right' || value === 'end'
      ? 'right'
      : value === 'left' || value === 'start'
        ? 'left'
        : undefined
}

function parseTableStyleProps(container: XmlElement, ns: string): RawTableStyleProps {
  const tblPr = firstChild(container, 'tblPr', ns)
  const tcPr = firstChild(container, 'tcPr', ns)
  const props: RawTableStyleProps = {}
  const borders = {
    ...parseBorderEdges(tblPr ? firstChild(tblPr, 'tblBorders', ns) : undefined, ns),
    ...parseBorderEdges(tcPr ? firstChild(tcPr, 'tcBorders', ns) : undefined, ns),
  }
  if (Object.keys(borders).length > 0) props.borders = borders
  const shading =
    parseShading(tcPr ? firstChild(tcPr, 'shd', ns) : undefined, ns) ??
    parseShading(tblPr ? firstChild(tblPr, 'shd', ns) : undefined, ns)
  if (shading) props.shading = shading
  const margins = {
    ...parseMarginOverrides(tblPr ? firstChild(tblPr, 'tblCellMar', ns) : undefined, ns),
    ...parseMarginOverrides(tcPr ? firstChild(tcPr, 'tcMar', ns) : undefined, ns),
  }
  if (Object.keys(margins).length > 0) props.margins = margins
  const alignment = parseTableAlignment(
    attr(tblPr ? firstChild(tblPr, 'jc', ns) : undefined, 'val', ns),
  )
  if (alignment) props.alignment = alignment
  const indentRaw = Number(attr(tblPr ? firstChild(tblPr, 'tblInd', ns) : undefined, 'w', ns))
  if (Number.isFinite(indentRaw) && indentRaw !== 0) props.indentTwips = indentRaw
  const vAlign = attr(tcPr ? firstChild(tcPr, 'vAlign', ns) : undefined, 'val', ns)
  if (vAlign === 'top' || vAlign === 'center' || vAlign === 'bottom') props.verticalAlign = vAlign
  return props
}

function mergeRawTableStyleProps(
  base: RawTableStyleProps,
  next: RawTableStyleProps,
): RawTableStyleProps {
  const merged: RawTableStyleProps = { ...base }
  if (next.shading !== undefined) merged.shading = next.shading
  if (next.borders) merged.borders = { ...(base.borders ?? {}), ...next.borders }
  if (next.margins) merged.margins = { ...(base.margins ?? {}), ...next.margins }
  if (next.alignment !== undefined) merged.alignment = next.alignment
  if (next.indentTwips !== undefined) merged.indentTwips = next.indentTwips
  if (next.verticalAlign !== undefined) merged.verticalAlign = next.verticalAlign
  return merged
}

function parseTableStyle(style: XmlElement, ns: string): RawTableStyle {
  const props = parseTableStyleProps(style, ns)
  const conditionals = new Map<string, RawTableStyleProps>()
  for (const conditional of childElements(style, 'tblStylePr', ns)) {
    const type = attr(conditional, 'type', ns)
    if (!type) continue
    const conditionProps = parseTableStyleProps(conditional, ns)
    conditionals.set(type, mergeRawTableStyleProps(conditionals.get(type) ?? {}, conditionProps))
  }
  return {
    basedOn: attr(firstChild(style, 'basedOn', ns), 'val', ns),
    props,
    conditionals,
  }
}

function resolveTableStyle(
  sheet: StyleSheet,
  id: string | undefined,
): { props: RawTableStyleProps; conditionals: Map<string, RawTableStyleProps> } | undefined {
  const chain: RawTableStyle[] = []
  let current = id
  for (let guard = 0; current && guard < 32; guard += 1) {
    const style = sheet.tableStyles.get(current)
    if (!style) break
    chain.unshift(style)
    current = style.basedOn
  }
  if (chain.length === 0) return undefined
  let props: RawTableStyleProps = {}
  const conditionals = new Map<string, RawTableStyleProps>()
  for (const style of chain) {
    props = mergeRawTableStyleProps(props, style.props)
    for (const [type, conditional] of style.conditionals) {
      conditionals.set(type, mergeRawTableStyleProps(conditionals.get(type) ?? {}, conditional))
    }
  }
  return { props, conditionals }
}

type TableLook = {
  firstRow: boolean
  lastRow: boolean
  firstColumn: boolean
  lastColumn: boolean
  noHBand: boolean
  noVBand: boolean
}

function parseTableLook(element: XmlElement | undefined, ns: string): TableLook {
  const rawMask = element ? attr(element, 'val', ns) : undefined
  const mask = rawMask ? Number.parseInt(rawMask, 16) : 0
  const flag = (name: string, bit: number): boolean => {
    const value = element ? attr(element, name, ns) : undefined
    if (value !== undefined) return !(value === '0' || value === 'false' || value === 'off')
    return Number.isFinite(mask) && (mask & bit) !== 0
  }
  return {
    firstRow: flag('firstRow', 0x20),
    lastRow: flag('lastRow', 0x40),
    firstColumn: flag('firstColumn', 0x80),
    lastColumn: flag('lastColumn', 0x100),
    noHBand: flag('noHBand', 0x200),
    noVBand: flag('noVBand', 0x400),
  }
}

function parseStyles(xml: XmlElement | undefined, ns: string, themeFonts?: ThemeFonts): StyleSheet {
  const sheet: StyleSheet = {
    paragraphDefault: {},
    runDefault: {},
    styles: new Map(),
    tableStyles: new Map(),
  }
  if (!xml) return sheet
  const defaults = firstChild(xml, 'docDefaults', ns)
  if (defaults) {
    const rPrDefault = firstChild(defaults, 'rPrDefault', ns)
    if (rPrDefault) {
      sheet.runDefault = parseRunProps(firstChild(rPrDefault, 'rPr', ns), ns, themeFonts)
    }
    const pPrDefault = firstChild(defaults, 'pPrDefault', ns)
    if (pPrDefault) sheet.paragraphDefault = parseParaProps(firstChild(pPrDefault, 'pPr', ns), ns)
  }
  for (const style of childElements(xml, 'style', ns)) {
    const id = attr(style, 'styleId', ns)
    if (!id) continue
    const typeValue = attr(style, 'type', ns)
    if (typeValue === 'table') {
      sheet.tableStyles.set(id, parseTableStyle(style, ns))
      if (attr(style, 'default', ns) === '1' || attr(style, 'default', ns) === 'true') {
        sheet.defaultTableStyleId = id
      }
      continue
    }
    const type: RawStyle['type'] =
      typeValue === 'paragraph' ? 'paragraph' : typeValue === 'character' ? 'character' : 'other'
    const styleRecord: RawStyle = {
      id,
      type,
      basedOn: attr(firstChild(style, 'basedOn', ns), 'val', ns),
      isDefault: attr(style, 'default', ns) === '1' || attr(style, 'default', ns) === 'true',
      pPr: parseParaProps(firstChild(style, 'pPr', ns), ns),
      rPr: parseRunProps(firstChild(style, 'rPr', ns), ns, themeFonts),
    }
    sheet.styles.set(id, styleRecord)
    if (type === 'paragraph' && styleRecord.isDefault) sheet.defaultParagraphId = id
  }
  return sheet
}

function styleChain(sheet: StyleSheet, id: string | undefined): RawStyle[] {
  const chain: RawStyle[] = []
  let current = id
  for (let guard = 0; current && guard < 32; guard += 1) {
    const style = sheet.styles.get(current)
    if (!style) break
    chain.unshift(style)
    current = style.basedOn
  }
  return chain
}

function resolveRunStyle(raw: RawRunProps): RunStyle {
  return {
    family: raw.family ?? 'Calibri',
    sizePt: raw.sizePt ?? 11,
    bold: raw.bold ?? false,
    italic: raw.italic ?? false,
    underline: raw.underline ?? false,
    ...(raw.underlineStyle ? { underlineStyle: raw.underlineStyle } : {}),
    ...(raw.underlineThickness ? { underlineThickness: raw.underlineThickness } : {}),
    ...(raw.underlineWords ? { underlineWords: true } : {}),
    ...(raw.underlineColor ? { underlineColor: raw.underlineColor } : {}),
    strike: raw.strike ?? false,
    ...(raw.strikeStyle ? { strikeStyle: raw.strikeStyle } : {}),
    ...(raw.color ? { color: raw.color } : {}),
    ...(raw.highlight ? { highlight: raw.highlight } : {}),
    ...(raw.caps ? { caps: true } : {}),
    ...(raw.smallCaps ? { smallCaps: true } : {}),
    ...(raw.language ? { language: raw.language } : {}),
    ...(raw.letterSpacingTwips !== undefined && raw.letterSpacingTwips !== 0
      ? { letterSpacingPt: raw.letterSpacingTwips / 20 }
      : {}),
    ...(raw.characterScalePercent !== undefined &&
    raw.characterScalePercent > 0 &&
    raw.characterScalePercent <= 600 &&
    raw.characterScalePercent !== 100
      ? { characterScale: raw.characterScalePercent / 100 }
      : {}),
    ...(raw.fitTextTwips !== undefined && raw.fitTextTwips > 0
      ? { fitTextTwips: raw.fitTextTwips }
      : {}),
    ...(raw.verticalAlign ? { verticalAlign: raw.verticalAlign } : {}),
    ...(raw.positionPt !== undefined && raw.positionPt !== 0 ? { positionPt: raw.positionPt } : {}),
    ...(raw.hidden ? { hidden: true } : {}),
  }
}

function resolveParagraphStyle(
  sheet: StyleSheet,
  pStyleId: string | undefined,
  direct: RawParaProps,
  markRPr: RawRunProps,
): {
  props: ParagraphProperties
  style: RunStyle
  baseRun: RawRunProps
  numbering?: { numId: string; level: number }
} {
  let para = { ...sheet.paragraphDefault }
  let run = { ...sheet.runDefault }
  const id = pStyleId ?? sheet.defaultParagraphId
  for (const style of styleChain(sheet, id)) {
    para = mergePara(para, style.pPr)
    run = mergeRun(run, style.rPr)
  }
  para = mergePara(para, direct)
  run = mergeRun(run, markRPr)
  const charIndentTwips = (chars: number) => Math.round((chars / 100) * (run.sizePt ?? 11) * 20)
  const hangingCharsTwips =
    para.hangingChars !== undefined ? charIndentTwips(para.hangingChars) : undefined
  const props: ParagraphProperties = {
    align: para.align ?? 'left',
    spacingBefore:
      para.before !== undefined
        ? para.before
        : para.beforeLines !== undefined
          ? Math.round((para.beforeLines * 240) / 100)
          : 0,
    spacingAfter:
      para.after !== undefined
        ? para.after
        : para.afterLines !== undefined
          ? Math.round((para.afterLines * 240) / 100)
          : 0,
    line: para.line ?? 240,
    lineRule: para.lineRule ?? 'auto',
    indentLeft:
      hangingCharsTwips !== undefined
        ? (para.leftChars !== undefined ? charIndentTwips(para.leftChars) : 0) + hangingCharsTwips
        : para.leftChars !== undefined
          ? charIndentTwips(para.leftChars)
          : (para.left ?? 0),
    indentRight:
      para.rightChars !== undefined ? charIndentTwips(para.rightChars) : (para.right ?? 0),
    firstLine:
      para.firstLineChars !== undefined
        ? charIndentTwips(para.firstLineChars)
        : hangingCharsTwips !== undefined
          ? -hangingCharsTwips
          : (para.firstLine ?? 0),
    tabs: (para.tabs ?? [])
      .filter((tab): tab is TabStop => tab.kind !== 'clear')
      .slice()
      .sort((a, b) => a.posTwips - b.posTwips),
    pageBreakBefore: para.pageBreakBefore ?? false,
    keepNext: para.keepNext ?? false,
    keepLines: para.keepLines ?? false,
    widowControl: para.widowControl ?? true,
    ...(para.suppressLineNumbers ? { suppressLineNumbers: true } : {}),
    ...(id ? { paragraphStyleId: id } : {}),
    contextualSpacing: para.contextualSpacing ?? false,
    ...(para.shading ? { shading: para.shading } : {}),
    ...(para.borders ? { borders: para.borders } : {}),
  }
  const numbering =
    para.numId !== undefined && para.numId !== '0'
      ? { numId: para.numId, level: para.ilvl ?? 0 }
      : undefined
  return {
    props,
    style: resolveRunStyle(run),
    baseRun: run,
    ...(numbering ? { numbering } : {}),
  }
}

function resolveRun(
  sheet: StyleSheet,
  baseRun: RawRunProps,
  rStyleId: string | undefined,
  direct: RawRunProps,
): RunStyle {
  let raw = baseRun
  if (rStyleId) {
    for (const style of styleChain(sheet, rStyleId)) {
      if (style.type === 'character' || style.type === 'paragraph') raw = mergeRun(raw, style.rPr)
    }
  }
  return resolveRunStyle(mergeRun(raw, direct))
}

type SdtFallback = { kind: 'elements'; elements: XmlElement[] } | { kind: 'text'; text: string }

function resolveCustomXmlBinding(
  store: XmlElement,
  xpath: string,
  prefixMappings: string | undefined,
): string | undefined {
  const prefixes = new Map<string, string>()
  if (prefixMappings) {
    const declaration = /xmlns:([A-Za-z_][\w.-]*)\s*=\s*(['"])(.*?)\2/g
    for (
      let match = declaration.exec(prefixMappings);
      match;
      match = declaration.exec(prefixMappings)
    ) {
      prefixes.set(match[1], match[3])
    }
  }
  const segments = xpath.replace(/^\/+/, '').split('/').filter(Boolean)
  if (segments.length === 0) return undefined
  let current: XmlElement | undefined
  for (let index = 0; index < segments.length; index += 1) {
    const segment = segments[index]
    const attributeMatch = /^@(?:([A-Za-z_][\w.-]*):)?([A-Za-z_][\w.-]*)$/.exec(segment)
    if (attributeMatch) {
      if (!current) return undefined
      const value = attr(current, attributeMatch[2])
      return value?.trim() || undefined
    }
    const match = /^(?:([A-Za-z_][\w.-]*):)?([A-Za-z_][\w.-]*)(?:\[(\d+)\])?$/.exec(segment)
    if (!match) return undefined
    const prefix = match[1]
    const local = match[2]
    const ordinal = match[3] ? Number(match[3]) : 1
    const namespace = prefix ? prefixes.get(prefix) : undefined
    if (prefix && namespace === undefined) return undefined
    if (index === 0) {
      if (store.local !== local) return undefined
      if (namespace !== undefined && store.ns !== namespace) return undefined
      current = store
      continue
    }
    if (!current) return undefined
    const candidates = childElements(current, local, namespace)
    current = candidates[ordinal - 1]
    if (!current) return undefined
  }
  if (!current) return undefined
  const value = textContent(current).trim()
  return value || undefined
}

function resolveSdtFallback(sdt: XmlElement, context: ParseContext): SdtFallback | undefined {
  if (context.sdtFallbackDepth >= 8) return undefined
  const ns = context.w
  const content = firstChild(sdt, 'sdtContent', ns)
  if (content && childElements(content).length > 0) return undefined
  const sdtPr = firstChild(sdt, 'sdtPr', ns)
  const binding = firstChild(sdtPr, 'dataBinding', ns)
  if (binding) {
    const storeId = attr(binding, 'storeItemID')
    const xpath = attr(binding, 'xpath')
    const store = storeId ? context.customXmlStores.get(storeId) : undefined
    if (store && xpath) {
      const text = resolveCustomXmlBinding(store, xpath, attr(binding, 'prefixMappings'))
      if (text) return { kind: 'text', text }
    }
  }
  if (firstChild(sdtPr, 'showingPlcHdr', ns)) {
    const docPart = firstChild(firstChild(sdtPr, 'placeholder', ns), 'docPart', ns)
    const name = attr(docPart, 'val')
    const body = name ? context.placeholderParts.get(name) : undefined
    if (body) {
      const elements = childElements(body)
      if (elements.length > 0) return { kind: 'elements', elements }
    }
  }
  return undefined
}

function fallbackParagraph(text: string, context: ParseContext): Paragraph {
  const resolved = resolveParagraphStyle(context.styles, undefined, {}, {})
  return {
    props: resolved.props,
    style: resolved.style,
    items: [{ kind: 'text', text, style: resolved.style }],
  }
}

const SAFE_SVG_NAMESPACE = 'http://www.w3.org/2000/svg'
const BLOCKED_SVG_ELEMENTS = new Set([
  'script',
  'foreignobject',
  'iframe',
  'object',
  'embed',
  'link',
  'meta',
  'base',
  'audio',
  'video',
  'canvas',
  'handler',
  'animate',
  'animatemotion',
  'animatetransform',
  'set',
  'discard',
])

function safeSvgAttribute(value: string): boolean {
  if (
    value.includes('\\') ||
    /javascript:/i.test(value) ||
    /@import/i.test(value) ||
    /behavior\s*:/i.test(value) ||
    /expression\s*\(/i.test(value)
  ) {
    return false
  }
  return !/url\s*\(\s*['"]?\s*(?!#)/i.test(value)
}

function isSafeStaticSvg(bytes: Uint8Array): boolean {
  let start = 0
  while (
    start < bytes.length &&
    (bytes[start] === 0x20 ||
      bytes[start] === 0x09 ||
      bytes[start] === 0x0a ||
      bytes[start] === 0x0d)
  ) {
    start += 1
  }
  if (bytes[start] !== 0x3c) return false
  let text: string
  try {
    text = new TextDecoder('utf-8', { fatal: true }).decode(bytes)
  } catch {
    return false
  }
  let root: XmlElement
  try {
    root = parseXml(text, 'SVG picture')
  } catch {
    return false
  }
  if (root.local.toLowerCase() !== 'svg') return false
  if (root.ns !== '' && root.ns !== SAFE_SVG_NAMESPACE) return false
  let safe = true
  const visit = (element: XmlElement): void => {
    if (!safe) return
    const local = element.local.toLowerCase()
    if (BLOCKED_SVG_ELEMENTS.has(local)) {
      safe = false
      return
    }
    for (const [name, value] of Object.entries(element.attrs)) {
      const attrLocal = name.includes(':') ? name.slice(name.indexOf(':') + 1) : name
      if (/^on/i.test(attrLocal)) {
        safe = false
        return
      }
      if (attrLocal.toLowerCase() === 'href' && !value.trim().startsWith('#')) {
        safe = false
        return
      }
      if (!safeSvgAttribute(value)) {
        safe = false
        return
      }
    }
    for (const child of element.children) {
      if (typeof child === 'string') {
        if (local === 'style' && !safeSvgAttribute(child)) {
          safe = false
          return
        }
      } else {
        visit(child)
        if (!safe) return
      }
    }
  }
  visit(root)
  return safe
}

function sniffImageMediaType(bytes: Uint8Array): ImageMediaType | undefined {
  if (
    bytes.length >= 8 &&
    bytes[0] === 0x89 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x4e &&
    bytes[3] === 0x47 &&
    bytes[4] === 0x0d &&
    bytes[5] === 0x0a &&
    bytes[6] === 0x1a &&
    bytes[7] === 0x0a
  ) {
    return 'image/png'
  }
  if (bytes.length >= 3 && bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) {
    return 'image/jpeg'
  }
  const ascii = (offset: number, text: string) =>
    bytes.length >= offset + text.length &&
    Array.from(text).every((char, index) => bytes[offset + index] === char.charCodeAt(0))
  if (ascii(0, 'GIF87a') || ascii(0, 'GIF89a')) return 'image/gif'
  if (ascii(0, 'BM') && bytes.length >= 14) return 'image/bmp'
  if (ascii(0, 'RIFF') && ascii(8, 'WEBP') && bytes.length >= 12) return 'image/webp'
  if (
    bytes.length >= 6 &&
    bytes[0] === 0 &&
    bytes[1] === 0 &&
    bytes[2] === 1 &&
    bytes[3] === 0 &&
    bytes.length >= 6 + (bytes[4] | (bytes[5] << 8)) * 16 &&
    (bytes[4] | (bytes[5] << 8)) > 0
  ) {
    return 'image/x-icon'
  }
  if (bytes.length >= 12 && ascii(4, 'ftyp') && (ascii(8, 'avif') || ascii(8, 'avis'))) {
    return 'image/avif'
  }
  if (isSafeStaticSvg(bytes)) return 'image/svg+xml'
  return undefined
}

function findDescendant(element: XmlElement, local: string, ns?: string): XmlElement | undefined {
  for (const child of childElements(element)) {
    if (child.local === local && (ns === undefined || child.ns === ns)) return child
    const found = findDescendant(child, local, ns)
    if (found) return found
  }
  return undefined
}

type PictureData = {
  assetId: string
  widthTwips: number
  heightTwips: number
  alt?: string
  crop?: ImageCrop
  rotation?: number
  flipH?: boolean
  flipV?: boolean
}

function readPictureTransform(
  container: XmlElement,
): { crop?: ImageCrop; rotation?: number; flipH?: boolean; flipV?: boolean } | undefined {
  let crop: ImageCrop | undefined
  const srcRect =
    findDescendant(container, 'srcRect', DRAWINGML_NS) ?? findDescendant(container, 'srcRect')
  if (srcRect) {
    const fraction = (name: string): number | undefined => {
      const raw = attr(srcRect, name)
      if (raw === undefined) return 0
      const value = Number(raw)
      return Number.isFinite(value) && value >= 0 ? value / 100000 : undefined
    }
    const left = fraction('l')
    const right = fraction('r')
    const top = fraction('t')
    const bottom = fraction('b')
    if (
      left === undefined ||
      right === undefined ||
      top === undefined ||
      bottom === undefined ||
      left + right >= 1 ||
      top + bottom >= 1
    ) {
      return undefined
    }
    if (left !== 0 || right !== 0 || top !== 0 || bottom !== 0) {
      crop = { left, right, top, bottom }
    }
  }
  const xfrm = findDescendant(container, 'xfrm', DRAWINGML_NS) ?? findDescendant(container, 'xfrm')
  const flipValue = (name: string): boolean => {
    const value = attr(xfrm, name)
    return value === '1' || value === 'true' || value === 'on'
  }
  const flipH = flipValue('flipH')
  const flipV = flipValue('flipV')
  const rawRotation = attr(xfrm, 'rot')
  let rotation: number | undefined
  if (rawRotation !== undefined) {
    const angle = Number(rawRotation)
    if (!Number.isFinite(angle)) return undefined
    const normalized = (((angle / 60000) % 360) + 360) % 360
    if (normalized !== 0) rotation = normalized
  }
  if (crop && rotation !== undefined) {
    const quarter = Math.round(rotation / 90)
    if (Math.abs(rotation - quarter * 90) < 1e-6) {
      // The shared layout applies crops along the rotated frame axes.
      const rotatedCrop = ((quarter % 4) + 4) % 4
      if (rotatedCrop === 1) {
        crop = { left: crop.bottom, right: crop.top, top: crop.left, bottom: crop.right }
      } else if (rotatedCrop === 2) {
        crop = { left: crop.right, right: crop.left, top: crop.bottom, bottom: crop.top }
      } else if (rotatedCrop === 3) {
        crop = { left: crop.top, right: crop.bottom, top: crop.right, bottom: crop.left }
      }
    }
  }
  return {
    ...(crop ? { crop } : {}),
    ...(rotation !== undefined ? { rotation } : {}),
    ...(flipH ? { flipH: true } : {}),
    ...(flipV ? { flipV: true } : {}),
  }
}

function readPictureData(container: XmlElement, context: ParseContext): PictureData | undefined {
  const extent = firstChild(container, 'extent', DRAWING_NS) ?? firstChild(container, 'extent')
  const cx = Number(attr(extent, 'cx'))
  const cy = Number(attr(extent, 'cy'))
  if (!Number.isFinite(cx) || !Number.isFinite(cy) || cx <= 0 || cy <= 0) return undefined
  const widthTwips = Math.round(cx / 635)
  const heightTwips = Math.round(cy / 635)
  if (widthTwips <= 0 || heightTwips <= 0) return undefined
  const blip = findDescendant(container, 'blip', DRAWINGML_NS) ?? findDescendant(container, 'blip')
  const embed = attr(blip, 'embed', RELATIONSHIP_NS) ?? attr(blip, 'embed')
  const embedded = embed ? context.imageRelations.get(embed) : undefined
  if (!embedded) return undefined
  const transform = readPictureTransform(container)
  if (!transform) return undefined
  let assetId = context.imageAssetByPath.get(embedded.path)
  if (!assetId) {
    assetId = `image-${context.imageAssets.length + 1}`
    context.imageAssets.push({
      id: assetId,
      mediaType: embedded.mediaType,
      bytes: embedded.bytes,
    })
    context.imageAssetByPath.set(embedded.path, assetId)
  }
  const docPr = firstChild(container, 'docPr', DRAWING_NS) ?? firstChild(container, 'docPr')
  const alt = attr(docPr, 'descr')?.trim()
  return {
    assetId,
    widthTwips,
    heightTwips,
    ...(alt ? { alt } : {}),
    ...transform,
  }
}

function readAnchorPosition(anchor: XmlElement):
  | {
      behindDoc: boolean
      position: AnchorPosition
      wrap: 'none' | 'topAndBottom' | 'square'
      wrapText?: 'left' | 'right' | 'largest'
      wrapContour?: Array<{ x: number; y: number }>
      distanceTopTwips: number
      distanceBottomTwips: number
      distanceLeftTwips: number
      distanceRightTwips: number
    }
  | undefined {
  const wrapNone = firstChild(anchor, 'wrapNone', DRAWING_NS) ?? firstChild(anchor, 'wrapNone')
  const wrapTopAndBottom =
    firstChild(anchor, 'wrapTopAndBottom', DRAWING_NS) ?? firstChild(anchor, 'wrapTopAndBottom')
  const wrapSquare =
    firstChild(anchor, 'wrapSquare', DRAWING_NS) ?? firstChild(anchor, 'wrapSquare')
  const wrapTight = firstChild(anchor, 'wrapTight', DRAWING_NS) ?? firstChild(anchor, 'wrapTight')
  const wrapThrough =
    firstChild(anchor, 'wrapThrough', DRAWING_NS) ?? firstChild(anchor, 'wrapThrough')
  if (!wrapNone && !wrapTopAndBottom && !wrapSquare && !wrapTight && !wrapThrough) {
    return undefined
  }
  const rawTop = Number(attr(anchor, 'distT'))
  const rawBottom = Number(attr(anchor, 'distB'))
  const rawLeft = Number(attr(anchor, 'distL'))
  const rawRight = Number(attr(anchor, 'distR'))
  const distanceTopTwips = Number.isFinite(rawTop) && rawTop > 0 ? Math.round(rawTop / 635) : 0
  const distanceBottomTwips =
    Number.isFinite(rawBottom) && rawBottom > 0 ? Math.round(rawBottom / 635) : 0
  const distanceLeftTwips = Number.isFinite(rawLeft) && rawLeft > 0 ? Math.round(rawLeft / 635) : 0
  const distanceRightTwips =
    Number.isFinite(rawRight) && rawRight > 0 ? Math.round(rawRight / 635) : 0
  const wrappedElement = wrapSquare ?? wrapTight ?? wrapThrough
  const wrapTextValue = wrappedElement ? attr(wrappedElement, 'wrapText') : undefined
  const wrapText =
    wrapTextValue === 'left' || wrapTextValue === 'right' || wrapTextValue === 'largest'
      ? wrapTextValue
      : undefined
  const wrap = wrapTopAndBottom ? 'topAndBottom' : wrappedElement ? 'square' : 'none'
  let wrapContour: Array<{ x: number; y: number }> | undefined
  if (wrappedElement) {
    const polygon =
      firstChild(wrappedElement, 'wrapPolygon', DRAWING_NS) ??
      firstChild(wrappedElement, 'wrapPolygon')
    if (polygon) {
      const points: Array<{ x: number; y: number }> = []
      let valid = true
      for (const child of childElements(polygon)) {
        if (child.local !== 'start' && child.local !== 'lineTo') continue
        const x = Number(attr(child, 'x'))
        const y = Number(attr(child, 'y'))
        if (
          !Number.isFinite(x) ||
          !Number.isFinite(y) ||
          x < 0 ||
          x > 21600 ||
          y < 0 ||
          y > 21600
        ) {
          valid = false
          break
        }
        const point = { x: x / 21600, y: y / 21600 }
        const last = points[points.length - 1]
        if (!last || last.x !== point.x || last.y !== point.y) points.push(point)
      }
      let area = 0
      for (let index = 0; index < points.length; index += 1) {
        const a = points[index]
        const b = points[(index + 1) % points.length]
        area += a.x * b.y - b.x * a.y
      }
      if (valid && points.length >= 3 && Math.abs(area) > 1e-6) wrapContour = points
    }
  }
  const behindValue = attr(anchor, 'behindDoc') ?? ''
  const behindDoc = behindValue === '1' || behindValue === 'true' || behindValue === 'on'
  const positionH = firstChild(anchor, 'positionH', DRAWING_NS) ?? firstChild(anchor, 'positionH')
  const positionV = firstChild(anchor, 'positionV', DRAWING_NS) ?? firstChild(anchor, 'positionV')
  if (!positionH || !positionV) return undefined
  const rawRelH = attr(positionH, 'relativeFrom')
  const relH =
    rawRelH === 'character'
      ? 'margin'
      : rawRelH === 'page' || rawRelH === 'margin' || rawRelH === 'column'
        ? rawRelH
        : undefined
  if (!relH) return undefined
  const hOffset =
    firstChild(positionH, 'posOffset', DRAWING_NS) ?? firstChild(positionH, 'posOffset')
  const hAlign = firstChild(positionH, 'align', DRAWING_NS) ?? firstChild(positionH, 'align')
  let horizontal: HorizontalAnchorPosition
  if (hOffset) {
    const value = Number(textContent(hOffset))
    if (!Number.isFinite(value)) return undefined
    horizontal = { relativeFrom: relH, offsetTwips: Math.round(value / 635) }
  } else if (hAlign) {
    const align = textContent(hAlign).trim()
    if (align !== 'left' && align !== 'center' && align !== 'right') return undefined
    horizontal = { relativeFrom: relH, align }
  } else {
    return undefined
  }
  const rawRelV = attr(positionV, 'relativeFrom')
  const relV =
    rawRelV === 'paragraph' || rawRelV === 'line'
      ? 'margin'
      : rawRelV === 'page' || rawRelV === 'margin'
        ? rawRelV
        : undefined
  if (!relV) return undefined
  const vOffset =
    firstChild(positionV, 'posOffset', DRAWING_NS) ?? firstChild(positionV, 'posOffset')
  const vAlign = firstChild(positionV, 'align', DRAWING_NS) ?? firstChild(positionV, 'align')
  let vertical: VerticalAnchorPosition
  if (vOffset) {
    const value = Number(textContent(vOffset))
    if (!Number.isFinite(value)) return undefined
    vertical = { relativeFrom: relV, offsetTwips: Math.round(value / 635) }
  } else if (vAlign) {
    const align = textContent(vAlign).trim()
    if (align !== 'top' && align !== 'center' && align !== 'bottom') return undefined
    vertical = { relativeFrom: relV, align }
  } else {
    return undefined
  }
  return {
    behindDoc,
    position: { horizontal, vertical },
    wrap,
    ...(wrap === 'square' && wrapText ? { wrapText } : {}),
    ...(wrapContour ? { wrapContour } : {}),
    distanceTopTwips,
    distanceBottomTwips,
    distanceLeftTwips,
    distanceRightTwips,
  }
}

function hasDrawingPictureData(element: XmlElement): boolean {
  if (element.local === 'blip' || element.local === 'imagedata') return true
  return childElements(element).some(hasDrawingPictureData)
}

function readStoryDrawingText(
  element: XmlElement,
  context: ParseContext,
  style: RunStyle,
  items: InlineItem[],
): boolean {
  if (context.drawingTextDepth >= 2) return true
  let found = false
  const visit = (child: XmlElement): void => {
    if (found) return
    if (child.local === 'txbxContent' && child.ns === context.w) {
      found = true
      const paragraphs = childElements(child).filter(
        (inner) => inner.ns === context.w && inner.local === 'p',
      )
      context.drawingTextDepth += 1
      try {
        for (let index = 0; index < paragraphs.length; index += 1) {
          if (index > 0) items.push({ kind: 'break', style })
          const inner = readParagraph(paragraphs[index], context, {
            allowImages: true,
            allowAnchors: true,
          }).paragraph
          items.push(...inner.items)
        }
      } finally {
        context.drawingTextDepth -= 1
      }
      return
    }
    for (const inner of childElements(child)) visit(inner)
  }
  visit(element)
  return found
}

function readDrawing(
  drawing: XmlElement,
  context: ParseContext,
  style: RunStyle,
  items: InlineItem[],
  allowImages: boolean,
  allowAnchors: boolean,
): void {
  if (!allowImages) {
    note(context, 'drawing')
    return
  }
  const storyDrawingFallback = (container: XmlElement): boolean => {
    if (!context.storyDrawings || hasDrawingPictureData(container)) return false
    readStoryDrawingText(container, context, style, items)
    return true
  }
  const inline =
    firstChild(drawing, 'inline', DRAWING_NS) ??
    firstChild(drawing, 'inline') ??
    findDescendant(drawing, 'inline', DRAWING_NS)
  if (inline) {
    const picture = readPictureData(inline, context)
    if (!picture) {
      if (storyDrawingFallback(inline)) return
      note(context, 'drawing')
      return
    }
    items.push({
      kind: 'image',
      ...picture,
      ...(picture.rotation !== undefined ? { rotationBaseline: 'bottom' as const } : {}),
      style,
    })
    return
  }
  const anchor =
    firstChild(drawing, 'anchor', DRAWING_NS) ??
    firstChild(drawing, 'anchor') ??
    findDescendant(drawing, 'anchor', DRAWING_NS)
  if (!anchor || !allowAnchors) {
    if (storyDrawingFallback(drawing)) return
    note(context, 'drawing')
    return
  }
  const anchorData = readAnchorPosition(anchor)
  if (!anchorData) {
    if (storyDrawingFallback(anchor)) return
    note(context, 'drawing')
    return
  }
  const picture = readPictureData(anchor, context)
  if (!picture) {
    if (storyDrawingFallback(anchor)) return
    note(context, 'drawing')
    return
  }
  const rotatedWrap = picture.rotation !== undefined && anchorData.wrap !== 'none'
  const rotatedWrapDistance = rotatedWrap ? 181 : 0
  items.push({
    kind: 'anchoredImage',
    ...picture,
    style,
    behindDoc: anchorData.behindDoc,
    position: anchorData.position,
    wrap: anchorData.wrap,
    ...(anchorData.wrapText ? { wrapText: anchorData.wrapText } : {}),
    ...(anchorData.wrapContour ? { wrapContour: anchorData.wrapContour } : {}),
    distanceTopTwips: anchorData.distanceTopTwips,
    distanceBottomTwips: anchorData.distanceBottomTwips,
    distanceLeftTwips: anchorData.distanceLeftTwips + rotatedWrapDistance,
    distanceRightTwips: anchorData.distanceRightTwips + rotatedWrapDistance,
  })
}

function runStyleFor(run: XmlElement, context: ParseContext, baseRun: RawRunProps): RunStyle {
  const ns = context.w
  const rPrElement = firstChild(run, 'rPr', ns)
  const direct = parseRunProps(rPrElement, ns, context.themeFonts)
  const rStyleElement = rPrElement ? firstChild(rPrElement, 'rStyle', ns) : undefined
  const rStyle = attr(rStyleElement, 'val', ns)
  return resolveRun(context.styles, baseRun, rStyle, direct)
}

function readRunChild(
  child: XmlElement,
  context: ParseContext,
  style: RunStyle,
  items: InlineItem[],
  allowImages = true,
  allowAnchors = false,
  deletedText = false,
): void {
  const ns = context.w
  if (child.ns === ns) {
    switch (child.local) {
      case 'rPr':
        break
      case 't': {
        const text = textContent(child)
        if (text) items.push({ kind: 'text', text, style })
        break
      }
      case 'delText': {
        if (!deletedText) break
        const text = textContent(child)
        if (text) items.push({ kind: 'text', text, style })
        break
      }
      case 'tab':
        items.push({ kind: 'tab', style })
        break
      case 'br': {
        const type = attr(child, 'type', ns)
        items.push({ kind: type === 'page' ? 'pageBreak' : 'break', style })
        break
      }
      case 'cr':
        items.push({ kind: 'break', style })
        break
      case 'noBreakHyphen':
        items.push({ kind: 'text', text: '\u2011', style })
        break
      case 'softHyphen':
      case 'lastRenderedPageBreak':
      case 'instrText':
        break
      case 'drawing':
        readDrawing(child, context, style, items, allowImages, allowAnchors)
        break
      case 'pict':
      case 'object':
        if (context.storyDrawings && !hasDrawingPictureData(child)) {
          readStoryDrawingText(child, context, style, items)
        } else {
          note(context, 'drawing')
        }
        break
      case 'fldChar':
        break
      case 'footnoteReference':
      case 'endnoteReference':
        note(context, 'notes')
        break
      case 'commentReference':
        note(context, 'comments')
        break
      case 'sym': {
        const text = symbolRunText(attr(child, 'font', ns), attr(child, 'char', ns))
        if (text) items.push({ kind: 'text', text, style })
        else note(context, 'other')
        break
      }
      default:
        note(context, 'other')
    }
  } else if (child.local === 'AlternateContent') {
    // mc:AlternateContent holds duplicate fallbacks; count nothing extra.
  } else if (child.local === 'oMath' || child.local === 'oMathPara') {
    note(context, 'other')
  } else {
    note(context, 'other')
  }
}

function readParagraph(
  paragraph: XmlElement,
  context: ParseContext,
  options: {
    pageFields?: boolean
    skipNumbering?: boolean
    allowImages?: boolean
    allowAnchors?: boolean
    allowSections?: boolean
  } = {},
): { paragraph: Paragraph; section?: SectionInfo } {
  const ns = context.w
  const pPr = firstChild(paragraph, 'pPr', ns)
  const direct = parseParaProps(pPr, ns)
  const pStyle = attr(firstChild(pPr, 'pStyle', ns), 'val', ns)
  const markRPr = parseRunProps(firstChild(pPr, 'rPr', ns), ns, context.themeFonts)
  const resolved = resolveParagraphStyle(context.styles, pStyle, direct, markRPr)
  const allowImages = options.allowImages ?? true
  const allowAnchors = options.allowAnchors ?? false
  const prefix: InlineItem[] = []
  if (resolved.numbering) {
    if (options.skipNumbering) {
      note(context, 'numbering')
    } else {
      const applied = applyNumbering(context, resolved.numbering, resolved.baseRun)
      if (applied) {
        prefix.push(...applied.items)
        const level = applied.level
        if (level.left !== undefined && direct.left === undefined) {
          resolved.props.indentLeft = level.left
        }
        if (direct.firstLine === undefined) {
          if (level.hanging !== undefined) resolved.props.firstLine = -level.hanging
          else if (level.firstLine !== undefined) resolved.props.firstLine = level.firstLine
        }
        if ((level.justify === 'center' || level.justify === 'right') && applied.marker) {
          resolved.props.numberingMarker = {
            text: level.suffix === 'space' ? `${applied.marker} ` : applied.marker,
            justify: level.justify,
            style: applied.style,
          }
        }
        const tabs = resolved.props.tabs.filter(
          (tab) =>
            !(tab.kind === 'left' && Math.abs(tab.posTwips - resolved.props.indentLeft) < 0.01),
        )
        tabs.push({ kind: 'left', posTwips: resolved.props.indentLeft })
        resolved.props.tabs = tabs.sort((a, b) => a.posTwips - b.posTwips)
      }
    }
  }
  let pPrSect: XmlElement | undefined
  if (pPr) {
    pPrSect = firstChild(pPr, 'sectPr', ns)
    if (pPrSect && !options.allowSections) note(context, 'other')
  }

  const items: InlineItem[] = []
  const dynamicPageFields = options.pageFields === true
  type FieldFrame = {
    phase: 'instruction' | 'result'
    instruction: string
    resultItems: InlineItem[]
    style: RunStyle
    target: InlineItem[]
  }
  const parseInlineContainer = (container: XmlElement, baseTarget: InlineItem[]): void => {
    const fields: FieldFrame[] = []
    const currentTarget = (): InlineItem[] => {
      const top = fields[fields.length - 1]
      return top && top.phase === 'result' ? top.resultItems : baseTarget
    }
    const resolveField = (
      instruction: string,
      resultItems: InlineItem[],
      fallbackStyle: RunStyle,
      target: InlineItem[],
    ): void => {
      const token = (instruction.trim().split(/\s+/)[0] ?? '').toUpperCase()
      if (dynamicPageFields && (token === 'PAGE' || token === 'NUMPAGES')) {
        target.push({
          kind: 'pageField',
          field: token === 'PAGE' ? 'page' : 'totalPages',
          style: resultItems[0]?.style ?? fallbackStyle,
        })
        return
      }
      if (resultItems.length > 0) {
        target.push(...resultItems)
        return
      }
      note(context, 'fields')
    }
    const visitFieldRun = (run: XmlElement, revision?: RevisionMark): void => {
      const baseStyle = runStyleFor(run, context, resolved.baseRun)
      const style = revision
        ? revision.kind === 'insertion'
          ? { ...baseStyle, color: revision.color, underline: true }
          : revision.kind === 'deletion'
            ? { ...baseStyle, color: revision.color, strike: true }
            : revision.kind === 'moveTo'
              ? {
                  ...baseStyle,
                  color: revision.color,
                  underline: true,
                  underlineStyle: 'double' as const,
                }
              : {
                  ...baseStyle,
                  color: revision.color,
                  strike: true,
                  strikeStyle: 'double' as const,
                }
        : baseStyle
      if (style.hidden) return
      const deletedText = revision?.kind === 'deletion'
      for (const child of childElements(run)) {
        if (child.ns === ns) {
          switch (child.local) {
            case 'rPr':
              break
            case 'fldChar': {
              const kind = attr(child, 'fldCharType', ns)
              if (kind === 'begin') {
                fields.push({
                  phase: 'instruction',
                  instruction: '',
                  resultItems: [],
                  style,
                  target: currentTarget(),
                })
              } else if (kind === 'separate') {
                const frame = fields[fields.length - 1]
                if (frame && frame.phase === 'instruction') frame.phase = 'result'
                else note(context, 'fields')
              } else if (kind === 'end') {
                const frame = fields.pop()
                if (!frame) note(context, 'fields')
                else if (frame.phase !== 'result') note(context, 'fields')
                else resolveField(frame.instruction, frame.resultItems, frame.style, frame.target)
              }
              break
            }
            case 'instrText': {
              const frame = fields[fields.length - 1]
              if (frame && frame.phase === 'instruction') frame.instruction += textContent(child)
              break
            }
            default:
              readRunChild(
                child,
                context,
                style,
                currentTarget(),
                allowImages,
                allowAnchors,
                deletedText,
              )
          }
        } else {
          readRunChild(
            child,
            context,
            style,
            currentTarget(),
            allowImages,
            allowAnchors,
            deletedText,
          )
        }
      }
    }
    const resolveSimpleField = (field: XmlElement): void => {
      const instruction = attr(field, 'instr', ns) ?? ''
      const resultItems: InlineItem[] = []
      parseInlineContainer(field, resultItems)
      resolveField(instruction, resultItems, resolved.style, currentTarget())
    }
    const visitContainer = (element: XmlElement, revision?: RevisionMark): void => {
      for (const child of childElements(element)) {
        if (child.ns === ns) {
          switch (child.local) {
            case 'pPr':
            case 'bookmarkStart':
            case 'bookmarkEnd':
            case 'proofErr':
            case 'commentRangeStart':
            case 'commentRangeEnd':
              break
            case 'r':
              visitFieldRun(child, revision)
              break
            case 'hyperlink':
              visitContainer(child, revision)
              break
            case 'fldSimple':
              resolveSimpleField(child)
              break
            case 'ins':
            case 'del': {
              if (revision) {
                note(context, 'trackedChanges')
                break
              }
              const author = attr(child, 'author', ns)
              if (author === undefined) {
                note(context, 'trackedChanges')
                break
              }
              let authorIndex = context.revisionAuthors.get(author)
              if (authorIndex === undefined) {
                authorIndex = context.revisionAuthors.size
                context.revisionAuthors.set(author, authorIndex)
              }
              visitContainer(child, {
                kind: child.local === 'ins' ? 'insertion' : 'deletion',
                color: DOCX_REVISION_COLORS[authorIndex % DOCX_REVISION_COLORS.length],
              })
              break
            }
            case 'moveFrom':
            case 'moveTo': {
              if (revision) {
                note(context, 'trackedChanges')
                break
              }
              const author = attr(child, 'author', ns)
              if (author === undefined) {
                note(context, 'trackedChanges')
                break
              }
              visitContainer(child, {
                kind: child.local === 'moveFrom' ? 'moveFrom' : 'moveTo',
                color: '#008000',
              })
              break
            }
            case 'sdt': {
              const content = firstChild(child, 'sdtContent', ns)
              if (content && childElements(content).length > 0) {
                visitContainer(content, revision)
                break
              }
              const fallback = resolveSdtFallback(child, context)
              if (!fallback) {
                note(context, 'other')
                break
              }
              if (fallback.kind === 'text') {
                currentTarget().push({ kind: 'text', text: fallback.text, style: resolved.style })
                break
              }
              context.sdtFallbackDepth += 1
              try {
                for (const inner of fallback.elements) {
                  if (inner.ns !== ns) continue
                  if (inner.local === 'p') visitContainer(inner, revision)
                  else if (inner.local === 'r') visitFieldRun(inner, revision)
                }
              } finally {
                context.sdtFallbackDepth -= 1
              }
              break
            }
            case 'smartTag':
            case 'customXml':
              visitContainer(child, revision)
              break
            case 'smartTagPr':
            case 'customXmlPr':
              break
            default:
              note(context, 'other')
          }
        } else {
          note(context, 'other')
        }
      }
    }
    visitContainer(container)
    while (fields.length > 0) {
      const frame = fields.pop()!
      note(context, 'fields')
      if (frame.phase === 'result') frame.target.push(...frame.resultItems)
    }
  }
  parseInlineContainer(paragraph, items)

  return {
    paragraph: {
      props: resolved.props,
      style: resolved.style,
      items: [...prefix, ...items],
    },
    ...(pPrSect && options.allowSections ? { section: readSection(pPrSect, context) } : {}),
  }
}

const DEFAULT_CELL_MARGINS: CellMargins = { top: 0, right: 108, bottom: 0, left: 108 }

type TableBorders = CellBorders & { insideH?: BorderEdge; insideV?: BorderEdge }
type CellBorderOverrides = {
  top?: BorderEdge | null
  left?: BorderEdge | null
  bottom?: BorderEdge | null
  right?: BorderEdge | null
}

const BORDER_FALLBACK_DOUBLE = new Set([
  'doubleWave',
  'triple',
  'thinThickSmallGap',
  'thickThinSmallGap',
  'thinThickThinSmallGap',
  'thinThickMixed',
  'thickThinMixed',
  'thinThickThinMixed',
  'inset',
  'outset',
  'threeDEngrave',
])

const BORDER_FALLBACK_DASHED = new Set(['dotDash', 'dotDotDash', 'dashSmallGap', 'dashDotStroked'])

function borderStyleFallback(style: string): ParagraphBorderStyle {
  if (
    style === 'single' ||
    style === 'dashed' ||
    style === 'dotted' ||
    style === 'double' ||
    style === 'emboss' ||
    style === 'wave'
  ) {
    return style
  }
  if (style === 'threeDEmboss') return 'emboss'
  if (BORDER_FALLBACK_DOUBLE.has(style)) return 'double'
  if (BORDER_FALLBACK_DASHED.has(style)) return 'dashed'
  return 'single'
}

function parseBorderEdgeValue(
  element: XmlElement | undefined,
  ns: string,
): BorderEdge | null | undefined {
  if (!element) return undefined
  const style = attr(element, 'val', ns)
  if (!style) return undefined
  if (style === 'none' || style === 'nil') return null
  const rawWidth = Number(attr(element, 'sz', ns))
  const widthEighths = Number.isFinite(rawWidth) && rawWidth > 0 ? rawWidth : 4
  const rawColor = attr(element, 'color', ns)
  const color =
    rawColor && /^[0-9a-fA-F]{6}$/.test(rawColor) ? `#${rawColor.toLowerCase()}` : undefined
  return { style: borderStyleFallback(style), widthEighths, ...(color ? { color } : {}) }
}

function parseBorderEdge(element: XmlElement | undefined, ns: string): BorderEdge | undefined {
  return parseBorderEdgeValue(element, ns) ?? undefined
}

function borderSideElement(
  element: XmlElement,
  side: 'top' | 'left' | 'bottom' | 'right' | 'insideH' | 'insideV',
  ns: string,
): XmlElement | undefined {
  if (side === 'left') return firstChild(element, 'start', ns) ?? firstChild(element, 'left', ns)
  if (side === 'right') return firstChild(element, 'end', ns) ?? firstChild(element, 'right', ns)
  return firstChild(element, side, ns)
}

function parseBorderEdges(element: XmlElement | undefined, ns: string): TableBorders {
  if (!element) return {}
  const borders: TableBorders = {}
  for (const side of ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'] as const) {
    const edge = parseBorderEdge(borderSideElement(element, side, ns), ns)
    if (edge) borders[side] = edge
  }
  return borders
}

function parseCellBorderOverrides(
  element: XmlElement | undefined,
  ns: string,
): CellBorderOverrides {
  if (!element) return {}
  const borders: CellBorderOverrides = {}
  for (const side of ['top', 'left', 'bottom', 'right'] as const) {
    const edge = parseBorderEdgeValue(borderSideElement(element, side, ns), ns)
    if (edge !== undefined) borders[side] = edge
  }
  return borders
}

function parseShading(element: XmlElement | undefined, ns: string): string | undefined {
  if (!element) return undefined
  const pattern = patternShadingColor(element, ns)
  if (pattern) return pattern
  const fill = attr(element, 'fill', ns)
  if (fill && /^[0-9a-fA-F]{6}$/.test(fill)) return `#${fill.toLowerCase()}`
  return undefined
}

function parseMarginOverrides(element: XmlElement | undefined, ns: string): Partial<CellMargins> {
  const margins: Partial<CellMargins> = {}
  if (!element) return margins
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    const value = firstChild(element, side, ns)
    const raw = value ? Number(attr(value, 'w', ns)) : NaN
    if (Number.isFinite(raw) && raw >= 0) {
      margins[side] = raw
      continue
    }
    const alias = side === 'left' ? 'start' : side === 'right' ? 'end' : undefined
    const aliasValue = alias ? firstChild(element, alias, ns) : undefined
    const aliasRaw = aliasValue ? Number(attr(aliasValue, 'w', ns)) : NaN
    if (Number.isFinite(aliasRaw) && aliasRaw >= 0) margins[side] = aliasRaw
  }
  return margins
}

function parseMargins(element: XmlElement | undefined, ns: string, base: CellMargins): CellMargins {
  const margins: CellMargins = { ...base }
  if (!element) return margins
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    const value = firstChild(element, side, ns)
    const raw = value ? Number(attr(value, 'w', ns)) : NaN
    if (Number.isFinite(raw) && raw >= 0) {
      margins[side] = raw
      continue
    }
    const alias = side === 'left' ? 'start' : side === 'right' ? 'end' : undefined
    const aliasValue = alias ? firstChild(element, alias, ns) : undefined
    const aliasRaw = aliasValue ? Number(attr(aliasValue, 'w', ns)) : NaN
    if (Number.isFinite(aliasRaw) && aliasRaw >= 0) margins[side] = aliasRaw
  }
  return margins
}

function parseVerticalAlign(element: XmlElement | undefined, ns: string): VerticalAlign {
  const value = element ? attr(element, 'val', ns) : undefined
  if (value === 'center') return 'center'
  if (value === 'bottom') return 'bottom'
  return 'top'
}

function readTable(tbl: XmlElement, context: ParseContext): Table | null {
  const ns = context.w
  const tblPr = firstChild(tbl, 'tblPr', ns)
  const tableStyleId =
    attr(tblPr ? firstChild(tblPr, 'tblStyle', ns) : undefined, 'val', ns) ??
    context.styles.defaultTableStyleId
  const tableStyle = tableStyleId ? resolveTableStyle(context.styles, tableStyleId) : undefined
  const styleProps = tableStyle?.props ?? {}
  const directTableMargins = parseMarginOverrides(
    tblPr ? firstChild(tblPr, 'tblCellMar', ns) : undefined,
    ns,
  )
  const tableMargins: CellMargins = {
    ...DEFAULT_CELL_MARGINS,
    ...(styleProps.margins ?? {}),
    ...directTableMargins,
  }
  const directTableShading = parseShading(tblPr ? firstChild(tblPr, 'shd', ns) : undefined, ns)
  const tableShading = directTableShading ?? styleProps.shading
  const directTableBorders = parseBorderEdges(
    tblPr ? firstChild(tblPr, 'tblBorders', ns) : undefined,
    ns,
  )
  const tableBorders = { ...(styleProps.borders ?? {}), ...directTableBorders }
  const alignment =
    parseTableAlignment(attr(tblPr ? firstChild(tblPr, 'jc', ns) : undefined, 'val', ns)) ??
    styleProps.alignment
  const indentRaw = Number(attr(tblPr ? firstChild(tblPr, 'tblInd', ns) : undefined, 'w', ns))
  const indentTwips =
    Number.isFinite(indentRaw) && indentRaw !== 0 ? indentRaw : styleProps.indentTwips
  const tableLook = parseTableLook(tblPr ? firstChild(tblPr, 'tblLook', ns) : undefined, ns)
  const autoFit =
    attr(tblPr ? firstChild(tblPr, 'tblLayout', ns) : undefined, 'type', ns) === 'autofit'

  const gridElement = firstChild(tbl, 'tblGrid', ns)
  const gridTwips: number[] = []
  if (gridElement) {
    for (const col of childElements(gridElement, 'gridCol', ns)) {
      const raw = Number(attr(col, 'w', ns))
      if (Number.isFinite(raw) && raw > 0) gridTwips.push(raw)
    }
  }

  const rows: TableRow[] = []
  const overrides: CellBorderOverrides[][] = []
  const directShadingList: Array<Array<string | undefined>> = []
  const directMarginsList: Array<Array<Partial<CellMargins>>> = []
  const directVerticalAlignList: Array<Array<VerticalAlign | undefined>> = []
  const rowBordersList: TableBorders[] = []
  const rowElements: XmlElement[] = []
  const collectRows = (element: XmlElement): void => {
    for (const child of childElements(element)) {
      if (child.ns !== ns) continue
      if (child.local === 'tr') {
        rowElements.push(child)
      } else if (child.local === 'sdt') {
        const content = firstChild(child, 'sdtContent', ns)
        if (content) collectRows(content)
        else note(context, 'other')
      } else if (child.local === 'customXml' || child.local === 'smartTag') {
        collectRows(child)
      }
    }
  }
  collectRows(tbl)
  for (const tr of rowElements) {
    const trPr = firstChild(tr, 'trPr', ns)
    const tblPrEx = firstChild(tr, 'tblPrEx', ns)
    const rowBorders = parseBorderEdges(
      tblPrEx ? firstChild(tblPrEx, 'tblBorders', ns) : undefined,
      ns,
    )
    const rowMargins = parseMargins(
      tblPrEx ? firstChild(tblPrEx, 'tblCellMar', ns) : undefined,
      ns,
      tableMargins,
    )
    const heightElement = firstChild(trPr, 'trHeight', ns)
    const storedRaw = Number(attr(heightElement, 'val', ns))
    const heightRuleValue = attr(heightElement, 'hRule', ns)
    const heightRule =
      heightRuleValue === 'atLeast' || heightRuleValue === 'exact' ? heightRuleValue : undefined
    const cantSplitElement = firstChild(trPr, 'cantSplit', ns)
    const canSplit = cantSplitElement ? !toggle(cantSplitElement, ns) : true
    const headerElement = firstChild(trPr, 'tblHeader', ns)
    const headerValue = attr(headerElement, 'val', ns)
    const row: TableRow = {
      cells: [],
      isHeader:
        Boolean(headerElement) &&
        !(headerValue === '0' || headerValue === 'false' || headerValue === 'off'),
      canSplit,
      ...(heightRule ? { heightRule } : {}),
      ...(Number.isFinite(storedRaw) && storedRaw > 0 ? { storedHeightTwips: storedRaw } : {}),
    }
    const rowOverrides: CellBorderOverrides[] = []
    const rowDirectShading: Array<string | undefined> = []
    const rowDirectMargins: Array<Partial<CellMargins>> = []
    const rowDirectVerticalAlign: Array<VerticalAlign | undefined> = []
    const gridBeforeRaw = Number(attr(firstChild(trPr, 'gridBefore', ns), 'val', ns))
    const gridBefore = Number.isInteger(gridBeforeRaw) && gridBeforeRaw > 0 ? gridBeforeRaw : 0
    let colStart = gridBefore
    const cellElements: XmlElement[] = []
    const collectCells = (element: XmlElement): void => {
      for (const child of childElements(element)) {
        if (child.ns !== ns) continue
        if (child.local === 'tc') cellElements.push(child)
        else if (child.local === 'customXml' || child.local === 'smartTag') collectCells(child)
        else if (child.local === 'sdt') {
          const content = firstChild(child, 'sdtContent', ns)
          if (content) collectCells(content)
          else note(context, 'other')
        }
      }
    }
    collectCells(tr)
    for (const tc of cellElements) {
      const tcPr = firstChild(tc, 'tcPr', ns)
      const spanRaw = Number(attr(firstChild(tcPr, 'gridSpan', ns), 'val', ns))
      const colSpan = Number.isFinite(spanRaw) && spanRaw > 0 ? Math.floor(spanRaw) : 1
      const mergeElement = firstChild(tcPr, 'vMerge', ns)
      const vMerge: TableCell['vMerge'] = !mergeElement
        ? 'none'
        : attr(mergeElement, 'val', ns) === 'restart'
          ? 'restart'
          : 'continue'
      const widthRaw = Number(attr(firstChild(tcPr, 'tcW', ns), 'w', ns))
      const widthTwips = Number.isFinite(widthRaw) && widthRaw > 0 ? widthRaw : 0
      const directMargins = parseMarginOverrides(
        tcPr ? firstChild(tcPr, 'tcMar', ns) : undefined,
        ns,
      )
      const margins: CellMargins = { ...rowMargins, ...directMargins }
      const cellShading = parseShading(tcPr ? firstChild(tcPr, 'shd', ns) : undefined, ns)
      const override = parseCellBorderOverrides(
        tcPr ? firstChild(tcPr, 'tcBorders', ns) : undefined,
        ns,
      )
      const vAlignElement = tcPr ? firstChild(tcPr, 'vAlign', ns) : undefined
      const directVerticalAlign = vAlignElement ? parseVerticalAlign(vAlignElement, ns) : undefined
      const verticalAlign = directVerticalAlign ?? styleProps.verticalAlign ?? 'top'
      const paragraphs: Paragraph[] = []
      const readCellChild = (cellChild: XmlElement): void => {
        if (cellChild.ns !== ns) {
          note(context, 'other')
          return
        }
        switch (cellChild.local) {
          case 'tcPr':
            break
          case 'p':
            paragraphs.push(readParagraph(cellChild, context).paragraph)
            break
          case 'tbl':
            note(context, 'table')
            break
          case 'sdt': {
            const content = firstChild(cellChild, 'sdtContent', ns)
            if (content && childElements(content).length > 0) {
              for (const inner of childElements(content)) readCellChild(inner)
              break
            }
            const fallback = resolveSdtFallback(cellChild, context)
            if (!fallback) {
              note(context, 'other')
              break
            }
            if (fallback.kind === 'text') {
              paragraphs.push(fallbackParagraph(fallback.text, context))
            } else {
              context.sdtFallbackDepth += 1
              try {
                for (const inner of fallback.elements) readCellChild(inner)
              } finally {
                context.sdtFallbackDepth -= 1
              }
            }
            break
          }
          case 'customXml':
            for (const inner of childElements(cellChild)) {
              if (inner.ns === ns && inner.local === 'customXmlPr') continue
              readCellChild(inner)
            }
            break
          case 'smartTag':
            for (const inner of childElements(cellChild)) {
              if (inner.ns === ns && inner.local === 'smartTagPr') continue
              readCellChild(inner)
            }
            break
          default:
            note(context, 'other')
        }
      }
      for (const child of childElements(tc)) readCellChild(child)
      const cell: TableCell = {
        colStart,
        colSpan,
        vMerge,
        widthTwips,
        margins,
        borders: {},
        ...((cellShading ?? tableShading) ? { shading: cellShading ?? tableShading } : {}),
        verticalAlign,
        paragraphs,
      }
      row.cells.push(cell)
      rowOverrides.push(override)
      rowDirectShading.push(cellShading)
      rowDirectMargins.push(directMargins)
      rowDirectVerticalAlign.push(directVerticalAlign)
      colStart += colSpan
    }
    rows.push(row)
    overrides.push(rowOverrides)
    directShadingList.push(rowDirectShading)
    directMarginsList.push(rowDirectMargins)
    directVerticalAlignList.push(rowDirectVerticalAlign)
    rowBordersList.push(rowBorders)
  }

  if (gridTwips.length === 0) {
    const columnCount = rows.reduce(
      (max, row) =>
        Math.max(
          max,
          row.cells.reduce((sum, cell) => sum + cell.colSpan, 0),
        ),
      0,
    )
    for (let i = 0; i < columnCount; i += 1) gridTwips.push(0)
    for (const cell of rows[0]?.cells ?? []) {
      const share =
        cell.widthTwips > 0 ? Math.round(cell.widthTwips / Math.max(1, cell.colSpan)) : 0
      for (let offset = 0; offset < cell.colSpan; offset += 1) {
        const index = cell.colStart + offset
        if (index < gridTwips.length && share > 0) gridTwips[index] = share
      }
    }
    const known = gridTwips.filter((width) => width > 0)
    const fallback =
      known.length > 0 ? Math.round(known.reduce((a, b) => a + b, 0) / known.length) : 1440
    for (let i = 0; i < gridTwips.length; i += 1) {
      if (gridTwips[i] <= 0) gridTwips[i] = fallback
    }
  }
  const columnCount = gridTwips.length

  if (tableStyle && rows.length > 0) {
    const lastRowIndex = rows.length - 1
    for (let r = 0; r < rows.length; r += 1) {
      const row = rows[r]
      for (let c = 0; c < row.cells.length; c += 1) {
        const cell = row.cells[c]
        const isFirstRow = r === 0
        const isLastRow = r === lastRowIndex
        const isFirstCol = cell.colStart === 0
        const isLastCol = cell.colStart + cell.colSpan >= columnCount
        const types: string[] = []
        if (
          !tableLook.noHBand &&
          !(tableLook.firstRow && isFirstRow) &&
          !(tableLook.lastRow && isLastRow)
        ) {
          const bandRow = tableLook.firstRow ? r - 1 : r
          types.push(bandRow % 2 === 0 ? 'band1Horz' : 'band2Horz')
        }
        if (
          !tableLook.noVBand &&
          !(tableLook.firstColumn && isFirstCol) &&
          !(tableLook.lastColumn && isLastCol)
        ) {
          const bandCol = tableLook.firstColumn ? cell.colStart - 1 : cell.colStart
          types.push(bandCol % 2 === 0 ? 'band1Vert' : 'band2Vert')
        }
        if (tableLook.firstRow && isFirstRow) types.push('firstRow')
        if (tableLook.lastRow && isLastRow) types.push('lastRow')
        if (tableLook.firstColumn && isFirstCol) types.push('firstCol')
        if (tableLook.lastColumn && isLastCol) types.push('lastCol')
        if (tableLook.firstRow && isFirstRow && tableLook.firstColumn && isFirstCol) {
          types.push('nwCell')
        }
        if (tableLook.firstRow && isFirstRow && tableLook.lastColumn && isLastCol) {
          types.push('neCell')
        }
        if (tableLook.lastRow && isLastRow && tableLook.firstColumn && isFirstCol) {
          types.push('swCell')
        }
        if (tableLook.lastRow && isLastRow && tableLook.lastColumn && isLastCol) {
          types.push('seCell')
        }
        let styleOverride: CellBorderOverrides = {}
        const directShading = directShadingList[r][c]
        const directMargins = directMarginsList[r][c]
        const directVerticalAlign = directVerticalAlignList[r][c]
        for (const type of types) {
          const conditional = tableStyle.conditionals.get(type)
          if (!conditional) continue
          if (
            conditional.shading !== undefined &&
            directShading === undefined &&
            directTableShading === undefined
          ) {
            cell.shading = conditional.shading
          }
          if (conditional.margins) {
            cell.margins = { ...cell.margins, ...conditional.margins, ...directMargins }
          }
          if (conditional.verticalAlign !== undefined && directVerticalAlign === undefined) {
            cell.verticalAlign = conditional.verticalAlign
          }
          if (conditional.borders) {
            styleOverride = {
              ...styleOverride,
              ...(conditional.borders.top !== undefined ? { top: conditional.borders.top } : {}),
              ...(conditional.borders.left !== undefined ? { left: conditional.borders.left } : {}),
              ...(conditional.borders.bottom !== undefined
                ? { bottom: conditional.borders.bottom }
                : {}),
              ...(conditional.borders.right !== undefined
                ? { right: conditional.borders.right }
                : {}),
            }
          }
        }
        overrides[r][c] = { ...styleOverride, ...overrides[r][c] }
      }
    }
  }

  for (let r = 0; r < rows.length; r += 1) {
    const row = rows[r]
    for (let c = 0; c < row.cells.length; c += 1) {
      const cell = row.cells[c]
      const override = overrides[r][c]
      const isLastRow = r === rows.length - 1
      const isLastCol = cell.colStart + cell.colSpan >= columnCount
      const rowBorders = rowBordersList[r]
      const nextRowBorders = rowBordersList[r + 1]
      const baseTop = rowBorders.top ?? (r === 0 ? tableBorders.top : tableBorders.insideH)
      const baseBottom = isLastRow
        ? (rowBorders.bottom ?? tableBorders.bottom)
        : (nextRowBorders?.top ?? tableBorders.insideH)
      const interiorVertical = rowBorders.left ?? tableBorders.insideV
      const baseLeft =
        cell.colStart === 0 ? (rowBorders.left ?? tableBorders.left) : interiorVertical
      const baseRight = isLastCol ? (rowBorders.right ?? tableBorders.right) : interiorVertical
      const resolveBorder = (value: BorderEdge | null | undefined, base: BorderEdge | undefined) =>
        value === null ? undefined : (value ?? base)
      const top = resolveBorder(override.top, baseTop)
      const left = resolveBorder(override.left, baseLeft)
      const bottom = resolveBorder(override.bottom, baseBottom)
      const right = resolveBorder(override.right, baseRight)
      cell.borders = {
        ...(top ? { top } : {}),
        ...(left ? { left } : {}),
        ...(bottom ? { bottom } : {}),
        ...(right ? { right } : {}),
      }
    }
  }

  return {
    gridTwips,
    ...(autoFit ? { autoFit: true } : {}),
    rows,
    margins: tableMargins,
    ...(alignment ? { alignment } : {}),
    ...(indentTwips !== undefined ? { indentTwips } : {}),
    ...(tableShading ? { shading: tableShading } : {}),
  }
}

const SUPPORTED_NUMBER_FORMATS = new Set<NumberingFormat>([
  'bullet',
  'decimal',
  'decimalZero',
  'decimalEnclosedCircle',
  'none',
  'lowerLetter',
  'upperLetter',
  'lowerRoman',
  'upperRoman',
  'ordinal',
  'cardinalText',
  'ordinalText',
])

function parseNumberingLevel(
  element: XmlElement,
  ns: string,
  themeFonts?: ThemeFonts,
  pictures?: Map<string, NumberingPicture>,
): NumberingLevel | undefined {
  const formatValue = attr(firstChild(element, 'numFmt', ns), 'val', ns)
  if (!formatValue || !SUPPORTED_NUMBER_FORMATS.has(formatValue as NumberingFormat)) {
    return undefined
  }
  const suffixValue = attr(firstChild(element, 'suff', ns), 'val', ns)
  if (suffixValue !== undefined && !['tab', 'space', 'nothing'].includes(suffixValue)) {
    return undefined
  }
  const suffix = (suffixValue ?? 'tab') as NumberingLevel['suffix']
  const justifyValue = attr(firstChild(element, 'lvlJc', ns), 'val', ns)
  const justify =
    justifyValue === 'center'
      ? 'center'
      : justifyValue === 'right' || justifyValue === 'end'
        ? 'right'
        : justifyValue === 'left' || justifyValue === 'start'
          ? 'left'
          : undefined
  const legalElement = firstChild(element, 'isLgl', ns)
  const legal = legalElement ? toggle(legalElement, ns) : false
  const startRaw = Number(attr(firstChild(element, 'start', ns), 'val', ns))
  const start = Number.isFinite(startRaw) ? startRaw : 1
  const runProps = parseRunProps(firstChild(element, 'rPr', ns), ns, themeFonts)
  let text = attr(firstChild(element, 'lvlText', ns), 'val', ns) ?? ''
  const pictureBulletId = attr(firstChild(element, 'lvlPicBulletId', ns), 'val', ns)
  const picture =
    formatValue === 'bullet' && pictureBulletId !== undefined
      ? pictures?.get(pictureBulletId)
      : undefined
  if (formatValue === 'bullet') {
    const family = runProps.family?.trim() ?? ''
    const readable = /[•◦▪▫■□●○➢✓❖]/.test(text)
    const needsFallback =
      pictureBulletId !== undefined ||
      !text.trim() ||
      /[\uE000-\uF8FF]/.test(text) ||
      (/^(symbol|wingdings|webdings)/i.test(family) && !readable)
    if (needsFallback) {
      text = '•'
      delete runProps.family
    }
  }
  const level: NumberingLevel = {
    format: formatValue as NumberingFormat,
    text,
    start,
    suffix,
    ...(justify ? { justify } : {}),
    ...(legal ? { legal: true } : {}),
    runProps,
    ...(picture ? { picture } : {}),
  }
  const pPr = firstChild(element, 'pPr', ns)
  const ind = pPr ? firstChild(pPr, 'ind', ns) : undefined
  if (ind) {
    const left = attr(ind, 'left', ns) ?? attr(ind, 'start', ns)
    if (left !== undefined && Number.isFinite(Number(left))) level.left = Number(left)
    const hanging = attr(ind, 'hanging', ns)
    const firstLine = attr(ind, 'firstLine', ns)
    if (hanging !== undefined && Number.isFinite(Number(hanging))) {
      level.hanging = Number(hanging)
    } else if (firstLine !== undefined && Number.isFinite(Number(firstLine))) {
      level.firstLine = Number(firstLine)
    }
  }
  return level
}

function parseNumbering(
  xml: XmlElement | undefined,
  ns: string,
  styles?: StyleSheet,
  themeFonts?: ThemeFonts,
  imageRelations?: Map<string, EmbeddedImage>,
): NumberingSheet {
  const sheet: NumberingSheet = { byNumId: new Map() }
  if (!xml) return sheet
  const pictures = new Map<string, NumberingPicture>()
  for (const pictureElement of childElements(xml, 'numPicBullet', ns)) {
    const id = attr(pictureElement, 'numPicBulletId', ns)
    if (id === undefined) continue
    const imageData = findDescendant(pictureElement, 'imagedata')
    const relId = imageData
      ? (attr(imageData, 'id', RELATIONSHIP_NS) ??
        attr(imageData, 'id') ??
        attr(imageData, 'embed', RELATIONSHIP_NS) ??
        attr(imageData, 'embed'))
      : undefined
    const image = relId ? imageRelations?.get(relId) : undefined
    if (!image) continue
    const shape = findDescendant(pictureElement, 'shape')
    const style = shape ? attr(shape, 'style') : undefined
    const parsePt = (name: string): number | undefined => {
      if (!style) return undefined
      const match = new RegExp(`(?:^|;)\\s*${name}\\s*:\\s*([0-9.]+)pt`, 'i').exec(style)
      if (!match) return undefined
      const value = Number(match[1])
      return Number.isFinite(value) && value > 0 ? Math.round(value * 20) : undefined
    }
    const widthTwips = parsePt('width')
    const heightTwips = parsePt('height')
    pictures.set(id, {
      image,
      ...(widthTwips !== undefined ? { widthTwips } : {}),
      ...(heightTwips !== undefined ? { heightTwips } : {}),
    })
  }
  const abstracts = new Map<string, Map<number, NumberingLevel>>()
  const abstractLinks = new Map<string, string>()
  for (const abstractElement of childElements(xml, 'abstractNum', ns)) {
    const abstractId = attr(abstractElement, 'abstractNumId', ns)
    if (abstractId === undefined) continue
    const levels = new Map<number, NumberingLevel>()
    for (const levelElement of childElements(abstractElement, 'lvl', ns)) {
      const ilvl = Number(attr(levelElement, 'ilvl', ns))
      if (!Number.isInteger(ilvl) || ilvl < 0) continue
      const level = parseNumberingLevel(levelElement, ns, themeFonts, pictures)
      if (level) levels.set(ilvl, level)
    }
    abstracts.set(abstractId, levels)
    const styleLink = attr(firstChild(abstractElement, 'numStyleLink', ns), 'val', ns)
    if (styleLink) abstractLinks.set(abstractId, styleLink)
  }
  const numElements = childElements(xml, 'num', ns)
  const abstractByNumId = new Map<string, string>()
  for (const numElement of numElements) {
    const numId = attr(numElement, 'numId', ns)
    const abstractId = attr(firstChild(numElement, 'abstractNumId', ns), 'val', ns)
    if (numId !== undefined && abstractId !== undefined) abstractByNumId.set(numId, abstractId)
  }
  const resolveAbstractLevels = (
    abstractId: string,
    seen: Set<string>,
  ): Map<number, NumberingLevel> => {
    const own = abstracts.get(abstractId)
    const styleId = abstractLinks.get(abstractId)
    if (!styleId || seen.has(abstractId)) return own ?? new Map()
    const nextSeen = new Set(seen)
    nextSeen.add(abstractId)
    const style = styles?.styles.get(styleId)
    const linkedNumId = style?.pPr.numId
    const linkedAbstractId = linkedNumId ? abstractByNumId.get(linkedNumId) : undefined
    if (!linkedAbstractId) return own ?? new Map()
    const resolved = resolveAbstractLevels(linkedAbstractId, nextSeen)
    if (resolved.size > 0) abstracts.set(abstractId, new Map(resolved))
    return abstracts.get(abstractId) ?? new Map()
  }
  for (const abstractId of abstractLinks.keys()) resolveAbstractLevels(abstractId, new Set())
  for (const numElement of numElements) {
    const numId = attr(numElement, 'numId', ns)
    if (numId === undefined) continue
    const abstractId = attr(firstChild(numElement, 'abstractNumId', ns), 'val', ns)
    const base = abstractId !== undefined ? abstracts.get(abstractId) : undefined
    if (!base) continue
    const levels = new Map<number, NumberingLevel>()
    for (const [ilvl, level] of base) levels.set(ilvl, { ...level })
    for (const overrideElement of childElements(numElement, 'lvlOverride', ns)) {
      const ilvl = Number(attr(overrideElement, 'ilvl', ns))
      if (!Number.isInteger(ilvl) || ilvl < 0) continue
      const overrideLevelElement = firstChild(overrideElement, 'lvl', ns)
      if (overrideLevelElement) {
        const parsed = parseNumberingLevel(overrideLevelElement, ns, themeFonts, pictures)
        if (parsed) levels.set(ilvl, parsed)
        else levels.delete(ilvl)
      }
      const overrideStart = Number(
        attr(firstChild(overrideElement, 'startOverride', ns), 'val', ns),
      )
      if (Number.isFinite(overrideStart)) {
        const existing = levels.get(ilvl)
        if (existing) levels.set(ilvl, { ...existing, start: overrideStart })
      }
    }
    sheet.byNumId.set(numId, levels)
  }
  return sheet
}

function numberToLetters(value: number, upper: boolean): string {
  let remaining = Math.max(1, Math.floor(value))
  let out = ''
  while (remaining > 0) {
    remaining -= 1
    out = String.fromCharCode((upper ? 65 : 97) + (remaining % 26)) + out
    remaining = Math.floor(remaining / 26)
  }
  return out
}

function numberToRoman(value: number, upper: boolean): string {
  if (!Number.isFinite(value) || value <= 0 || value > 3999) return String(Math.floor(value))
  let remaining = Math.floor(value)
  const steps: Array<[number, string]> = [
    [1000, 'M'],
    [900, 'CM'],
    [500, 'D'],
    [400, 'CD'],
    [100, 'C'],
    [90, 'XC'],
    [50, 'L'],
    [40, 'XL'],
    [10, 'X'],
    [9, 'IX'],
    [5, 'V'],
    [4, 'IV'],
    [1, 'I'],
  ]
  let out = ''
  for (const [amount, letters] of steps) {
    while (remaining >= amount) {
      out += letters
      remaining -= amount
    }
  }
  return upper ? out : out.toLowerCase()
}

function formatNumberValue(value: number, format: NumberingFormat): string {
  switch (format) {
    case 'decimal':
      return String(value)
    case 'decimalZero':
      return String(value).padStart(2, '0')
    case 'decimalEnclosedCircle': {
      const integer = Math.trunc(value)
      if (integer >= 1 && integer <= 20) return String.fromCodePoint(0x2460 + integer - 1)
      if (integer >= 21 && integer <= 35) return String.fromCodePoint(0x3251 + integer - 21)
      if (integer >= 36 && integer <= 50) return String.fromCodePoint(0x32b1 + integer - 36)
      return String(value)
    }
    case 'none':
      return ''
    case 'lowerLetter':
      return numberToLetters(value, false)
    case 'upperLetter':
      return numberToLetters(value, true)
    case 'lowerRoman':
      return numberToRoman(value, false)
    case 'upperRoman':
      return numberToRoman(value, true)
    case 'ordinal':
    case 'cardinalText':
    case 'ordinalText':
      return formatNumber(value, format) ?? ''
    default:
      return ''
  }
}

function formatNumberPattern(
  pattern: string,
  levels: Map<number, NumberingLevel>,
  counters: Map<number, number>,
  legal = false,
): string {
  return pattern.replace(/%([1-9])/g, (match, digit: string) => {
    const index = Number(digit) - 1
    const level = levels.get(index)
    if (!level) return match
    if (level.format === 'bullet') return level.text
    const value = counters.get(index) ?? level.start
    return formatNumberValue(value, legal ? 'decimal' : level.format)
  })
}

function applyNumbering(
  context: ParseContext,
  numbering: { numId: string; level: number },
  baseRun: RawRunProps,
): { level: NumberingLevel; items: InlineItem[]; marker: string; style: RunStyle } | undefined {
  const levels = context.numbering.byNumId.get(numbering.numId)
  const level = levels?.get(numbering.level)
  if (!levels || !level) {
    note(context, 'numbering')
    return undefined
  }
  let counters = context.counters.get(numbering.numId)
  if (!counters) {
    counters = new Map()
    context.counters.set(numbering.numId, counters)
  }
  const previous = counters.get(numbering.level)
  const value = previous === undefined ? level.start : previous + 1
  counters.set(numbering.level, value)
  for (const key of Array.from(counters.keys())) {
    if (key > numbering.level) counters.delete(key)
  }
  const marker =
    level.format === 'bullet'
      ? level.text
      : formatNumberPattern(level.text, levels, counters, level.legal === true)
  const style = resolveRunStyle(mergeRun(baseRun, level.runProps))
  if (level.picture) {
    const { image, widthTwips, heightTwips } = level.picture
    let assetId = context.imageAssetByPath.get(image.path)
    if (!assetId) {
      assetId = `image-${context.imageAssets.length + 1}`
      context.imageAssets.push({ id: assetId, mediaType: image.mediaType, bytes: image.bytes })
      context.imageAssetByPath.set(image.path, assetId)
    }
    const items: InlineItem[] = [
      {
        kind: 'image',
        assetId,
        widthTwips: widthTwips ?? 240,
        heightTwips: heightTwips ?? 240,
        style,
      },
    ]
    if (level.suffix === 'space') items.push({ kind: 'text', text: ' ', style })
    if (level.suffix === 'tab') items.push({ kind: 'tab', style })
    return { level, items, marker: '', style }
  }
  const items: InlineItem[] = []
  if (marker) {
    items.push({
      kind: 'text',
      text: level.suffix === 'space' ? `${marker} ` : marker,
      style,
    })
  }
  if (level.suffix === 'tab') items.push({ kind: 'tab', style })
  return { level, items, marker, style }
}

type HeaderFooterReference = { type: string; id: string }

type SectionInfo = {
  page: PageGeometry
  headers: HeaderFooterReference[]
  footers: HeaderFooterReference[]
  differentFirstPage: boolean
  breakType: string
  pageBorders?: PageBorders
  pageNumberFormat?: NumberFormat
  pageNumberStart?: number
  lineNumbering?: SectionLineNumbering
}

const SUPPORTED_PAGE_NUMBER_FORMATS = new Set<NumberFormat>([
  'decimal',
  'decimalZero',
  'decimalEnclosedCircle',
  'upperRoman',
  'lowerRoman',
  'upperLetter',
  'lowerLetter',
  'ordinal',
  'cardinalText',
  'ordinalText',
])

function readSection(sectPr: XmlElement, context: ParseContext): SectionInfo {
  const ns = context.w
  const page: PageGeometry = {
    widthTwips: 12240,
    heightTwips: 15840,
    marginTop: 1440,
    marginRight: 1440,
    marginBottom: 1440,
    marginLeft: 1440,
    headerDistanceTwips: 720,
    footerDistanceTwips: 720,
  }
  const pgSz = firstChild(sectPr, 'pgSz', ns)
  if (pgSz) {
    const width = Number(attr(pgSz, 'w', ns))
    const height = Number(attr(pgSz, 'h', ns))
    if (Number.isFinite(width) && width > 0) page.widthTwips = width
    if (Number.isFinite(height) && height > 0) page.heightTwips = height
  }
  const pgMar = firstChild(sectPr, 'pgMar', ns)
  if (pgMar) {
    for (const key of ['top', 'right', 'bottom', 'left'] as const) {
      const value = Number(attr(pgMar, key, ns))
      if (Number.isFinite(value) && value >= 0) {
        const field = `margin${key[0].toUpperCase()}${key.slice(1)}` as
          | 'marginTop'
          | 'marginRight'
          | 'marginBottom'
          | 'marginLeft'
        page[field] = value
      }
    }
    const headerDistance = Number(attr(pgMar, 'header', ns))
    if (Number.isFinite(headerDistance) && headerDistance >= 0) {
      page.headerDistanceTwips = headerDistance
    }
    const footerDistance = Number(attr(pgMar, 'footer', ns))
    if (Number.isFinite(footerDistance) && footerDistance >= 0) {
      page.footerDistanceTwips = footerDistance
    }
    const gutter = Number(attr(pgMar, 'gutter', ns))
    if (Number.isFinite(gutter) && gutter > 0) {
      if (context.gutterAtTop) {
        page.marginTop += gutter
        page.headerDistanceTwips += gutter
      } else {
        page.marginLeft += gutter
      }
    }
  }
  const pgBorders = firstChild(sectPr, 'pgBorders', ns)
  let pageBorders: PageBorders | undefined
  if (pgBorders) {
    const offsetValue = attr(pgBorders, 'offsetFrom', ns)
    const offsetFrom = offsetValue === 'text' || offsetValue === 'margin' ? 'text' : 'page'
    const borders: PageBorders = { offsetFrom }
    for (const side of ['top', 'left', 'bottom', 'right'] as const) {
      const edge = firstChild(pgBorders, side, ns)
      if (!edge) continue
      const kind = attr(edge, 'val', ns)
      if (!kind || kind === 'none' || kind === 'nil') continue
      const size = Number(attr(edge, 'sz', ns))
      const space = Number(attr(edge, 'space', ns))
      const color = attr(edge, 'color', ns)
      if (!Number.isFinite(size) || size <= 0) continue
      borders[side] = {
        style: borderStyleFallback(kind),
        widthEighths: size,
        ...(color && /^[0-9a-fA-F]{6}$/.test(color) ? { color: `#${color.toLowerCase()}` } : {}),
        spacePt: Number.isFinite(space) && space >= 0 ? space : 0,
      }
    }
    if (borders.top || borders.left || borders.bottom || borders.right) {
      pageBorders = borders
    }
  }
  const headers: HeaderFooterReference[] = []
  const footers: HeaderFooterReference[] = []
  for (const child of childElements(sectPr)) {
    if (child.ns !== ns) continue
    if (child.local !== 'headerReference' && child.local !== 'footerReference') continue
    const type = attr(child, 'type', ns) ?? 'default'
    const id = attr(child, 'id', RELATIONSHIP_NS) ?? attr(child, 'id') ?? ''
    if (child.local === 'headerReference') headers.push({ type, id })
    else footers.push({ type, id })
  }
  const titlePageElement = firstChild(sectPr, 'titlePg', ns)
  const differentFirstPage = titlePageElement ? toggle(titlePageElement, ns) : false
  const typeElement = firstChild(sectPr, 'type', ns)
  const breakType = attr(typeElement, 'val', ns) ?? 'nextPage'
  let pageNumberFormat: NumberFormat | undefined
  let pageNumberStart: number | undefined
  const pgNumType = firstChild(sectPr, 'pgNumType', ns)
  if (pgNumType) {
    const formatValue = attr(pgNumType, 'fmt', ns)
    if (formatValue !== undefined) {
      if (SUPPORTED_PAGE_NUMBER_FORMATS.has(formatValue as NumberFormat)) {
        pageNumberFormat = formatValue as NumberFormat
      } else {
        note(context, 'other')
      }
    }
    const startValue = attr(pgNumType, 'start', ns)
    if (startValue !== undefined) {
      const start = Number(startValue)
      if (Number.isInteger(start) && start > 0) pageNumberStart = start
      else note(context, 'other')
    }
  }
  let lineNumbering: SectionLineNumbering | undefined
  const lnNumType = firstChild(sectPr, 'lnNumType', ns)
  if (lnNumType) {
    const startRaw = Number(attr(lnNumType, 'start', ns))
    const start = Number.isFinite(startRaw) && startRaw >= 0 ? Math.floor(startRaw) : 0
    const countRaw = Number(attr(lnNumType, 'countBy', ns))
    const countBy = Number.isFinite(countRaw) && countRaw > 0 ? Math.floor(countRaw) : 1
    const distanceRaw = Number(attr(lnNumType, 'distance', ns))
    const distanceTwips = Number.isFinite(distanceRaw) && distanceRaw >= 0 ? distanceRaw : 360
    const restartValue = attr(lnNumType, 'restart', ns)
    const restart =
      restartValue === 'continuous'
        ? 'continuous'
        : restartValue === 'newSection'
          ? 'newSection'
          : 'newPage'
    lineNumbering = {
      start,
      countBy,
      distanceTwips,
      restart,
      style: resolveParagraphStyle(context.styles, undefined, {}, {}).style,
    }
  }
  return {
    page,
    headers,
    footers,
    differentFirstPage,
    breakType,
    ...(pageBorders ? { pageBorders } : {}),
    ...(pageNumberFormat ? { pageNumberFormat } : {}),
    ...(pageNumberStart !== undefined ? { pageNumberStart } : {}),
    ...(lineNumbering ? { lineNumbering } : {}),
  }
}

function parseSettings(
  xml: XmlElement | undefined,
  ns: string,
): { evenAndOddHeaders: boolean; defaultTabStopTwips?: number; gutterAtTop: boolean } {
  if (!xml) return { evenAndOddHeaders: false, gutterAtTop: false }
  const element = firstChild(xml, 'evenAndOddHeaders', ns)
  const gutterAtTopElement = firstChild(xml, 'gutterAtTop', ns)
  const defaultTabStop = firstChild(xml, 'defaultTabStop', ns)
  const raw = defaultTabStop ? attr(defaultTabStop, 'val', ns) : undefined
  const value = raw === undefined ? NaN : Number(raw)
  const defaultTabStopTwips = Number.isFinite(value) && value > 0 ? value : undefined
  return {
    evenAndOddHeaders: element ? toggle(element, ns) : false,
    gutterAtTop: gutterAtTopElement ? toggle(gutterAtTopElement, ns) : false,
    ...(defaultTabStopTwips !== undefined ? { defaultTabStopTwips } : {}),
  }
}

function normalizePartPath(baseDir: string, target: string): string {
  const clean = target.replace(/\\/g, '/')
  const parts = clean.startsWith('/') ? [] : baseDir.split('/').filter(Boolean)
  for (const segment of clean.split('/')) {
    if (!segment || segment === '.') continue
    if (segment === '..') {
      if (!parts.length) return ''
      parts.pop()
    } else {
      parts.push(segment)
    }
  }
  return parts.join('/')
}

function relationships(xml: XmlElement, typeSuffix: string): XmlElement[] {
  const out: XmlElement[] = []
  for (const rel of xml.children) {
    if (typeof rel === 'string' || rel.local !== 'Relationship') continue
    if ((attr(rel, 'Type') ?? '').endsWith(typeSuffix)) out.push(rel)
  }
  return out
}

function relationshipById(xml: XmlElement | undefined, id: string): XmlElement | undefined {
  if (!xml || !id) return undefined
  for (const rel of xml.children) {
    if (typeof rel === 'string' || rel.local !== 'Relationship') continue
    if (attr(rel, 'Id') === id) return rel
  }
  return undefined
}

async function readPartXml(zip: Zip, path: string, what: string): Promise<XmlElement | undefined> {
  if (!zip.entries.has(path)) return undefined
  const bytes = await zip.read(path)
  return parseXml(decodeUtf8(bytes, what), what)
}

async function readGlossaryPlaceholders(
  zip: Zip,
  mainRels: XmlElement | undefined,
  mainDir: string,
): Promise<Map<string, XmlElement>> {
  const placeholders = new Map<string, XmlElement>()
  let path: string | undefined
  if (mainRels) {
    const rel = relationships(mainRels, '/glossaryDocument')[0]
    const target = attr(rel, 'Target') ?? ''
    if (target) path = normalizePartPath(mainDir, target)
  }
  if ((!path || !zip.entries.has(path)) && zip.entries.has('word/glossary/document.xml')) {
    path = 'word/glossary/document.xml'
  }
  if (!path || !zip.entries.has(path)) return placeholders
  let xml: XmlElement | undefined
  try {
    xml = await readPartXml(zip, path, 'glossary document part')
  } catch {
    return placeholders
  }
  if (!xml) return placeholders
  for (const docParts of childElements(xml, 'docParts')) {
    for (const docPart of childElements(docParts, 'docPart')) {
      const name = attr(firstChild(firstChild(docPart, 'docPartPr'), 'name'), 'val')
      const body = firstChild(docPart, 'docPartBody')
      if (name && body) placeholders.set(name, body)
    }
  }
  return placeholders
}

async function readCustomXmlStores(zip: Zip): Promise<Map<string, XmlElement>> {
  const stores = new Map<string, XmlElement>()
  for (const path of Array.from(zip.entries.keys())) {
    if (!/^customXml\/item[^/]*\.xml$/i.test(path)) continue
    try {
      const base = path.slice(path.lastIndexOf('/') + 1)
      const rels = await readPartXml(
        zip,
        `customXml/_rels/${base}.rels`,
        'custom XML relationships part',
      )
      let propsPath: string | undefined
      if (rels) {
        const rel = relationships(rels, '/customXmlProps')[0]
        const target = attr(rel, 'Target') ?? ''
        if (target) propsPath = normalizePartPath('customXml', target)
      }
      if (!propsPath || !zip.entries.has(propsPath)) {
        const numbered = /^item(\d+)\.xml$/i.exec(base)
        if (numbered) {
          const candidate = `customXml/itemProps${numbered[1]}.xml`
          if (zip.entries.has(candidate)) propsPath = candidate
        }
      }
      if (!propsPath || !zip.entries.has(propsPath)) continue
      const props = await readPartXml(zip, propsPath, 'custom XML properties part')
      const itemId = attr(props, 'itemID')
      if (!itemId) continue
      const item = await readPartXml(zip, path, 'custom XML item part')
      if (item) stores.set(itemId, item)
    } catch {
      continue
    }
  }
  return stores
}

async function readImageRelations(
  zip: Zip,
  rels: XmlElement | undefined,
  partDir: string,
): Promise<Map<string, EmbeddedImage>> {
  const imageRelations = new Map<string, EmbeddedImage>()
  if (!rels) return imageRelations
  for (const imageRel of relationships(rels, '/image')) {
    const id = attr(imageRel, 'Id')
    const imageTarget = attr(imageRel, 'Target') ?? ''
    const imagePath = imageTarget ? normalizePartPath(partDir, imageTarget) : ''
    if (!id || !imagePath || !zip.entries.has(imagePath)) continue
    const imageBytes = await zip.read(imagePath)
    const mediaType = sniffImageMediaType(imageBytes)
    if (mediaType) imageRelations.set(id, { path: imagePath, bytes: imageBytes, mediaType })
  }
  return imageRelations
}

async function readHeaderFooter(
  kind: 'header' | 'footer',
  references: HeaderFooterReference[],
  context: ParseContext,
  zip: Zip,
  mainRels: XmlElement | undefined,
  mainDir: string,
): Promise<HeaderFooterSet> {
  const set: HeaderFooterSet = {}
  for (const reference of references) {
    if (reference.type !== 'default' && reference.type !== 'first' && reference.type !== 'even') {
      note(context, 'headersFooters')
      continue
    }
    const variant = reference.type as HeaderFooterVariant
    if (set[variant]) {
      note(context, 'headersFooters')
      continue
    }
    const relationship = relationshipById(mainRels, reference.id)
    const target = attr(relationship, 'Target') ?? ''
    const path = target ? normalizePartPath(mainDir, target) : ''
    if (!relationship || !path || !zip.entries.has(path)) {
      note(context, 'headersFooters')
      continue
    }
    const xml = await readPartXml(zip, path, kind === 'header' ? 'header part' : 'footer part')
    const expected = kind === 'header' ? 'hdr' : 'ftr'
    if (!xml || xml.local !== expected || !xml.ns.includes('wordprocessingml')) {
      note(context, 'headersFooters')
      continue
    }
    const paragraphs: Paragraph[] = []
    const partDir = path.includes('/') ? path.slice(0, path.lastIndexOf('/')) : ''
    const partName = path.slice(path.lastIndexOf('/') + 1)
    const partRels = await readPartXml(
      zip,
      `${partDir ? `${partDir}/` : ''}_rels/${partName}.rels`,
      kind === 'header' ? 'header relationships part' : 'footer relationships part',
    )
    const previousImageRelations = context.imageRelations
    const previousStoryDrawings = context.storyDrawings
    context.imageRelations = await readImageRelations(zip, partRels, partDir)
    context.storyDrawings = true
    try {
      const readStoryChild = (storyChild: XmlElement): void => {
        if (storyChild.ns !== context.w) {
          note(context, 'other')
          return
        }
        switch (storyChild.local) {
          case 'p':
            paragraphs.push(
              readParagraph(storyChild, context, {
                pageFields: true,
                allowImages: true,
                allowAnchors: true,
              }).paragraph,
            )
            break
          case 'tbl': {
            const table = readTable(storyChild, context)
            if (table) {
              for (const row of table.rows) {
                for (const cell of row.cells) paragraphs.push(...cell.paragraphs)
              }
            }
            break
          }
          case 'bookmarkStart':
          case 'bookmarkEnd':
          case 'proofErr':
          case 'commentRangeStart':
          case 'commentRangeEnd':
            break
          case 'sdt': {
            const content = firstChild(storyChild, 'sdtContent', context.w)
            if (content && childElements(content).length > 0) {
              for (const inner of childElements(content)) readStoryChild(inner)
              break
            }
            const fallback = resolveSdtFallback(storyChild, context)
            if (!fallback) {
              note(context, 'other')
              break
            }
            if (fallback.kind === 'text') {
              paragraphs.push(fallbackParagraph(fallback.text, context))
            } else {
              context.sdtFallbackDepth += 1
              try {
                for (const inner of fallback.elements) readStoryChild(inner)
              } finally {
                context.sdtFallbackDepth -= 1
              }
            }
            break
          }
          case 'customXml':
            for (const inner of childElements(storyChild)) {
              if (inner.ns === context.w && inner.local === 'customXmlPr') continue
              readStoryChild(inner)
            }
            break
          case 'smartTag':
            for (const inner of childElements(storyChild)) {
              if (inner.ns === context.w && inner.local === 'smartTagPr') continue
              readStoryChild(inner)
            }
            break
          case 'altChunk':
            note(context, 'other')
            break
          default:
            note(context, 'other')
        }
      }
      for (const child of childElements(xml)) readStoryChild(child)
    } finally {
      context.imageRelations = previousImageRelations
      context.storyDrawings = previousStoryDrawings
    }
    set[variant] = { paragraphs }
  }
  return set
}

/**
 * Read a .docx package into the resolved document model:
 * one section, ordered paragraph and table blocks, and counted notices for
 * content it does not draw.
 */
export async function readDocx(bytes: Uint8Array): Promise<ReadDocument> {
  if (bytes.length === 0) refuse('This file is empty, not a Word document.')
  if (!isZip(bytes)) {
    if (isCompoundFile(bytes)) {
      refuse(
        'This file is not a readable .docx document: it is a compound file, such as a legacy .doc or an encrypted .docx.',
      )
    }
    refuse('This file is not a readable .docx document: it is not a zip package.')
  }
  const zip = readZip(bytes)
  const rootRels = await readPartXml(zip, '_rels/.rels', 'package relationships part')
  if (!rootRels)
    refuse('This file is not a readable .docx document: its package has no main document part.')
  const mainRel = relationships(rootRels, '/officeDocument')[0]
  const target = attr(mainRel ?? rootRels, 'Target') ?? ''
  const mainPath = normalizePartPath('', target)
  if (!mainRel || !mainPath || !zip.entries.has(mainPath)) {
    refuse('This file is not a readable .docx document: its package has no main document part.')
  }
  const documentXml = await readPartXml(zip, mainPath, 'main document part')
  if (
    !documentXml ||
    documentXml.local !== 'document' ||
    !documentXml.ns.includes('wordprocessingml')
  ) {
    refuse('This file is not a readable .docx document: its main part is not a Word document.')
  }
  const ns = documentXml.ns
  const mainDir = mainPath.includes('/') ? mainPath.slice(0, mainPath.lastIndexOf('/')) : ''
  const mainName = mainPath.slice(mainPath.lastIndexOf('/') + 1)
  const mainRels = await readPartXml(
    zip,
    `${mainDir ? `${mainDir}/` : ''}_rels/${mainName}.rels`,
    'document relationships part',
  )
  let stylesXml: XmlElement | undefined
  let numberingXml: XmlElement | undefined
  let numberingPath: string | undefined
  let settingsXml: XmlElement | undefined
  let themeXml: XmlElement | undefined
  if (mainRels) {
    const themeRel = relationships(mainRels, '/theme')[0]
    const themeTarget = attr(themeRel ?? mainRels, 'Target') ?? ''
    const themePath = themeTarget ? normalizePartPath(mainDir, themeTarget) : ''
    if (themePath && zip.entries.has(themePath)) {
      themeXml = await readPartXml(zip, themePath, 'theme part')
    }
    const stylesRel = relationships(mainRels, '/styles')[0]
    const stylesTarget = attr(stylesRel ?? mainRels, 'Target') ?? ''
    const stylesPath = stylesTarget ? normalizePartPath(mainDir, stylesTarget) : ''
    if (stylesPath && zip.entries.has(stylesPath)) {
      stylesXml = await readPartXml(zip, stylesPath, 'styles part')
    }
    const numberingRel = relationships(mainRels, '/numbering')[0]
    const numberingTarget = attr(numberingRel ?? mainRels, 'Target') ?? ''
    const targetNumberingPath = numberingTarget ? normalizePartPath(mainDir, numberingTarget) : ''
    if (targetNumberingPath && zip.entries.has(targetNumberingPath)) {
      numberingPath = targetNumberingPath
      numberingXml = await readPartXml(zip, numberingPath, 'numbering part')
    }
    const settingsRel = relationships(mainRels, '/settings')[0]
    const settingsTarget = attr(settingsRel ?? mainRels, 'Target') ?? ''
    const settingsPath = settingsTarget ? normalizePartPath(mainDir, settingsTarget) : ''
    if (settingsPath && zip.entries.has(settingsPath)) {
      settingsXml = await readPartXml(zip, settingsPath, 'settings part')
    }
  }
  const imageRelations = await readImageRelations(zip, mainRels, mainDir)
  const numberingImageRelations = new Map<string, EmbeddedImage>()
  if (numberingPath) {
    const numberingDir = numberingPath.includes('/')
      ? numberingPath.slice(0, numberingPath.lastIndexOf('/'))
      : ''
    const numberingName = numberingPath.slice(numberingPath.lastIndexOf('/') + 1)
    const numberingRels = await readPartXml(
      zip,
      `${numberingDir ? `${numberingDir}/` : ''}_rels/${numberingName}.rels`,
      'numbering relationships part',
    )
    const relations = await readImageRelations(zip, numberingRels, numberingDir)
    for (const [id, image] of relations) numberingImageRelations.set(id, image)
  }
  const themeFonts = parseThemeFonts(themeXml)
  const styles = parseStyles(stylesXml, ns, themeFonts)
  const numbering = parseNumbering(numberingXml, ns, styles, themeFonts, numberingImageRelations)
  const settings = parseSettings(settingsXml, ns)
  const placeholderParts = await readGlossaryPlaceholders(zip, mainRels, mainDir)
  const customXmlStores = await readCustomXmlStores(zip)
  const context: ParseContext = {
    w: ns,
    styles,
    themeFonts,
    numbering,
    counters: new Map(),
    imageRelations,
    imageAssets: [],
    imageAssetByPath: new Map(),
    revisionAuthors: new Map(),
    counts: new Map(),
    gutterAtTop: settings.gutterAtTop,
    placeholderParts,
    customXmlStores,
    sdtFallbackDepth: 0,
    storyDrawings: false,
    drawingTextDepth: 0,
  }

  const body = firstChild(documentXml, 'body', ns)
  if (!body) refuse('This file is not a readable .docx document: its main part has no body.')

  type PendingSection = {
    info: SectionInfo
    blocks: DocumentBlock[]
    breakAfter?: SectionBreak
  }
  const pendingSections: PendingSection[] = []
  let currentBlocks: DocumentBlock[] = []
  let finalSection: SectionInfo | undefined
  const readBodyChild = (bodyChild: XmlElement): void => {
    if (bodyChild.ns !== ns) {
      note(context, 'other')
      return
    }
    switch (bodyChild.local) {
      case 'p': {
        const read = readParagraph(bodyChild, context, {
          allowSections: true,
          allowAnchors: true,
        })
        currentBlocks.push({ kind: 'paragraph', paragraph: read.paragraph })
        if (read.section) {
          if (
            read.section.breakType !== 'nextPage' &&
            read.section.breakType !== 'continuous' &&
            read.section.breakType !== 'evenPage' &&
            read.section.breakType !== 'oddPage'
          ) {
            note(context, 'other')
          }
          pendingSections.push({
            info: read.section,
            blocks: currentBlocks,
          })
          currentBlocks = []
        }
        break
      }
      case 'tbl': {
        const table = readTable(bodyChild, context)
        if (table) currentBlocks.push({ kind: 'table', table })
        break
      }
      case 'sectPr':
        finalSection = readSection(bodyChild, context)
        break
      case 'sdt': {
        const content = firstChild(bodyChild, 'sdtContent', ns)
        if (content && childElements(content).length > 0) {
          for (const inner of childElements(content)) readBodyChild(inner)
          break
        }
        const fallback = resolveSdtFallback(bodyChild, context)
        if (!fallback) {
          note(context, 'other')
          break
        }
        if (fallback.kind === 'text') {
          currentBlocks.push({
            kind: 'paragraph',
            paragraph: fallbackParagraph(fallback.text, context),
          })
        } else {
          for (const inner of fallback.elements) readBodyChild(inner)
        }
        break
      }
      case 'customXml':
        for (const inner of childElements(bodyChild)) {
          if (inner.ns === ns && inner.local === 'customXmlPr') continue
          readBodyChild(inner)
        }
        break
      case 'smartTag':
        for (const inner of childElements(bodyChild)) {
          if (inner.ns === ns && inner.local === 'smartTagPr') continue
          readBodyChild(inner)
        }
        break
      case 'altChunk':
        note(context, 'other')
        break
      default:
        note(context, 'other')
    }
  }
  for (const child of childElements(body)) readBodyChild(child)
  const fallbackInfo: SectionInfo = {
    page: {
      widthTwips: 12240,
      heightTwips: 15840,
      marginTop: 1440,
      marginRight: 1440,
      marginBottom: 1440,
      marginLeft: 1440,
      headerDistanceTwips: 720,
      footerDistanceTwips: 720,
    },
    headers: [],
    footers: [],
    differentFirstPage: false,
    breakType: 'nextPage',
  }
  pendingSections.push({
    info: finalSection ?? fallbackInfo,
    blocks: currentBlocks,
  })
  for (let index = 0; index < pendingSections.length - 1; index += 1) {
    const nextBreak = pendingSections[index + 1].info.breakType
    pendingSections[index].breakAfter =
      nextBreak === 'continuous'
        ? 'continuous'
        : nextBreak === 'evenPage'
          ? 'evenPage'
          : nextBreak === 'oddPage'
            ? 'oddPage'
            : 'nextPage'
  }

  const variants: HeaderFooterVariant[] = ['default', 'first', 'even']
  const sections: Section[] = []
  let previousHeaders: HeaderFooterSet = {}
  let previousFooters: HeaderFooterSet = {}
  for (const pending of pendingSections) {
    const headers = await readHeaderFooter(
      'header',
      pending.info.headers,
      context,
      zip,
      mainRels,
      mainDir,
    )
    const requestedHeaders = new Set(pending.info.headers.map((reference) => reference.type))
    for (const variant of variants) {
      if (!headers[variant] && !requestedHeaders.has(variant) && previousHeaders[variant]) {
        headers[variant] = previousHeaders[variant]
      }
    }
    const footers = await readHeaderFooter(
      'footer',
      pending.info.footers,
      context,
      zip,
      mainRels,
      mainDir,
    )
    const requestedFooters = new Set(pending.info.footers.map((reference) => reference.type))
    for (const variant of variants) {
      if (!footers[variant] && !requestedFooters.has(variant) && previousFooters[variant]) {
        footers[variant] = previousFooters[variant]
      }
    }
    sections.push({
      page: pending.info.page,
      blocks: pending.blocks,
      headers,
      footers,
      differentFirstPage: pending.info.differentFirstPage,
      ...(pending.info.pageBorders ? { pageBorders: pending.info.pageBorders } : {}),
      ...(pending.info.pageNumberFormat ? { pageNumberFormat: pending.info.pageNumberFormat } : {}),
      ...(pending.info.pageNumberStart !== undefined
        ? { pageNumberStart: pending.info.pageNumberStart }
        : {}),
      ...(pending.info.lineNumbering ? { lineNumbering: pending.info.lineNumbering } : {}),
      ...(pending.breakAfter ? { breakAfter: pending.breakAfter } : {}),
    })
    previousHeaders = headers
    previousFooters = footers
  }
  return {
    document: {
      sections,
      evenAndOddHeaders: settings.evenAndOddHeaders,
      ...(settings.defaultTabStopTwips !== undefined
        ? { defaultTabStopTwips: settings.defaultTabStopTwips }
        : {}),
      assets: context.imageAssets,
    },
    notices: toNotices(context.counts).map(({ kind, count }) => ({ kind, count })),
  }
}
