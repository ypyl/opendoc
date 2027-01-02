import type {
  AnchorPosition,
  BorderEdge,
  CellBorders,
  DocumentBlock,
  DocumentModel,
  ImageCrop,
  PageGeometry,
  Paragraph,
  ParagraphBorderEdge,
  ParagraphBorders,
  RunStyle,
  SectionLineNumbering,
  TabStop,
  Table,
  TableCell,
} from '../docx/model'
import type { NumberFormat } from '../docx/numberFormat'
import { formatNumber } from '../docx/numberFormat'
import type { FontSet, ParsedFont } from '../fonts/ttf'
import { LIMITS, overLimit, refuse } from '../limits'
import type { Fragment, Page, Shape } from './types'

/**
 * LibreOffice's fallback tab interval: 1.25 cm = 708.66 twips. A .docx
 * settings part can store its own default tab stop interval.
 */
const DEFAULT_TAB_TWIPS = 708.66

/** LibreOffice sits a legacy footnote's last baseline this far above the bottom margin. */
const LEGACY_FOOTNOTE_BOTTOM_GAP_TWIPS = 55

/**
 * LibreOffice gives an image-only line 21 twips beyond the image height at
 * 11 pt Calibri with line spacing 259 (measured on fixtures/phase-4/images.docx
 * and probes of 10-72 pt image-only lines). A mixed text-and-image line uses
 * the image height as the ascent plus the paragraph's normal descent.
 */
const IMAGE_ONLY_LINE_EXTRA_TWIPS = 21

/**
 * LibreOffice adds 17 twips below a rotated inline picture's rotated box
 * height on both mixed text lines and image-only lines.
 */
const ROTATED_INLINE_IMAGE_EXTRA_TWIPS = 17

/**
 * LibreOffice draws .docx superscript and subscript at 58% of stored size and
 * shifts their baselines by about 41% (up) and 10.5% (down) of stored size,
 * measured across 8 to 24 pt probes against LibreOffice 26.8.3.1. Because the
 * viewer keeps the fixed line box and only shrinks the font, the browser already
 * raises the smaller glyph baseline by this share of the size difference; the
 * vertical offset compensates for it so the drawn baseline lands at the
 * reference position. The 0.3418 share is Carlito's Windows ascent minus
 * descent divided by twice the em size.
 */
const SCRIPT_FONT_SCALE = 0.58
const SUPERSCRIPT_BASELINE_RATIO = 0.41
const SUBSCRIPT_BASELINE_RATIO = 0.105
const SCRIPT_LINE_BOX_RISE_RATIO = 0.3418

/**
 * LibreOffice draws .docx `w:position` values at normal glyph size with a
 * calibrated offset of about 1.22 times the stored point amount (Carlito's
 * natural height / em ratio) and expands line ascent/descent by the same
 * amount: positive position raises glyphs and line ascent, negative lowers
 * glyphs and line descent. Measured against LibreOffice 26.8.3.1 11 and 16 pt
 * probes for values 4, 6, 8, 12, -4 and -6 half-points.
 */
const TEXT_POSITION_SCALE = 1.22

/** LibreOffice draws small-caps lowercase letters as uppercase at 80% size. */
const SMALL_CAPS_SCALE = 0.8

function smallCapsSizePt(style: RunStyle): number {
  return Math.round(style.sizePt * SMALL_CAPS_SCALE * 10) / 10
}

function positionOffsetTwips(style: RunStyle): number {
  return style.positionPt !== undefined
    ? Math.round(style.positionPt * TEXT_POSITION_SCALE * 20)
    : 0
}

function textSizePt(style: RunStyle): number {
  return style.verticalAlign ? Math.round(style.sizePt * SCRIPT_FONT_SCALE * 10) / 10 : style.sizePt
}

function characterScaleOf(style: RunStyle): number {
  return style.characterScale ?? 1
}

function scriptBaselineShiftPt(style: RunStyle): number | undefined {
  if (!style.verticalAlign) return undefined
  return style.verticalAlign === 'superscript'
    ? -Math.round(style.sizePt * SUPERSCRIPT_BASELINE_RATIO * 20) / 20
    : Math.round(style.sizePt * SUBSCRIPT_BASELINE_RATIO * 20) / 20
}

function runBaselineShiftPt(style: RunStyle): number | undefined {
  const script = scriptBaselineShiftPt(style)
  const position = style.positionPt !== undefined ? -positionOffsetTwips(style) / 20 : undefined
  if (script === undefined && position === undefined) return undefined
  return Math.round(((script ?? 0) + (position ?? 0)) * 20) / 20
}

function runVerticalOffsetPt(style: RunStyle, baselineShift: number): number {
  if (!style.verticalAlign) return baselineShift
  const scaled = textSizePt(style)
  const lineBoxRise = (style.sizePt - scaled) * SCRIPT_LINE_BOX_RISE_RATIO
  return Math.round((baselineShift + lineBoxRise) * 20) / 20
}

function makeFragment(
  text: string,
  xPt: number,
  topPt: number,
  lineHeightPt: number,
  baselinePt: number,
  widthPt: number,
  style: RunStyle,
  font: ParsedFont,
  wordSpacingPt?: number,
): Fragment {
  const baselineShiftPt = runBaselineShiftPt(style)
  const verticalOffsetPt =
    baselineShiftPt !== undefined ? runVerticalOffsetPt(style, baselineShiftPt) : undefined
  const fontSizePt = textSizePt(style)
  return {
    text,
    xPt,
    topPt,
    lineHeightPt,
    normalLineHeightPt: font.naturalHeightTwips(fontSizePt) / 20,
    fontAscentPt: font.ascentTwips(fontSizePt) / 20,
    baselinePt,
    widthPt,
    fontFamily: style.family,
    fontSizePt,
    bold: style.bold,
    italic: style.italic,
    underline: style.underline,
    ...(style.underlineStyle ? { underlineStyle: style.underlineStyle } : {}),
    ...(style.underlineThickness ? { underlineThickness: style.underlineThickness } : {}),
    ...(style.underlineWords ? { underlineWords: true } : {}),
    ...(style.underlineColor ? { underlineColor: style.underlineColor } : {}),
    strike: style.strike,
    ...(style.strikeStyle ? { strikeStyle: style.strikeStyle } : {}),
    ...(style.color ? { color: style.color } : {}),
    ...(style.highlight ? { highlight: style.highlight } : {}),
    ...(style.letterSpacingPt !== undefined ? { letterSpacingPt: style.letterSpacingPt } : {}),
    ...(style.characterScale !== undefined ? { characterScale: style.characterScale } : {}),
    ...(wordSpacingPt !== undefined && wordSpacingPt > 0 ? { wordSpacingPt } : {}),
    ...(style.smallCaps ? { smallCaps: true } : {}),
    ...(style.verticalAlign ? { verticalAlign: style.verticalAlign } : {}),
    ...(baselineShiftPt !== undefined ? { baselineShiftPt } : {}),
    ...(verticalOffsetPt !== undefined ? { verticalOffsetPt } : {}),
  }
}

type WordToken = { kind: 'word'; text: string; style: RunStyle; font: ParsedFont; width: number }
type SpaceToken = { kind: 'space'; text: string; style: RunStyle; font: ParsedFont; width: number }
type TabToken = { kind: 'tab'; style: RunStyle; font: ParsedFont }
type BreakToken = { kind: 'break'; style: RunStyle; font: ParsedFont }
type PageBreakToken = { kind: 'pageBreak'; style: RunStyle; font: ParsedFont }
type ImageToken = {
  kind: 'image'
  assetId: string
  widthTwips: number
  heightTwips: number
  alt?: string
  crop?: ImageCrop
  rotation?: number
  rotationBaseline?: 'top' | 'bottom'
  legacyRotation?: boolean
  flipH?: boolean
  flipV?: boolean
  style: RunStyle
}
type AnchorToken = {
  kind: 'anchor'
  assetId: string
  widthTwips: number
  heightTwips: number
  alt?: string
  crop?: ImageCrop
  rotation?: number
  legacyRotation?: boolean
  flipH?: boolean
  flipV?: boolean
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
type LineAnchorToken = {
  kind: 'lineAnchor'
  xTwips: number
  yTwips: number
  widthTwips: number
  heightTwips: number
  color: string
  strokeWidthTwips: number
  arrowStart?: boolean
  arrowEnd?: boolean
}
type Token =
  | WordToken
  | SpaceToken
  | TabToken
  | BreakToken
  | PageBreakToken
  | ImageToken
  | AnchorToken
  | LineAnchorToken

type TextPart = {
  kind: 'text'
  text: string
  style: RunStyle
  font: ParsedFont
  width: number
  spaces: number
}
type GapPart = { kind: 'gap'; width: number }
type ImagePart = {
  kind: 'image'
  assetId: string
  widthTwips: number
  heightTwips: number
  alt?: string
  crop?: ImageCrop
  rotation?: number
  rotationBaseline?: 'top' | 'bottom'
  legacyRotation?: boolean
  flipH?: boolean
  flipV?: boolean
}
type LaidAnchor = {
  assetId: string
  widthTwips: number
  heightTwips: number
  alt?: string
  crop?: ImageCrop
  rotation?: number
  legacyRotation?: boolean
  flipH?: boolean
  flipV?: boolean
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
type AnchorPart = LaidAnchor & { kind: 'anchor' }
type LaidLineAnchor = Omit<LineAnchorToken, 'kind'>
type LineAnchorPart = LaidLineAnchor & { kind: 'lineAnchor' }
type Part = TextPart | GapPart | ImagePart | AnchorPart | LineAnchorPart

type LaidFragment = {
  text: string
  xTwips: number
  widthTwips: number
  style: RunStyle
  font: ParsedFont
  spaces: number
  wordSpacingTwips: number
}

type LaidImage = {
  assetId: string
  inline?: boolean
  xTwips: number
  topOffsetTwips: number
  widthTwips: number
  heightTwips: number
  alt?: string
  crop?: ImageCrop
  rotation?: number
  legacyRotation?: boolean
  flipH?: boolean
  flipV?: boolean
  sourceWidthTwips?: number
  sourceHeightTwips?: number
}

type ParagraphShading = { color: string; leftTwips: number; rightTwips: number }

type ParagraphBorderBox = {
  borders: ParagraphBorders
  leftBoundaryTwips: number
  rightBoundaryTwips: number
  topBoundaryTwips: number
  bottomBoundaryTwips: number
}

type ParagraphBorderStroke = {
  offsetTwips: number
  widthPt: number
  color: string
  dash?: 'dashed' | 'dotted'
}

function borderRgb(color: string): [number, number, number] {
  const match = /^#([0-9a-fA-F]{6})$/.exec(color)
  if (!match) return [0, 0, 0]
  const value = Number.parseInt(match[1], 16)
  return [(value >> 16) & 255, (value >> 8) & 255, value & 255]
}

function borderHex(r: number, g: number, b: number): string {
  return `#${[r, g, b]
    .map((channel) =>
      Math.max(0, Math.min(255, Math.round(channel)))
        .toString(16)
        .padStart(2, '0'),
    )
    .join('')}`
}

function paragraphBorderStrokes(edge: ParagraphBorderEdge): ParagraphBorderStroke[] {
  const color = edge.color ?? '#000000'
  const widthPt = edge.widthEighths / 8
  const widthTwips = edge.widthEighths * 2.5
  const space = edge.spacePt * 20
  const dash = edge.style === 'dashed' || edge.style === 'dotted' ? edge.style : undefined
  if (edge.style === 'emboss') {
    const [r, g, b] = borderRgb(color)
    const light = borderHex(r + (255 - r) * 0.024, g + (255 - g) * 0.024, b + (255 - b) * 0.024)
    const middle = borderHex(r * 0.67, g * 0.67, b * 0.67)
    const dark = borderHex(r * 0.335, g * 0.335, b * 0.335)
    return [
      { offsetTwips: space + widthTwips * 0.25, widthPt: widthPt / 2, color: dark },
      { offsetTwips: space + widthTwips, widthPt, color: middle },
      { offsetTwips: space + widthTwips * 1.75, widthPt: widthPt / 2, color: light },
    ]
  }
  const inner = space + widthTwips / 2
  if (edge.style === 'double') {
    return [inner, inner + widthTwips * 2].map((offsetTwips) => ({
      offsetTwips,
      widthPt,
      color,
      ...(dash ? { dash } : {}),
    }))
  }
  return [{ offsetTwips: inner, widthPt, color, ...(dash ? { dash } : {}) }]
}

function paragraphEdgeWidthTwips(edge: ParagraphBorderEdge): number {
  return edge.widthEighths * 2.5
}

function paragraphEdgeOffsets(edge: ParagraphBorderEdge): number[] {
  return paragraphBorderStrokes(edge).map((stroke) => stroke.offsetTwips)
}

function paragraphBorderThicknessFactor(style: ParagraphBorderEdge['style']): number {
  if (style === 'double') return 3
  if (style === 'emboss') return 2
  return 1
}

function paragraphEdgeFlowPadding(edge: ParagraphBorderEdge): number {
  return (
    edge.spacePt * 20 + paragraphEdgeWidthTwips(edge) * paragraphBorderThicknessFactor(edge.style)
  )
}

function paragraphBetweenPadding(edge: ParagraphBorderEdge): number {
  return (
    edge.spacePt * 40 + paragraphEdgeWidthTwips(edge) * paragraphBorderThicknessFactor(edge.style)
  )
}

function emitParagraphBorderBoxes(
  page: Page,
  boxes: ParagraphBorderBox[],
  baseTopTwips: number,
): void {
  for (const box of boxes) {
    const top = baseTopTwips + box.topBoundaryTwips
    const bottom = baseTopTwips + box.bottomBoundaryTwips
    const borders = box.borders
    const pushStroke = (
      x1: number,
      y1: number,
      x2: number,
      y2: number,
      stroke: ParagraphBorderStroke,
    ) => {
      page.shapes.push({
        kind: 'line',
        x1Pt: x1 / 20,
        y1Pt: y1 / 20,
        x2Pt: x2 / 20,
        y2Pt: y2 / 20,
        color: stroke.color,
        widthPt: stroke.widthPt,
        ...(stroke.dash ? { dash: stroke.dash } : {}),
      })
    }
    const lefts = borders.left ? paragraphEdgeOffsets(borders.left) : [0]
    const rights = borders.right ? paragraphEdgeOffsets(borders.right) : [0]
    if (borders.top) {
      for (const [index, stroke] of paragraphBorderStrokes(borders.top).entries()) {
        const y = top - stroke.offsetTwips
        const x1 = box.leftBoundaryTwips - (lefts[Math.min(index, lefts.length - 1)] ?? 0)
        const x2 = box.rightBoundaryTwips + (rights[Math.min(index, rights.length - 1)] ?? 0)
        pushStroke(x1, y, x2, y, stroke)
      }
    }
    if (borders.bottom) {
      for (const [index, stroke] of paragraphBorderStrokes(borders.bottom).entries()) {
        const y = bottom + stroke.offsetTwips
        const x1 = box.leftBoundaryTwips - (lefts[Math.min(index, lefts.length - 1)] ?? 0)
        const x2 = box.rightBoundaryTwips + (rights[Math.min(index, rights.length - 1)] ?? 0)
        pushStroke(x1, y, x2, y, stroke)
      }
    }
    if (borders.left) {
      const tops = borders.top ? paragraphEdgeOffsets(borders.top) : [0]
      const bottoms = borders.bottom ? paragraphEdgeOffsets(borders.bottom) : [0]
      for (const [index, stroke] of paragraphBorderStrokes(borders.left).entries()) {
        const x = box.leftBoundaryTwips - stroke.offsetTwips
        const topY = top - (tops[Math.min(index, tops.length - 1)] ?? 0)
        const bottomY = bottom + (bottoms[Math.min(index, bottoms.length - 1)] ?? 0)
        pushStroke(x, topY, x, bottomY, stroke)
      }
    }
    if (borders.right) {
      const tops = borders.top ? paragraphEdgeOffsets(borders.top) : [0]
      const bottoms = borders.bottom ? paragraphEdgeOffsets(borders.bottom) : [0]
      for (const [index, stroke] of paragraphBorderStrokes(borders.right).entries()) {
        const x = box.rightBoundaryTwips + stroke.offsetTwips
        const topY = top - (tops[Math.min(index, tops.length - 1)] ?? 0)
        const bottomY = bottom + (bottoms[Math.min(index, bottoms.length - 1)] ?? 0)
        pushStroke(x, topY, x, bottomY, stroke)
      }
    }
  }
}

function sameBorderEdge(
  a: ParagraphBorderEdge | undefined,
  b: ParagraphBorderEdge | undefined,
): boolean {
  return (
    a?.style === b?.style &&
    a?.widthEighths === b?.widthEighths &&
    a?.color === b?.color &&
    a?.spacePt === b?.spacePt &&
    (a === undefined) === (b === undefined)
  )
}

function sameParagraphBorders(
  a: ParagraphBorders | undefined,
  b: ParagraphBorders | undefined,
): boolean {
  if (!a || !b) return false
  return (
    sameBorderEdge(a.top, b.top) &&
    sameBorderEdge(a.left, b.left) &&
    sameBorderEdge(a.bottom, b.bottom) &&
    sameBorderEdge(a.right, b.right) &&
    sameBorderEdge(a.between, b.between)
  )
}

function paragraphSpacingWith(
  paragraph: Paragraph,
  previous: Paragraph | undefined,
  next: Paragraph | undefined,
): { before: number; after: number } {
  const styleId = paragraph.props.paragraphStyleId
  const samePrevious = !!styleId && previous?.props.paragraphStyleId === styleId
  const sameNext = !!styleId && next?.props.paragraphStyleId === styleId
  const before =
    samePrevious && previous?.props.contextualSpacing && paragraph.props.contextualSpacing
      ? 0
      : paragraph.props.spacingBefore
  const after = sameNext && paragraph.props.contextualSpacing ? 0 : paragraph.props.spacingAfter
  return { before, after }
}

type LaidLine = {
  fragments: LaidFragment[]
  images: LaidImage[]
  anchors: LaidAnchor[]
  lineAnchors: LaidLineAnchor[]
  shading?: ParagraphShading
  /** Font descender below the baseline plus the baseline offset, in twips. */
  textBottomTwips: number
  lineHeight: number
  /** Unrounded line height in twips, used to size table rows like LibreOffice. */
  exactLineHeight: number
  baselineOffset: number
  forcedBreakBefore: boolean
}

type TextBox = { left: number; right: number }
type LineSlot = { leftTwips: number; rightTwips: number }
type LineSlotsCallback = (
  relativeTopTwips: number,
  contentHeightTwips: number,
  normalStartTwips: number,
  normalRightTwips: number,
) => LineSlot[] | undefined
type PageFields = { page: number; totalPages: number; pageFormat?: NumberFormat }

type ParagraphLines = {
  lines: LaidLine[]
  trailingPageBreak: boolean
}

function uppercaseForLanguage(char: string, language: string | undefined): string {
  if (language) {
    try {
      return char.toLocaleUpperCase(language)
    } catch {
      return char.toUpperCase()
    }
  }
  return char.toUpperCase()
}

function tokenize(paragraph: Paragraph, fonts: FontSet, fields?: PageFields): Token[] {
  const tokens: Token[] = []
  for (const item of paragraph.items) {
    let style = item.style
    const font = fonts.require(style.family, style.bold, style.italic)
    if (item.kind === 'text' && style.fitTextTwips !== undefined && style.fitTextTwips > 0) {
      const naturalWidth = font.widthTwips(item.text, textSizePt(style)) * characterScaleOf(style)
      if (naturalWidth > 0) {
        const scaledSize =
          Math.round(style.sizePt * (style.fitTextTwips / naturalWidth) * 100) / 100
        if (Number.isFinite(scaledSize) && scaledSize > 0) style = { ...style, sizePt: scaledSize }
      }
    }
    if (item.kind === 'text') {
      const letterSpacingTwips = (style.letterSpacingPt ?? 0) * 20
      const smallStyle =
        style.smallCaps && !style.caps ? { ...style, sizePt: smallCapsSizePt(style) } : style
      let word = ''
      let wordStyle = style
      const flushWord = () => {
        if (!word) return
        tokens.push({
          kind: 'word',
          text: word,
          style: wordStyle,
          font,
          width:
            font.widthTwips(word, textSizePt(wordStyle)) * characterScaleOf(wordStyle) +
            letterSpacingTwips * Array.from(word).length,
        })
        word = ''
      }
      for (const char of item.text) {
        if (char === ' ') {
          flushWord()
          tokens.push({
            kind: 'space',
            text: ' ',
            style,
            font,
            width:
              font.widthTwips(' ', textSizePt(style)) * characterScaleOf(style) +
              letterSpacingTwips,
          })
        } else if (char === '\t' || char === '\n' || char === '\r' || char === '\v') {
          flushWord()
          if (char === '\t') tokens.push({ kind: 'tab', style, font })
          else tokens.push({ kind: 'break', style, font })
        } else {
          const lower = char !== char.toUpperCase()
          const lowerCaps = lower && smallStyle !== style
          const nextStyle = lowerCaps ? smallStyle : style
          if (word && wordStyle !== nextStyle) flushWord()
          if (!word) wordStyle = nextStyle
          word += style.caps || lowerCaps ? uppercaseForLanguage(char, style.language) : char
        }
      }
      flushWord()
    } else if (item.kind === 'tab') {
      tokens.push({ kind: 'tab', style, font })
    } else if (item.kind === 'break') {
      tokens.push({ kind: 'break', style, font })
    } else if (item.kind === 'pageBreak') {
      tokens.push({ kind: 'pageBreak', style, font })
    } else if (item.kind === 'pageField') {
      const text = fields
        ? item.field === 'page'
          ? (formatNumber(fields.page, fields.pageFormat ?? 'decimal') ?? String(fields.page))
          : String(fields.totalPages)
        : ''
      if (text) {
        tokens.push({
          kind: 'word',
          text,
          style,
          font,
          width: font.widthTwips(text, textSizePt(style)) * characterScaleOf(style),
        })
      }
    } else if (item.kind === 'anchoredLine') {
      tokens.push({
        kind: 'lineAnchor',
        xTwips: item.xTwips,
        yTwips: item.yTwips,
        widthTwips: item.widthTwips,
        heightTwips: item.heightTwips,
        color: item.color,
        strokeWidthTwips: item.strokeWidthTwips,
        ...(item.arrowStart ? { arrowStart: true } : {}),
        ...(item.arrowEnd ? { arrowEnd: true } : {}),
      })
    } else if (item.kind === 'image') {
      tokens.push({
        kind: 'image',
        assetId: item.assetId,
        widthTwips: item.widthTwips,
        heightTwips: item.heightTwips,
        ...(item.alt ? { alt: item.alt } : {}),
        ...(item.crop ? { crop: item.crop } : {}),
        ...(item.rotation !== undefined ? { rotation: item.rotation } : {}),
        ...(item.rotationBaseline !== undefined ? { rotationBaseline: item.rotationBaseline } : {}),
        ...(item.legacyRotation ? { legacyRotation: true } : {}),
        ...(item.flipH ? { flipH: true } : {}),
        ...(item.flipV ? { flipV: true } : {}),
        style,
      })
    } else {
      tokens.push({
        kind: 'anchor',
        assetId: item.assetId,
        widthTwips: item.widthTwips,
        heightTwips: item.heightTwips,
        ...(item.alt ? { alt: item.alt } : {}),
        ...(item.crop ? { crop: item.crop } : {}),
        ...(item.rotation !== undefined ? { rotation: item.rotation } : {}),
        ...(item.legacyRotation ? { legacyRotation: true } : {}),
        ...(item.flipH ? { flipH: true } : {}),
        ...(item.flipV ? { flipV: true } : {}),
        behindDoc: item.behindDoc,
        position: item.position,
        wrap: item.wrap,
        ...(item.wrapText ? { wrapText: item.wrapText } : {}),
        ...(item.wrapContour ? { wrapContour: item.wrapContour } : {}),
        distanceTopTwips: item.distanceTopTwips,
        distanceBottomTwips: item.distanceBottomTwips,
        distanceLeftTwips: item.distanceLeftTwips,
        distanceRightTwips: item.distanceRightTwips,
      })
    }
  }
  return tokens
}

function sameStyle(a: RunStyle, b: RunStyle): boolean {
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
    a.positionPt === b.positionPt
  )
}

function buildParagraphLines(
  paragraph: Paragraph,
  fonts: FontSet,
  box: TextBox,
  fields?: PageFields,
  lineSlots?: LineSlotsCallback,
  defaultTabTwips = DEFAULT_TAB_TWIPS,
): ParagraphLines {
  const props = paragraph.props
  const tokens = tokenize(paragraph, fonts, fields)
  const markFont = fonts.require(
    paragraph.style.family,
    paragraph.style.bold,
    paragraph.style.italic,
  )
  const rightEdge = box.right - props.indentRight
  const lines: LaidLine[] = []
  const naturalHeight = markFont.naturalHeightTwips(paragraph.style.sizePt)
  const nominalLineHeight =
    props.lineRule === 'exact'
      ? Math.round(props.line)
      : props.lineRule === 'atLeast'
        ? Math.max(Math.round(props.line), Math.round(naturalHeight))
        : Math.round((naturalHeight * props.line) / 240)
  const nominalBaselineOffset =
    props.lineRule === 'exact'
      ? Math.round(nominalLineHeight * 0.8)
      : Math.round(markFont.ascentTwips(paragraph.style.sizePt))
  const nominalDescent = Math.max(
    0,
    Math.round(naturalHeight - markFont.ascentTwips(paragraph.style.sizePt)),
  )
  const nominalContentHeight = nominalBaselineOffset + nominalDescent

  const laidAnchor = (part: AnchorPart): LaidAnchor => ({
    assetId: part.assetId,
    widthTwips: part.widthTwips,
    heightTwips: part.heightTwips,
    ...(part.alt ? { alt: part.alt } : {}),
    ...(part.crop ? { crop: part.crop } : {}),
    ...(part.rotation !== undefined ? { rotation: part.rotation } : {}),
    ...(part.legacyRotation ? { legacyRotation: true } : {}),
    ...(part.flipH ? { flipH: true } : {}),
    ...(part.flipV ? { flipV: true } : {}),
    behindDoc: part.behindDoc,
    position: part.position,
    wrap: part.wrap,
    ...(part.wrapText ? { wrapText: part.wrapText } : {}),
    ...(part.wrapContour ? { wrapContour: part.wrapContour } : {}),
    distanceTopTwips: part.distanceTopTwips,
    distanceBottomTwips: part.distanceBottomTwips,
    distanceLeftTwips: part.distanceLeftTwips,
    distanceRightTwips: part.distanceRightTwips,
  })

  let relativeTop = 0
  let slots: LineSlot[] = [{ leftTwips: box.left, rightTwips: rightEdge }]
  let slotIndex = 0
  let slotUsed = 0
  let parts: Part[] = []
  let partSlots: number[] = []
  let hasWord = false
  let lineEndedByBreak = false
  let pendingForcedBreak = false
  let trailingPageBreak = false

  const beginLine = (first: boolean): void => {
    parts = []
    partSlots = []
    slotIndex = 0
    slotUsed = 0
    hasWord = false
    let markerShift = 0
    if (first && props.numberingMarker) {
      const marker = props.numberingMarker
      const markerFont = fonts.require(marker.style.family, marker.style.bold, marker.style.italic)
      const markerWidth =
        markerFont.widthTwips(marker.text, textSizePt(marker.style)) *
        characterScaleOf(marker.style)
      markerShift =
        marker.justify === 'center' ? Math.round(markerWidth / 2) : Math.round(markerWidth)
    }
    const normalStart = box.left + props.indentLeft + (first ? props.firstLine - markerShift : 0)
    const requested = lineSlots?.(relativeTop, nominalContentHeight, normalStart, rightEdge)
    const candidates = (requested ?? [{ leftTwips: normalStart, rightTwips: rightEdge }]).filter(
      (slot) => slot.rightTwips - slot.leftTwips > 0.01,
    )
    slots =
      candidates.length > 0 ? candidates : [{ leftTwips: normalStart, rightTwips: normalStart }]
  }

  const placeWidth = (width: number, addPart: () => void): void => {
    while (true) {
      const slot = slots[slotIndex] ?? slots[slots.length - 1]
      const slotWidth = slot.rightTwips - slot.leftTwips
      if (slotUsed + width <= slotWidth + 0.01) {
        addPart()
        slotUsed += width
        return
      }
      if (slotIndex + 1 < slots.length) {
        slotIndex += 1
        slotUsed = 0
        continue
      }
      if (!hasWord) {
        slotIndex = 0
        slotUsed = 0
        addPart()
        slotUsed = width
        return
      }
      finishLine(true, false)
      beginLine(false)
    }
  }

  const finishLine = (justifyAllowed: boolean, allowEmpty: boolean): void => {
    const groups: Part[][] = slots.map(() => [])
    for (let index = 0; index < parts.length; index += 1) {
      const groupIndex = Math.min(partSlots[index] ?? 0, groups.length - 1)
      groups[Math.max(0, groupIndex)].push(parts[index])
    }
    for (const group of groups) {
      while (group.length > 0) {
        const last = group[group.length - 1]
        if (last.kind === 'text' && last.spaces > 0) group.pop()
        else break
      }
    }
    const isEmpty = !groups.some((group) =>
      group.some((part) => part.kind === 'text' || part.kind === 'image'),
    )
    if (isEmpty) {
      const anchors: LaidAnchor[] = parts
        .filter((part): part is AnchorPart => part.kind === 'anchor')
        .map(laidAnchor)
      const lineAnchors: LaidLineAnchor[] = parts
        .filter((part): part is LineAnchorPart => part.kind === 'lineAnchor')
        .map(({ kind: _kind, ...line }) => line)
      parts = []
      partSlots = []
      slotIndex = 0
      slotUsed = 0
      hasWord = false
      if (!allowEmpty) return
      const natural = markFont.naturalHeightTwips(paragraph.style.sizePt)
      const lineHeight =
        props.lineRule === 'exact'
          ? Math.round(props.line)
          : props.lineRule === 'atLeast'
            ? Math.max(Math.round(props.line), Math.round(natural))
            : Math.round((natural * props.line) / 240)
      const exactLineHeight =
        props.lineRule === 'exact'
          ? Math.round(props.line)
          : props.lineRule === 'atLeast'
            ? Math.max(Math.round(props.line), natural)
            : (natural * props.line) / 240
      const baselineOffset =
        props.lineRule === 'exact'
          ? Math.round(lineHeight * 0.8)
          : Math.round(markFont.ascentTwips(paragraph.style.sizePt))
      const descentTwips = Math.max(
        0,
        Math.round(
          markFont.naturalHeightTwips(paragraph.style.sizePt) -
            markFont.ascentTwips(paragraph.style.sizePt),
        ),
      )
      const textBottomTwips = baselineOffset + descentTwips
      relativeTop += lineHeight
      lines.push({
        fragments: [],
        images: [],
        anchors,
        lineAnchors,
        textBottomTwips,
        lineHeight,
        exactLineHeight,
        baselineOffset,
        forcedBreakBefore: pendingForcedBreak,
      })
      pendingForcedBreak = false
      lineEndedByBreak = false
      return
    }

    const allParts = groups.flat()
    let dominantStyle = paragraph.style
    let dominantFont = markFont
    let dominantNatural = -1
    let positionRiseTwips = 0
    let positionDropTwips = 0
    for (const part of allParts) {
      if (part.kind !== 'text') continue
      const natural = part.font.naturalHeightTwips(part.style.sizePt)
      if (natural > dominantNatural) {
        dominantNatural = natural
        dominantFont = part.font
        dominantStyle = part.style
      }
      const position = positionOffsetTwips(part.style)
      if (position > 0) positionRiseTwips = Math.max(positionRiseTwips, position)
      else if (position < 0) positionDropTwips = Math.max(positionDropTwips, -position)
    }
    if (dominantNatural < 0) dominantNatural = markFont.naturalHeightTwips(paragraph.style.sizePt)
    const contentNatural = dominantNatural + positionRiseTwips + positionDropTwips
    let lineHeight =
      props.lineRule === 'exact'
        ? Math.round(props.line)
        : props.lineRule === 'atLeast'
          ? Math.max(Math.round(props.line), Math.round(contentNatural))
          : Math.round((contentNatural * props.line) / 240)
    let exactLineHeight =
      props.lineRule === 'exact'
        ? Math.round(props.line)
        : props.lineRule === 'atLeast'
          ? Math.max(props.line, contentNatural)
          : (contentNatural * props.line) / 240
    let baselineOffset =
      (props.lineRule === 'exact'
        ? Math.round(lineHeight * 0.8)
        : Math.round(dominantFont.ascentTwips(dominantStyle.sizePt))) + positionRiseTwips
    const imageParts = allParts.filter((part): part is ImagePart => part.kind === 'image')
    if (imageParts.length > 0) {
      const normalLineHeight = lineHeight
      const normalBaselineOffset = baselineOffset
      const hasText = allParts.some((part) => part.kind === 'text')
      const plainImages = imageParts.filter((part) => part.rotation === undefined)
      const rotatedImages = imageParts.filter((part) => part.rotation !== undefined)
      const bottomRotatedImages = rotatedImages.filter((part) => part.rotationBaseline === 'bottom')
      const topRotatedImages = rotatedImages.filter((part) => part.rotationBaseline !== 'bottom')
      const bottomImages = [...plainImages, ...bottomRotatedImages]
      if (bottomImages.length > 0) {
        const maxImageHeight = Math.max(
          ...bottomImages.map((part) =>
            part.rotation === undefined ? part.heightTwips : anchorBox(part).heightTwips,
          ),
        )
        if (hasText) {
          baselineOffset = Math.max(normalBaselineOffset, maxImageHeight)
          const descent = Math.max(0, normalLineHeight - normalBaselineOffset)
          lineHeight = Math.max(normalLineHeight, baselineOffset + descent)
        } else {
          baselineOffset = maxImageHeight
          lineHeight = Math.max(normalLineHeight, maxImageHeight + IMAGE_ONLY_LINE_EXTRA_TWIPS)
        }
      }
      if (topRotatedImages.length > 0) {
        const maxRotatedHeight = Math.max(
          ...topRotatedImages.map((part) => anchorBox(part).heightTwips),
        )
        if (hasText) {
          baselineOffset = plainImages.length > 0 ? baselineOffset : normalBaselineOffset
          lineHeight = Math.max(
            lineHeight,
            baselineOffset + maxRotatedHeight + ROTATED_INLINE_IMAGE_EXTRA_TWIPS,
          )
        } else {
          lineHeight = Math.max(lineHeight, maxRotatedHeight + ROTATED_INLINE_IMAGE_EXTRA_TWIPS)
        }
      }
      exactLineHeight = lineHeight
    }

    const fragments: LaidFragment[] = []
    const images: LaidImage[] = []
    const anchors: LaidAnchor[] = parts
      .filter((part): part is AnchorPart => part.kind === 'anchor')
      .map(laidAnchor)
    const lineAnchors: LaidLineAnchor[] = parts
      .filter((part): part is LineAnchorPart => part.kind === 'lineAnchor')
      .map(({ kind: _kind, ...line }) => line)
    type Frag = { text: string; style: RunStyle; font: ParsedFont; width: number; spaces: number }

    for (let groupIndex = 0; groupIndex < groups.length; groupIndex += 1) {
      const group = groups[groupIndex]
      if (group.length === 0) continue
      const slot = slots[Math.min(groupIndex, slots.length - 1)]
      const slotWidth = slot.rightTwips - slot.leftTwips
      let used = 0
      let spaceCount = 0
      for (const part of group) {
        if (part.kind === 'text') {
          used += part.width
          spaceCount += part.spaces
        } else if (part.kind === 'gap') {
          used += part.width
        } else if (part.kind === 'image') {
          used += anchorBox(part).widthTwips
        }
      }
      let offset = 0
      let extra = 0
      if (props.align === 'center') offset = Math.max(0, (slotWidth - used) / 2)
      else if (props.align === 'right') offset = Math.max(0, slotWidth - used)
      else if (
        ((props.align === 'justify' && justifyAllowed) || props.align === 'distribute') &&
        spaceCount > 0 &&
        used < slotWidth
      ) {
        extra = (slotWidth - used) / spaceCount
      }

      let x = slot.leftTwips + offset
      let frag: Frag | null = null
      const flush = () => {
        if (!frag) return
        const total = frag.width + extra * frag.spaces
        fragments.push({
          text: frag.text,
          xTwips: x,
          widthTwips: total,
          style: frag.style,
          font: frag.font,
          spaces: frag.spaces,
          wordSpacingTwips: extra > 0 && frag.spaces > 0 ? extra : 0,
        })
        x += total
        frag = null
      }
      for (const part of group) {
        if (part.kind === 'gap') {
          flush()
          x += part.width
          continue
        }
        if (part.kind === 'anchor' || part.kind === 'lineAnchor') continue
        if (part.kind === 'image') {
          flush()
          if (part.rotation !== undefined) {
            const box = anchorBox(part)
            const crop = part.crop
            const cropWidth = crop ? 1 - crop.left - crop.right : 1
            const cropHeight = crop ? 1 - crop.top - crop.bottom : 1
            const fullWidthTwips =
              crop && cropWidth > 0 ? Math.round(box.widthTwips / cropWidth) : box.widthTwips
            const fullHeightTwips =
              crop && cropHeight > 0 ? Math.round(box.heightTwips / cropHeight) : box.heightTwips
            const cropLeftTwips = crop ? Math.round(fullWidthTwips * crop.left) : 0
            const cropTopTwips = crop ? Math.round(fullHeightTwips * crop.top) : 0
            const visibleTopTwips =
              part.rotationBaseline === 'bottom'
                ? baselineOffset - box.heightTwips
                : allParts.some((candidate) => candidate.kind === 'text')
                  ? baselineOffset
                  : 0
            images.push({
              assetId: part.assetId,
              inline: true,
              xTwips: x - cropLeftTwips,
              topOffsetTwips: visibleTopTwips - cropTopTwips,
              widthTwips: fullWidthTwips,
              heightTwips: fullHeightTwips,
              ...(part.alt ? { alt: part.alt } : {}),
              ...(crop ? { crop } : {}),
              rotation: part.rotation,
              ...(part.legacyRotation ? { legacyRotation: true } : {}),
              ...(part.flipH ? { flipH: true } : {}),
              ...(part.flipV ? { flipV: true } : {}),
              sourceWidthTwips: part.widthTwips,
              sourceHeightTwips: part.heightTwips,
            })
            x += box.widthTwips
            continue
          }
          const crop = part.crop
          const cropWidth = crop ? 1 - crop.left - crop.right : 1
          const cropHeight = crop ? 1 - crop.top - crop.bottom : 1
          const fullWidthTwips =
            crop && cropWidth > 0 ? Math.round(part.widthTwips / cropWidth) : part.widthTwips
          const fullHeightTwips =
            crop && cropHeight > 0 ? Math.round(part.heightTwips / cropHeight) : part.heightTwips
          const cropLeftTwips = crop ? Math.round(fullWidthTwips * crop.left) : 0
          const cropTopTwips = crop ? Math.round(fullHeightTwips * crop.top) : 0
          images.push({
            assetId: part.assetId,
            inline: true,
            xTwips: x - cropLeftTwips,
            topOffsetTwips: baselineOffset - part.heightTwips - cropTopTwips,
            widthTwips: fullWidthTwips,
            heightTwips: fullHeightTwips,
            ...(part.alt ? { alt: part.alt } : {}),
            ...(crop ? { crop } : {}),
            ...(part.flipH ? { flipH: true } : {}),
            ...(part.flipV ? { flipV: true } : {}),
          })
          x += part.widthTwips
          continue
        }
        if (!frag || !sameStyle(frag.style, part.style)) {
          flush()
          frag = { text: '', style: part.style, font: part.font, width: 0, spaces: 0 }
        }
        frag.text += part.text
        frag.width += part.width
        frag.spaces += part.spaces
      }
      flush()
    }
    const descentTwips = Math.max(
      0,
      Math.round(
        dominantFont.naturalHeightTwips(dominantStyle.sizePt) -
          dominantFont.ascentTwips(dominantStyle.sizePt),
      ),
    )
    relativeTop += lineHeight
    lines.push({
      fragments,
      images,
      anchors,
      lineAnchors,
      textBottomTwips: baselineOffset + descentTwips + positionDropTwips,
      lineHeight,
      exactLineHeight,
      baselineOffset,
      forcedBreakBefore: pendingForcedBreak,
    })
    pendingForcedBreak = false
    lineEndedByBreak = false
    parts = []
    partSlots = []
    slotIndex = 0
    slotUsed = 0
    hasWord = false
  }

  const nextTabTarget = (
    currentAbs: number,
    chunkWidth: number,
    decimalWidth: number,
  ): { target: number; leader?: TabStop['leader'] } => {
    for (const stop of props.tabs) {
      const stopAbs = box.left + stop.posTwips
      const chosen =
        stop.kind === 'left' || stop.kind === 'bar'
          ? stopAbs >= currentAbs - 0.01
            ? stopAbs
            : undefined
          : stop.kind === 'center'
            ? stopAbs >= currentAbs - 0.01 && stopAbs - chunkWidth / 2 >= currentAbs - 0.01
              ? stopAbs - chunkWidth / 2
              : undefined
            : stop.kind === 'right'
              ? stopAbs > currentAbs - 0.01 && stopAbs - chunkWidth >= currentAbs - 0.01
                ? stopAbs - chunkWidth
                : undefined
              : stopAbs >= currentAbs - 0.01 && stopAbs - decimalWidth >= currentAbs - 0.01
                ? stopAbs - decimalWidth
                : undefined
      if (chosen !== undefined) {
        return stop.leader ? { target: chosen, leader: stop.leader } : { target: chosen }
      }
    }
    const intervals = Math.floor((currentAbs - box.left) / defaultTabTwips + 1e-6) + 1
    return { target: box.left + intervals * defaultTabTwips }
  }

  beginLine(true)
  for (let tokenIndex = 0; tokenIndex < tokens.length; tokenIndex += 1) {
    const token = tokens[tokenIndex]
    if (token.kind === 'break') {
      finishLine(false, true)
      beginLine(false)
      lineEndedByBreak = true
      continue
    }
    if (token.kind === 'pageBreak') {
      if (hasWord || parts.some((part) => part.kind === 'text' && part.spaces === 0)) {
        finishLine(false, false)
      }
      pendingForcedBreak = true
      trailingPageBreak = true
      beginLine(false)
      lineEndedByBreak = true
      continue
    }
    trailingPageBreak = false
    lineEndedByBreak = false
    if (token.kind === 'tab') {
      const slot = slots[slotIndex] ?? slots[slots.length - 1]
      const currentAbs = slot.leftTwips + slotUsed
      let chunkWidth = 0
      let decimalWidth: number | undefined
      for (let ahead = tokenIndex + 1; ahead < tokens.length; ahead += 1) {
        const next = tokens[ahead]
        if (next.kind === 'tab' || next.kind === 'break' || next.kind === 'pageBreak') break
        if (next.kind === 'image') chunkWidth += next.widthTwips
        else if (next.kind === 'word' || next.kind === 'space') chunkWidth += next.width
        if (!decimalWidth && next.kind === 'word') {
          const dot = next.text.indexOf('.')
          const prefix = dot >= 0 ? next.text.slice(0, dot) : next.text
          decimalWidth =
            next.font.widthTwips(prefix, textSizePt(next.style)) * characterScaleOf(next.style)
        }
      }
      let activeSlot = slot
      let activeAbs = currentAbs
      let tab = nextTabTarget(activeAbs, chunkWidth, decimalWidth ?? chunkWidth)
      let gap = Math.max(0, tab.target - activeAbs)
      while (
        slots.length > 1 &&
        gap > activeSlot.rightTwips - activeSlot.leftTwips - slotUsed + 0.01
      ) {
        if (slotIndex + 1 < slots.length) {
          slotIndex += 1
          slotUsed = 0
          activeSlot = slots[slotIndex]
          activeAbs = activeSlot.leftTwips
          tab = nextTabTarget(activeAbs, chunkWidth, decimalWidth ?? chunkWidth)
          gap = Math.max(0, tab.target - activeAbs)
          continue
        }
        if (hasWord) {
          finishLine(true, false)
          beginLine(false)
          activeSlot = slots[slotIndex] ?? slots[slots.length - 1]
          slotUsed = 0
          activeAbs = activeSlot.leftTwips
          tab = nextTabTarget(activeAbs, chunkWidth, decimalWidth ?? chunkWidth)
          gap = Math.max(0, tab.target - activeAbs)
          continue
        }
        break
      }
      if (tab.leader && gap > 0) {
        const char =
          tab.leader === 'dot'
            ? '.'
            : tab.leader === 'hyphen'
              ? '-'
              : tab.leader === 'middleDot'
                ? '\u00b7'
                : '_'
        const leaderWidth = token.font.widthTwips(char, textSizePt(token.style))
        const quantized = Math.floor(leaderWidth)
        const count =
          quantized > 0
            ? tab.leader === 'heavy'
              ? Math.ceil(gap / quantized)
              : tab.leader === 'middleDot'
                ? Math.floor(gap / quantized)
                : Math.round(gap / leaderWidth)
            : 0
        if (count > 0) {
          parts.push({
            kind: 'text',
            text: char.repeat(count),
            style: token.style,
            font: token.font,
            width: gap,
            spaces: 0,
          })
          partSlots.push(slotIndex)
          parts.push({ kind: 'gap', width: 0 })
          partSlots.push(slotIndex)
          slotUsed += gap
          continue
        }
      }
      parts.push({ kind: 'gap', width: gap })
      partSlots.push(slotIndex)
      slotUsed += gap
      continue
    }
    if (token.kind === 'image') {
      placeWidth(anchorBox(token).widthTwips, () => {
        parts.push({
          kind: 'image',
          assetId: token.assetId,
          widthTwips: token.widthTwips,
          heightTwips: token.heightTwips,
          ...(token.alt ? { alt: token.alt } : {}),
          ...(token.crop ? { crop: token.crop } : {}),
          ...(token.rotation !== undefined ? { rotation: token.rotation } : {}),
          ...(token.rotationBaseline !== undefined
            ? { rotationBaseline: token.rotationBaseline }
            : {}),
          ...(token.legacyRotation ? { legacyRotation: true } : {}),
          ...(token.flipH ? { flipH: true } : {}),
          ...(token.flipV ? { flipV: true } : {}),
        })
        partSlots.push(slotIndex)
      })
      hasWord = true
      continue
    }
    if (token.kind === 'lineAnchor') {
      parts.push({
        kind: 'lineAnchor',
        xTwips: token.xTwips,
        yTwips: token.yTwips,
        widthTwips: token.widthTwips,
        heightTwips: token.heightTwips,
        color: token.color,
        strokeWidthTwips: token.strokeWidthTwips,
        ...(token.arrowStart ? { arrowStart: true } : {}),
        ...(token.arrowEnd ? { arrowEnd: true } : {}),
      })
      partSlots.push(slotIndex)
      continue
    }
    if (token.kind === 'anchor') {
      parts.push({
        kind: 'anchor',
        assetId: token.assetId,
        widthTwips: token.widthTwips,
        heightTwips: token.heightTwips,
        ...(token.alt ? { alt: token.alt } : {}),
        ...(token.crop ? { crop: token.crop } : {}),
        ...(token.rotation !== undefined ? { rotation: token.rotation } : {}),
        ...(token.legacyRotation ? { legacyRotation: true } : {}),
        ...(token.flipH ? { flipH: true } : {}),
        ...(token.flipV ? { flipV: true } : {}),
        behindDoc: token.behindDoc,
        position: token.position,
        wrap: token.wrap,
        ...(token.wrapText ? { wrapText: token.wrapText } : {}),
        ...(token.wrapContour ? { wrapContour: token.wrapContour } : {}),
        distanceTopTwips: token.distanceTopTwips,
        distanceBottomTwips: token.distanceBottomTwips,
        distanceLeftTwips: token.distanceLeftTwips,
        distanceRightTwips: token.distanceRightTwips,
      })
      partSlots.push(slotIndex)
      continue
    }
    if (token.kind === 'space') {
      parts.push({
        kind: 'text',
        text: token.text,
        style: token.style,
        font: token.font,
        width: token.width,
        spaces: 1,
      })
      partSlots.push(slotIndex)
      slotUsed += token.width
      continue
    }
    placeWidth(token.width, () => {
      parts.push({
        kind: 'text',
        text: token.text,
        style: token.style,
        font: token.font,
        width: token.width,
        spaces: 0,
      })
      partSlots.push(slotIndex)
    })
    hasWord = true
  }

  if (!lineEndedByBreak) finishLine(false, true)
  if (pendingForcedBreak && lines.length > 0) trailingPageBreak = true
  return { lines, trailingPageBreak }
}

type CellBlock = {
  lines: Array<{ line: LaidLine; top: number }>
  exactHeight: number
  borderBoxes: ParagraphBorderBox[]
  keepBreaks?: number[]
  tables?: Array<{ top: number; laid: LaidTable }>
}

type LaidCell = {
  cell: TableCell
  rowStart: number
  rowEnd: number
  colStart: number
  colSpan: number
  xTwips: number
  widthTwips: number
  borders: CellBorders
  borderTopTwips: number
  block: CellBlock
}

type LaidTable = {
  rowHeights: number[]
  cellsByRow: LaidCell[][]
  headerCount: number
  afterTwips: number
}

function tableBorderWidthTwips(edge: BorderEdge | undefined): number {
  if (!edge) return 0
  const base = Math.round((edge.widthEighths * 20) / 8)
  return edge.style === 'double' ? base * 3 : base
}

type AnchorBox = {
  widthTwips: number
  heightTwips: number
}

function anchorBox(anchor: Pick<LaidAnchor, 'widthTwips' | 'heightTwips' | 'rotation'>): AnchorBox {
  if (anchor.rotation === undefined) {
    return { widthTwips: anchor.widthTwips, heightTwips: anchor.heightTwips }
  }
  const radians = (anchor.rotation * Math.PI) / 180
  const cos = Math.abs(Math.cos(radians))
  const sin = Math.abs(Math.sin(radians))
  return {
    widthTwips: Math.round(anchor.widthTwips * cos + anchor.heightTwips * sin),
    heightTwips: Math.round(anchor.widthTwips * sin + anchor.heightTwips * cos),
  }
}

function resolveAnchorPosition(
  anchor: Pick<LaidAnchor, 'widthTwips' | 'heightTwips' | 'rotation' | 'position'>,
  geometry: PageGeometry,
): { xTwips: number; yTwips: number } {
  const box = anchorBox(anchor)
  const widthDelta = (box.widthTwips - anchor.widthTwips) / 2
  const heightDelta = (box.heightTwips - anchor.heightTwips) / 2
  const horizontal = anchor.position.horizontal
  const hArea =
    horizontal.relativeFrom === 'page'
      ? { start: 0, size: geometry.widthTwips }
      : {
          start: geometry.marginLeft,
          size: geometry.widthTwips - geometry.marginLeft - geometry.marginRight,
        }
  let xTwips: number
  if (horizontal.offsetTwips !== undefined) {
    xTwips = hArea.start + horizontal.offsetTwips
  } else if (horizontal.align === 'left') {
    xTwips = hArea.start + widthDelta
  } else if (horizontal.align === 'center') {
    xTwips = hArea.start + (hArea.size - anchor.widthTwips) / 2
  } else {
    xTwips = hArea.start + hArea.size - anchor.widthTwips - widthDelta
  }
  const vertical = anchor.position.vertical
  const vArea =
    vertical.relativeFrom === 'page'
      ? { start: 0, size: geometry.heightTwips }
      : {
          start: geometry.marginTop,
          size: geometry.heightTwips - geometry.marginTop - geometry.marginBottom,
        }
  let yTwips: number
  if (vertical.offsetTwips !== undefined) {
    yTwips = vArea.start + vertical.offsetTwips
  } else if (vertical.align === 'top') {
    yTwips = vArea.start + heightDelta
  } else if (vertical.align === 'center') {
    yTwips = vArea.start + (vArea.size - anchor.heightTwips) / 2
  } else {
    yTwips = vArea.start + vArea.size - anchor.heightTwips - heightDelta
  }
  return { xTwips, yTwips }
}

function anchorBounds(
  anchor: Pick<LaidAnchor, 'widthTwips' | 'heightTwips' | 'rotation'>,
  position: { xTwips: number; yTwips: number },
): { leftTwips: number; topTwips: number; widthTwips: number; heightTwips: number } {
  const box = anchorBox(anchor)
  const centerXTwips = position.xTwips + anchor.widthTwips / 2
  const centerYTwips = position.yTwips + anchor.heightTwips / 2
  return {
    leftTwips: centerXTwips - box.widthTwips / 2,
    topTwips: centerYTwips - box.heightTwips / 2,
    widthTwips: box.widthTwips,
    heightTwips: box.heightTwips,
  }
}

function croppedAnchorBounds(
  anchor: Pick<LaidAnchor, 'crop'>,
  bounds: { leftTwips: number; topTwips: number; widthTwips: number; heightTwips: number },
): { leftTwips: number; topTwips: number; widthTwips: number; heightTwips: number } {
  const crop = anchor.crop
  if (!crop) return bounds
  const cropWidth = 1 - crop.left - crop.right
  const cropHeight = 1 - crop.top - crop.bottom
  if (cropWidth <= 0 || cropHeight <= 0) return bounds
  const widthTwips = Math.round(bounds.widthTwips / cropWidth)
  const heightTwips = Math.round(bounds.heightTwips / cropHeight)
  return {
    leftTwips: bounds.leftTwips - Math.round(widthTwips * crop.left),
    topTwips: bounds.topTwips - Math.round(heightTwips * crop.top),
    widthTwips,
    heightTwips,
  }
}

function layoutCellBlocks(
  blocks: DocumentBlock[],
  box: TextBox,
  fonts: FontSet,
  defaultTabTwips: number,
  geometry: PageGeometry,
): CellBlock {
  const lines: Array<{ line: LaidLine; top: number }> = []
  const borderBoxes: ParagraphBorderBox[] = []
  const tables: Array<{ top: number; laid: LaidTable }> = []
  const keepBreaks: number[] = []
  let cursor = 0
  let exact = 0
  for (let blockIndex = 0; blockIndex < blocks.length; blockIndex += 1) {
    const block = blocks[blockIndex]
    if (block.kind === 'table') {
      const laid = laidTable(block.table, fonts, geometry, defaultTabTwips, {
        leftTwips: box.left,
        widthTwips: box.right - box.left,
      })
      if (laid.rowHeights.length > 0) {
        const height = laid.rowHeights.reduce((sum, value) => sum + value, 0) + laid.afterTwips
        tables.push({ top: cursor, laid })
        cursor += height
        exact += height
      }
      continue
    }
    const paragraph = block.paragraph
    const prevBlock = blocks[blockIndex - 1]
    const nextBlock = blocks[blockIndex + 1]
    const startLine = lines.length
    const spacing = paragraphSpacingWith(
      paragraph,
      prevBlock?.kind === 'paragraph' ? prevBlock.paragraph : undefined,
      nextBlock?.kind === 'paragraph' ? nextBlock.paragraph : undefined,
    )
    const built = buildParagraphLines(paragraph, fonts, box, undefined, undefined, defaultTabTwips)
    const shading = paragraph.props.shading
      ? {
          color: paragraph.props.shading,
          leftTwips: box.left + paragraph.props.indentLeft,
          rightTwips: box.right - paragraph.props.indentRight,
        }
      : undefined
    if (shading) for (const line of built.lines) line.shading = shading
    cursor += spacing.before
    exact += spacing.before
    const borders = paragraph.props.borders
    const topPadding = borders?.top ? paragraphEdgeFlowPadding(borders.top) : 0
    const bottomPadding = borders?.bottom ? paragraphEdgeFlowPadding(borders.bottom) : 0
    cursor += topPadding
    exact += topPadding
    const firstLineTop = cursor
    let lastLineTop = cursor
    for (const line of built.lines) {
      lastLineTop = cursor
      lines.push({ line, top: cursor })
      cursor += line.lineHeight
      exact += line.exactLineHeight
    }
    if (borders && built.lines.length > 0) {
      const last = built.lines[built.lines.length - 1]
      borderBoxes.push({
        borders,
        leftBoundaryTwips: box.left + paragraph.props.indentLeft,
        rightBoundaryTwips: box.right - paragraph.props.indentRight,
        topBoundaryTwips: firstLineTop,
        bottomBoundaryTwips: lastLineTop + last.textBottomTwips,
      })
    }
    const endLine = lines.length
    if (paragraph.props.keepLines && endLine - startLine > 1) {
      for (let boundary = startLine + 1; boundary < endLine; boundary += 1) {
        keepBreaks.push(boundary)
      }
    }
    if (paragraph.props.keepNext && blockIndex < blocks.length - 1 && endLine > startLine) {
      keepBreaks.push(endLine)
    }
    cursor += bottomPadding
    exact += bottomPadding
    cursor += spacing.after
    exact += spacing.after
  }
  return {
    lines,
    exactHeight: exact,
    borderBoxes,
    ...(tables.length > 0 ? { tables } : {}),
    ...(keepBreaks.length > 0
      ? { keepBreaks: [...new Set(keepBreaks)].sort((a, b) => a - b) }
      : {}),
  }
}

function laidTable(
  table: Table,
  fonts: FontSet,
  geometry: PageGeometry,
  defaultTabTwips: number,
  container?: { leftTwips: number; widthTwips: number },
): LaidTable {
  const textWidthTwips = container
    ? container.widthTwips
    : geometry.widthTwips - geometry.marginLeft - geometry.marginRight
  const areaLeftTwips = container ? container.leftTwips : geometry.marginLeft
  const storedGrid = table.gridTwips
  const scaleGrid = (source: number[]): number[] => {
    const sourceWidth = source.reduce((sum, width) => sum + width, 0)
    if (table.autoFit && textWidthTwips > 0 && sourceWidth > textWidthTwips) {
      const scaled = source.map((width) =>
        Math.max(1, Math.round((width * textWidthTwips) / sourceWidth)),
      )
      const last = scaled.length - 1
      if (last >= 0)
        scaled[last] = Math.max(
          1,
          scaled[last] + textWidthTwips - scaled.reduce((a, b) => a + b, 0),
        )
      return scaled
    }
    return source
  }
  const grid = scaleGrid(storedGrid)
  const rows = table.rows
  const rowGrids = rows.map((row) =>
    row.gridTwips && row.gridTwips.length > 0 ? scaleGrid(row.gridTwips) : grid,
  )
  const firstCell = rows[0]?.cells[0]
  const leftBorderTwips = tableBorderWidthTwips(firstCell?.borders.left)
  const tableWidthTwips = grid.reduce((sum, width) => sum + width, 0)
  const freeTwips = Math.max(0, textWidthTwips - tableWidthTwips)
  const alignedCenter = table.alignment === 'center'
  const alignedRight = table.alignment === 'right'
  const alignOffsetTwips = alignedCenter ? Math.round(freeTwips / 2) : alignedRight ? freeTwips : 0
  const indentOffsetTwips =
    !alignedCenter && !alignedRight && table.indentTwips !== undefined
      ? table.indentTwips - table.margins.left
      : 0
  const originX =
    table.floating && !container
      ? table.floating.horizontalAlign === 'center'
        ? geometry.marginLeft + (textWidthTwips - tableWidthTwips) / 2
        : table.floating.horizontalAlign === 'right'
          ? geometry.marginLeft + textWidthTwips - tableWidthTwips
          : geometry.marginLeft + table.floating.offsetLeftTwips
      : areaLeftTwips +
        alignOffsetTwips +
        (table.indentTwips !== undefined && !alignedCenter && !alignedRight
          ? indentOffsetTwips
          : -leftBorderTwips / 2)
  const rowColXs = rowGrids.map((rowGrid) => {
    const positions: number[] = [originX]
    for (const width of rowGrid) positions.push(positions[positions.length - 1] + width)
    return positions
  })
  const cellGeometry = new Map<TableCell, { xTwips: number; widthTwips: number }>()
  for (let r = 0; r < rows.length; r += 1) {
    const rowGrid = rowGrids[r]!
    const gridXs = rowColXs[r]!
    for (const cell of rows[r].cells) {
      const colSpan = Math.max(1, cell.colSpan)
      const colStart = cell.colStart
      const xTwips = gridXs[colStart] ?? originX
      const gridWidth = rowGrid
        .slice(colStart, colStart + colSpan)
        .reduce((sum, width) => sum + width, 0)
      cellGeometry.set(cell, {
        xTwips,
        widthTwips: gridWidth > 0 ? gridWidth : cell.widthTwips,
      })
    }
  }

  type MergeInfo = { startRow: number; endRow: number; endCell?: TableCell }
  const mergeEnds = new Map<TableCell, MergeInfo>()
  let active: Array<{ xTwips: number; widthTwips: number; merge: MergeInfo }> = []
  const sameArea = (xTwips: number, widthTwips: number, cell: TableCell): boolean => {
    const geometry = cellGeometry.get(cell)!
    return (
      Math.abs(geometry.xTwips - xTwips) <= 1 && Math.abs(geometry.widthTwips - widthTwips) <= 1
    )
  }
  for (let r = 0; r < rows.length; r += 1) {
    for (const cell of rows[r].cells) {
      const geometry = cellGeometry.get(cell)!
      if (cell.vMerge === 'continue') {
        const entry = active.find((candidate) =>
          sameArea(candidate.xTwips, candidate.widthTwips, cell),
        )
        if (entry) {
          entry.merge.endRow = r
          entry.merge.endCell = cell
        }
        continue
      }
      active = active.filter((candidate) => !sameArea(candidate.xTwips, candidate.widthTwips, cell))
      if (cell.vMerge === 'restart') {
        const merge: MergeInfo = { startRow: r, endRow: r }
        mergeEnds.set(cell, merge)
        active.push({
          xTwips: geometry.xTwips,
          widthTwips: geometry.widthTwips,
          merge,
        })
      }
    }
  }

  const cellsByRow: LaidCell[][] = rows.map(() => [])
  const laidForCell = new Map<TableCell, LaidCell>()
  for (let r = 0; r < rows.length; r += 1) {
    for (const cell of rows[r].cells) {
      if (cell.vMerge === 'continue') continue
      const colSpan = Math.max(1, cell.colSpan)
      const colStart = cell.colStart
      const { xTwips, widthTwips } = cellGeometry.get(cell)!
      const merge = mergeEnds.get(cell)
      const rowEnd = merge ? merge.endRow : r
      const box: TextBox = {
        left: xTwips + cell.margins.left,
        right: xTwips + widthTwips - cell.margins.right,
      }
      const cellBlocks: DocumentBlock[] =
        cell.blocks ??
        cell.paragraphs.map((paragraph) => ({ kind: 'paragraph' as const, paragraph }))
      const block = layoutCellBlocks(cellBlocks, box, fonts, defaultTabTwips, geometry)
      const borders: CellBorders = { ...cell.borders }
      if (rowEnd > r) {
        const endCell = merge?.endCell
        if (endCell?.borders.bottom) borders.bottom = endCell.borders.bottom
        if (endCell?.borders.left) borders.left = endCell.borders.left
        if (endCell?.borders.right) borders.right = endCell.borders.right
      }
      const laid: LaidCell = {
        cell,
        rowStart: r,
        rowEnd,
        colStart,
        colSpan,
        xTwips,
        widthTwips,
        borders,
        borderTopTwips: tableBorderWidthTwips(borders.top),
        block,
      }
      cellsByRow[r].push(laid)
      laidForCell.set(cell, laid)
    }
  }

  const rowHeights = rows.map((row) => {
    if (row.heightRule === 'exact' && row.storedHeightTwips !== undefined) {
      return row.storedHeightTwips
    }
    let maxExtent = 0
    let maxMargins = 0
    let topBorder = 0
    for (const cell of row.cells) {
      const margins = cell.margins.top + cell.margins.bottom
      maxMargins = Math.max(maxMargins, margins)
      topBorder = Math.max(topBorder, tableBorderWidthTwips(cell.borders.top))
      if (cell.vMerge === 'continue') continue
      const laid = laidForCell.get(cell)
      if (!laid || laid.rowEnd > laid.rowStart) continue
      maxExtent = Math.max(maxExtent, laid.block.exactHeight + margins)
    }
    const stored = row.storedHeightTwips !== undefined ? row.storedHeightTwips + maxMargins : 0
    return Math.floor(Math.max(maxExtent, stored) + topBorder)
  })

  for (let r = 0; r < rows.length; r += 1) {
    for (const laid of cellsByRow[r]) {
      if (laid.rowEnd <= laid.rowStart) continue
      const required = Math.floor(
        laid.block.exactHeight +
          laid.cell.margins.top +
          laid.cell.margins.bottom +
          laid.borderTopTwips,
      )
      let covered = 0
      for (let index = laid.rowStart; index <= laid.rowEnd; index += 1) {
        covered += rowHeights[index]
      }
      if (required > covered) rowHeights[laid.rowEnd] += required - covered
    }
  }

  let headerCount = 0
  while (headerCount < rows.length && rows[headerCount].isHeader) headerCount += 1
  const lastRow = rows[rows.length - 1]
  const afterTwips = Math.max(
    0,
    ...(lastRow?.cells ?? []).map((cell) => tableBorderWidthTwips(cell.borders.bottom)),
  )
  return { rowHeights, cellsByRow, headerCount, afterTwips }
}

type LaidSplitCell = {
  laid: LaidCell
  prefix: number[]
  start: number
}

type LaidSplitRow = {
  cells: LaidSplitCell[]
  topBorder: number
}

function makeSplitRow(laid: LaidTable, rowIndex: number): LaidSplitRow | undefined {
  const rowCells = laid.cellsByRow[rowIndex]
  if (rowCells.length === 0) return undefined
  const topBorder = Math.max(0, ...rowCells.map((cell) => tableBorderWidthTwips(cell.borders.top)))
  const cells = rowCells.map((laidCell) => {
    const lines = laidCell.block.lines
    const firstTop = lines[0]?.top ?? 0
    let exactTotal = 0
    for (const placed of lines) exactTotal += placed.line.exactLineHeight
    const gaps: number[] = []
    let internalGaps = 0
    for (let index = 0; index + 1 < lines.length; index += 1) {
      const gap = lines[index + 1].top - lines[index].top - lines[index].line.lineHeight
      gaps.push(gap)
      internalGaps += gap
    }
    const trailing = Math.max(0, laidCell.block.exactHeight - firstTop - exactTotal - internalGaps)
    const prefix = [0]
    for (let index = 0; index < lines.length; index += 1) {
      const leading = index === 0 ? firstTop : 0
      const gap = index + 1 < lines.length ? gaps[index] : trailing
      prefix.push(prefix[index] + leading + lines[index].line.exactLineHeight + gap)
    }
    return { laid: laidCell, prefix, start: 0 }
  })
  return { cells, topBorder }
}

function cellSliceBlock(cell: LaidSplitCell, count: number): CellBlock {
  if (count <= 0) return { lines: [], exactHeight: 0, borderBoxes: [] }
  const lines = cell.laid.block.lines.slice(cell.start, cell.start + count)
  const baseTop = cell.start === 0 ? 0 : lines[0].top
  return {
    lines: lines.map((placed) => ({ line: placed.line, top: placed.top - baseTop })),
    exactHeight: cell.prefix[cell.start + count] - cell.prefix[cell.start],
    borderBoxes: [],
  }
}

function splitRowRemainingHeight(state: LaidSplitRow): number {
  let maxExtent = 0
  let any = false
  for (const cell of state.cells) {
    const total = cell.laid.block.lines.length
    const remaining = total - cell.start
    if (remaining <= 0) continue
    any = true
    const margins = cell.laid.cell.margins.top + cell.laid.cell.margins.bottom
    maxExtent = Math.max(maxExtent, cell.prefix[total] - cell.prefix[cell.start] + margins)
  }
  return any ? Math.floor(maxExtent + state.topBorder) : 0
}

function splitSliceCounts(state: LaidSplitRow, available: number): number[] | undefined {
  const budget = available - state.topBorder
  if (budget <= 0) return undefined
  const counts: number[] = []
  let any = false
  for (const cell of state.cells) {
    const total = cell.laid.block.lines.length
    const remaining = total - cell.start
    if (remaining <= 0) {
      counts.push(0)
      continue
    }
    const margins = cell.laid.cell.margins.top + cell.laid.cell.margins.bottom
    let count = 0
    for (let take = 1; take <= remaining; take += 1) {
      const extent = cell.prefix[cell.start + take] - cell.prefix[cell.start] + margins
      if (extent <= budget + 0.01) count = take
      else break
    }
    if (count < remaining && count > 0) {
      const keepBreaks = new Set(cell.laid.block.keepBreaks ?? [])
      while (count > 0 && keepBreaks.has(cell.start + count)) count -= 1
    }
    if (count === 0) return undefined
    counts.push(count)
    any = true
  }
  return any ? counts : undefined
}

type WrapBand = { topTwips: number; bottomTwips: number }
type SideBand = {
  topTwips: number
  bottomTwips: number
  blockLeftTwips: number
  blockRightTwips: number
  wrapText?: 'left' | 'right' | 'largest'
  contour?: Array<{ x: number; y: number }>
  pictureLeftTwips?: number
  pictureWidthTwips?: number
  pictureTopTwips?: number
  pictureHeightTwips?: number
  distanceLeftTwips?: number
  distanceRightTwips?: number
}

function contourHorizontalSpan(
  contour: Array<{ x: number; y: number }>,
  lineTop: number,
  lineBottom: number,
  pictureTop: number,
  pictureHeight: number,
): { left: number; right: number } | undefined {
  if (pictureHeight <= 0) return undefined
  const y0 = Math.max(0, Math.min(1, (lineTop - pictureTop) / pictureHeight))
  const y1 = Math.max(0, Math.min(1, (lineBottom - pictureTop) / pictureHeight))
  let minY = Infinity
  let maxY = -Infinity
  for (const point of contour) {
    minY = Math.min(minY, point.y)
    maxY = Math.max(maxY, point.y)
  }
  const xs: number[] = []
  if (y0 <= minY && y1 >= maxY) {
    for (const point of contour) xs.push(point.x)
  } else {
    for (const point of contour) {
      if (point.y >= y0 - 1e-9 && point.y <= y1 + 1e-9) xs.push(point.x)
    }
    const addAtY = (y: number): void => {
      for (let index = 0; index < contour.length; index += 1) {
        const a = contour[index]
        const b = contour[(index + 1) % contour.length]
        if (Math.abs(a.y - b.y) < 1e-9) {
          if (Math.abs(y - a.y) < 1e-9) {
            xs.push(a.x, b.x)
          }
          continue
        }
        const low = Math.min(a.y, b.y)
        const high = Math.max(a.y, b.y)
        if (y < low - 1e-9 || y > high + 1e-9) continue
        const t = (y - a.y) / (b.y - a.y)
        if (t >= -1e-9 && t <= 1 + 1e-9) xs.push(a.x + (b.x - a.x) * t)
      }
    }
    addAtY(y0)
    if (y1 !== y0) addAtY(y1)
  }
  if (xs.length === 0) return undefined
  return { left: Math.min(...xs), right: Math.max(...xs) }
}

function skipWrapBands(lineTop: number, line: LaidLine, bands: WrapBand[]): number {
  let top = lineTop
  for (const band of bands) {
    if (top < band.bottomTwips && top + line.textBottomTwips > band.topTwips + 0.01) {
      top = band.bottomTwips
    }
  }
  return top
}

/**
 * Lay out the resolved document model into page display lists.
 *
 * Calibrated against LibreOffice 26.8.3.1:
 * - line height for `auto` = font natural height (ascender - descender + lineGap)
 *   times line / 240, rounded to the twip; `exact` uses the stored twips;
 * - baseline = top + (ascender + lineGap) rounded to the twip for auto, and
 *   0.8 of the line height for exact;
 * - widow and orphan control keeps at least two lines of a split paragraph on
 *   each side;
 * - table rows include top and bottom cell margins, the paragraph spacing, and
 *   the top border width; a stored row height is a minimum for the cell area,
 *   and a merged cell's required height is added to its last covered row.
 *
 * shortcut: next-page sections only, no kerning or shaping, no keep-next or
 * hyphenation, no table row splitting and no nested/floating tables; add them
 * when a fixture inside the committed or private corpus needs them.
 */
export function layoutPages(document: DocumentModel, fonts: FontSet): Page[] {
  const defaultTabTwips = document.defaultTabStopTwips ?? DEFAULT_TAB_TWIPS
  let geometry = document.sections[0].page
  let contentBottom = geometry.heightTwips - geometry.marginBottom
  let contentHeight = geometry.heightTwips - geometry.marginTop - geometry.marginBottom
  const pages: Page[] = []
  const pageSections: number[] = []
  const pageFirstInSection: boolean[] = []
  const pendingAnchors: Array<{ page: Page; anchor: LaidAnchor }> = []
  const pageWrapBands = new Map<Page, WrapBand[]>()
  const pageSideBands = new Map<Page, SideBand[]>()
  let currentSectionIndex = 0
  let activeLineNumbering: SectionLineNumbering | undefined
  let lineNumberCount = 0
  let sectionNeedsFirstPage = true
  let bodyTop = geometry.marginTop
  let currentPage: Page | undefined
  let y = bodyTop
  let pageHasContent = false
  let pendingPage = false
  let fragmentCount = 0

  const addPage = (): void => {
    if (pages.length >= LIMITS.pages) overLimit('page count', LIMITS.pages)
    currentPage = {
      widthPt: geometry.widthTwips / 20,
      heightPt: geometry.heightTwips / 20,
      shapes: [],
      images: [],
      fragments: [],
    }
    pages.push(currentPage)
    pageSections.push(currentSectionIndex)
    pageFirstInSection.push(sectionNeedsFirstPage)
    sectionNeedsFirstPage = false
  }

  const ensurePage = (): Page => {
    if (!currentPage) addPage()
    return currentPage!
  }

  const startPage = (): void => {
    addPage()
    if (activeLineNumbering?.restart === 'newPage') lineNumberCount = 0
    y = bodyTop
    pageHasContent = false
    pendingPage = false
  }

  const displayedPageNumberAt = (index: number): number => {
    let number = 0
    for (let pageIndex = 0; pageIndex <= index; pageIndex += 1) {
      const section = document.sections[pageSections[pageIndex]]
      number =
        pageFirstInSection[pageIndex] && section.pageNumberStart !== undefined
          ? section.pageNumberStart
          : number + 1
    }
    return number
  }

  const emitLine = (page: Page, placed: LaidLine, lineTop: number): void => {
    const baseline = lineTop + placed.baselineOffset
    const lineHeightPt = placed.lineHeight / 20
    for (const fragment of placed.fragments) {
      if (!fragment.text) continue
      const out = makeFragment(
        fragment.text,
        fragment.xTwips / 20,
        lineTop / 20,
        lineHeightPt,
        baseline / 20,
        fragment.widthTwips / 20,
        fragment.style,
        fragment.font,
        fragment.wordSpacingTwips > 0 ? fragment.wordSpacingTwips / 20 : undefined,
      )
      page.fragments.push(out)
      fragmentCount += 1
      if (fragmentCount > LIMITS.fragments) overLimit('text fragment', LIMITS.fragments)
    }
    for (const image of placed.images) {
      page.images.push({
        assetId: image.assetId,
        ...(image.inline ? { inline: true } : {}),
        xPt: image.xTwips / 20,
        topPt: (lineTop + image.topOffsetTwips) / 20,
        widthPt: image.widthTwips / 20,
        heightPt: image.heightTwips / 20,
        ...(image.alt ? { alt: image.alt } : {}),
        ...(image.crop ? { crop: image.crop } : {}),
        ...(image.rotation !== undefined ? { rotation: image.rotation } : {}),
        ...(image.legacyRotation ? { legacyRotation: true } : {}),
        ...(image.flipH ? { flipH: true } : {}),
        ...(image.flipV ? { flipV: true } : {}),
        ...(image.sourceWidthTwips !== undefined
          ? { sourceWidthPt: image.sourceWidthTwips / 20 }
          : {}),
        ...(image.sourceHeightTwips !== undefined
          ? { sourceHeightPt: image.sourceHeightTwips / 20 }
          : {}),
      })
    }
    for (const anchor of placed.anchors) {
      pendingAnchors.push({ page, anchor })
    }
    for (const anchor of placed.lineAnchors) {
      const x1 = geometry.marginLeft + anchor.xTwips
      const y1 = lineTop + anchor.yTwips
      const x2 = x1 + anchor.widthTwips
      const y2 = y1 + anchor.heightTwips
      const strokeTwips = Math.max(1, anchor.strokeWidthTwips)
      page.shapes.push({
        kind: 'line',
        x1Pt: x1 / 20,
        y1Pt: y1 / 20,
        x2Pt: x2 / 20,
        y2Pt: y2 / 20,
        color: anchor.color,
        widthPt: strokeTwips / 20,
      })
      const addArrow = (tipX: number, tipY: number, dx: number, dy: number): void => {
        const length = Math.sqrt(dx * dx + dy * dy)
        if (length <= 0) return
        const ux = dx / length
        const uy = dy / length
        const headLength = strokeTwips * 5
        const halfWidth = strokeTwips * 1.5
        const baseX = tipX - ux * headLength
        const baseY = tipY - uy * headLength
        const perpX = -uy * halfWidth
        const perpY = ux * halfWidth
        page.shapes.push({
          kind: 'polygon',
          points: [
            { xPt: tipX / 20, yPt: tipY / 20 },
            { xPt: (baseX + perpX) / 20, yPt: (baseY + perpY) / 20 },
            { xPt: (baseX - perpX) / 20, yPt: (baseY - perpY) / 20 },
          ],
          color: anchor.color,
        })
      }
      if (anchor.arrowEnd) addArrow(x2, y2, x2 - x1, y2 - y1)
      if (anchor.arrowStart) addArrow(x1, y1, x1 - x2, y1 - y2)
    }
  }

  const emitLineNumber = (
    page: Page,
    placed: LaidLine,
    lineTop: number,
    text: string,
    numbering: SectionLineNumbering,
  ): void => {
    const style = numbering.style
    const font = fonts.require(style.family, style.bold, style.italic)
    const widthTwips =
      font.widthTwips(text, textSizePt(style)) * characterScaleOf(style) +
      (style.letterSpacingPt ?? 0) * 20 * Array.from(text).length
    const rightTwips = geometry.marginLeft - numbering.distanceTwips
    const baseline = lineTop + placed.baselineOffset
    const out = makeFragment(
      text,
      (rightTwips - widthTwips) / 20,
      lineTop / 20,
      placed.lineHeight / 20,
      baseline / 20,
      widthTwips / 20,
      style,
      font,
    )
    page.fragments.push(out)
    fragmentCount += 1
    if (fragmentCount > LIMITS.fragments) overLimit('text fragment', LIMITS.fragments)
  }

  const emitParagraphShading = (
    page: Page,
    shading: ParagraphShading,
    topTwips: number,
    bottomTwips: number,
  ): void => {
    if (bottomTwips <= topTwips || shading.rightTwips <= shading.leftTwips) return
    page.shapes.push({
      kind: 'rect',
      xPt: shading.leftTwips / 20,
      yPt: topTwips / 20,
      widthPt: (shading.rightTwips - shading.leftTwips) / 20,
      heightPt: (bottomTwips - topTwips) / 20,
      color: shading.color,
    })
  }

  const emitBlockShading = (
    page: Page,
    entries: Array<{ line: LaidLine; top: number }>,
    baseTopTwips: number,
  ): void => {
    let active: ParagraphShading | undefined
    let top = 0
    let bottom = 0
    const flush = () => {
      if (active) emitParagraphShading(page, active, top, bottom)
      active = undefined
    }
    for (const entry of entries) {
      const shading = entry.line.shading
      if (!shading) {
        flush()
        continue
      }
      const lineTop = baseTopTwips + entry.top
      if (shading !== active) {
        flush()
        active = shading
        top = lineTop
      }
      bottom = lineTop + entry.line.textBottomTwips
    }
    flush()
  }

  const emitCell = (
    page: Page,
    laid: LaidCell,
    topTwips: number,
    heightTwips: number,
    topBorderTwips = laid.borderTopTwips,
  ): void => {
    const x = laid.xTwips
    const width = laid.widthTwips
    const shading = laid.cell.shading
    if (shading) {
      const rect: Shape = {
        kind: 'rect',
        xPt: x / 20,
        yPt: topTwips / 20,
        widthPt: width / 20,
        heightPt: heightTwips / 20,
        color: shading,
      }
      page.shapes.push(rect)
    }
    const bottom = topTwips + heightTwips
    const topCenter =
      topTwips +
      (laid.borders.top && laid.borders.top.style !== 'single'
        ? tableBorderWidthTwips(laid.borders.top) / 2
        : 0)
    const bottomCenter =
      bottom +
      (laid.borders.bottom && laid.borders.bottom.style !== 'single'
        ? tableBorderWidthTwips(laid.borders.bottom) / 2
        : 0)
    const edges: Array<{
      edge: BorderEdge | undefined
      x1: number
      y1: number
      x2: number
      y2: number
    }> = [
      { edge: laid.borders.top, x1: x, y1: topCenter, x2: x + width, y2: topCenter },
      { edge: laid.borders.bottom, x1: x, y1: bottomCenter, x2: x + width, y2: bottomCenter },
      { edge: laid.borders.left, x1: x, y1: topCenter, x2: x, y2: bottomCenter },
      { edge: laid.borders.right, x1: x + width, y1: topCenter, x2: x + width, y2: bottomCenter },
    ]
    for (const item of edges) {
      if (!item.edge) continue
      const widthPt = item.edge.widthEighths / 8
      if (widthPt <= 0) continue
      const edge = item.edge
      const horizontal = item.y1 === item.y2
      const push = (
        x1: number,
        y1: number,
        x2: number,
        y2: number,
        strokeWidth = widthPt,
        color = edge.color ?? '#000000',
      ) => {
        const line: Shape = {
          kind: 'line',
          x1Pt: x1 / 20,
          y1Pt: y1 / 20,
          x2Pt: x2 / 20,
          y2Pt: y2 / 20,
          color,
          widthPt: strokeWidth,
          ...(edge.style === 'dashed' || edge.style === 'dotted' ? { dash: edge.style } : {}),
        }
        page.shapes.push(line)
      }
      if (edge.style === 'emboss') {
        const baseWidthTwips = edge.widthEighths * 2.5
        const shift = baseWidthTwips * 0.75
        const [r, g, b] = borderRgb(edge.color ?? '#000000')
        const strokes = [
          {
            offset: -shift,
            width: widthPt / 2,
            color: borderHex(r + (255 - r) * 0.024, g + (255 - g) * 0.024, b + (255 - b) * 0.024),
          },
          { offset: 0, width: widthPt, color: borderHex(r * 0.67, g * 0.67, b * 0.67) },
          { offset: shift, width: widthPt / 2, color: borderHex(r * 0.335, g * 0.335, b * 0.335) },
        ]
        for (const stroke of strokes) {
          if (horizontal) {
            push(
              item.x1,
              item.y1 + stroke.offset,
              item.x2,
              item.y1 + stroke.offset,
              stroke.width,
              stroke.color,
            )
          } else {
            push(
              item.x1 + stroke.offset,
              item.y1,
              item.x1 + stroke.offset,
              item.y2,
              stroke.width,
              stroke.color,
            )
          }
        }
        continue
      }
      if (edge.style === 'double') {
        const shift = widthPt * 20
        if (horizontal) {
          const outerY = item.y1 > topCenter ? item.y1 + shift : item.y1 - shift
          const innerY = item.y1 > topCenter ? item.y1 - shift : item.y1 + shift
          push(item.x1 - shift, outerY, item.x2 + shift, outerY)
          push(item.x1 + shift, innerY, item.x2 - shift, innerY)
        } else {
          const outerX = item.x1 > x ? item.x1 + shift : item.x1 - shift
          const innerX = item.x1 > x ? item.x1 - shift : item.x1 + shift
          push(outerX, item.y1 - shift, outerX, item.y2 + shift)
          push(innerX, item.y1 + shift, innerX, item.y2 - shift)
        }
      } else {
        push(item.x1, item.y1, item.x2, item.y2)
      }
    }
    const block = laid.block
    const nestedTables = block.tables ?? []
    if (block.lines.length === 0 && nestedTables.length === 0) return
    const innerTop = topTwips + topBorderTwips + laid.cell.margins.top
    const innerBottom = topTwips + heightTwips - laid.cell.margins.bottom
    const extra = innerBottom - innerTop - block.exactHeight
    let offset = 0
    if (laid.cell.verticalAlign === 'center') offset = Math.max(0, Math.floor(extra / 2))
    else if (laid.cell.verticalAlign === 'bottom') offset = Math.max(0, Math.floor(extra))
    if (block.lines.length > 0) {
      emitBlockShading(page, block.lines, innerTop + offset)
      emitParagraphBorderBoxes(page, block.borderBoxes, innerTop + offset)
      for (const placed of block.lines) {
        emitLine(page, placed.line, innerTop + offset + placed.top)
      }
    }
    for (const nested of nestedTables) {
      let rowTop = innerTop + offset + nested.top
      for (let r = 0; r < nested.laid.rowHeights.length; r += 1) {
        const height = nested.laid.rowHeights[r]
        const rowTopBorder = Math.max(
          0,
          ...nested.laid.cellsByRow[r].map((cell) => cell.borderTopTwips),
        )
        for (const cell of nested.laid.cellsByRow[r]) {
          let cellHeight = 0
          for (
            let index = cell.rowStart;
            index <= Math.min(cell.rowEnd, nested.laid.rowHeights.length - 1);
            index += 1
          ) {
            cellHeight += nested.laid.rowHeights[index]
          }
          emitCell(page, cell, rowTop, cellHeight, rowTopBorder)
        }
        rowTop += height
      }
    }
  }

  const placeTable = (table: Table): void => {
    const laid = laidTable(table, fonts, geometry, defaultTabTwips)
    if (laid.rowHeights.length === 0) return
    if (pendingPage) startPage()
    if (table.floating) {
      const page = ensurePage()
      const floating = table.floating
      const top = y + floating.offsetTopTwips
      let cursor = top
      for (let rowIndex = 0; rowIndex < laid.rowHeights.length; rowIndex += 1) {
        const height = laid.rowHeights[rowIndex]
        const rowTopBorder = Math.max(
          0,
          ...laid.cellsByRow[rowIndex].map((cell) => cell.borderTopTwips),
        )
        for (const cell of laid.cellsByRow[rowIndex]) {
          let cellHeight = 0
          for (
            let index = cell.rowStart;
            index <= Math.min(cell.rowEnd, laid.rowHeights.length - 1);
            index += 1
          ) {
            cellHeight += laid.rowHeights[index]
          }
          emitCell(page, cell, cursor, cellHeight, rowTopBorder)
        }
        cursor += height
      }
      const bottom = cursor + laid.afterTwips
      const cells = laid.cellsByRow.flat()
      if (cells.length > 0) {
        const left = Math.min(...cells.map((cell) => cell.xTwips))
        const right = Math.max(...cells.map((cell) => cell.xTwips + cell.widthTwips))
        const blockLeft = left - floating.distanceLeftTwips
        const blockRight = right + floating.distanceRightTwips
        const bandTop = Math.max(0, top - floating.distanceTopTwips)
        const bandBottom = Math.min(geometry.heightTwips, bottom + floating.distanceBottomTwips)
        const textLeft = geometry.marginLeft
        const textRight = geometry.widthTwips - geometry.marginRight
        const hasLeftRoom = blockLeft > textLeft + 0.01
        const hasRightRoom = blockRight < textRight - 0.01
        if (!hasLeftRoom && !hasRightRoom) {
          let wrapBands = pageWrapBands.get(page)
          if (!wrapBands) {
            wrapBands = []
            pageWrapBands.set(page, wrapBands)
          }
          wrapBands.push({ topTwips: bandTop, bottomTwips: bandBottom })
          wrapBands.sort((a, b) => a.topTwips - b.topTwips)
        } else {
          let bands = pageSideBands.get(page)
          if (!bands) {
            bands = []
            pageSideBands.set(page, bands)
          }
          bands.push({
            topTwips: bandTop,
            bottomTwips: bandBottom,
            blockLeftTwips: blockLeft,
            blockRightTwips: blockRight,
            wrapText:
              hasLeftRoom && !hasRightRoom
                ? 'left'
                : !hasLeftRoom && hasRightRoom
                  ? 'right'
                  : 'largest',
          })
          bands.sort((a, b) => a.topTwips - b.topTwips)
        }
      }
      pageHasContent = true
      return
    }
    let emittedOnPage = false
    const rowHeightSum = (start: number, end: number): number => {
      let total = 0
      for (let index = start; index <= end; index += 1) total += laid.rowHeights[index]
      return total
    }
    const emitRow = (index: number, page: Page, top: number): void => {
      const height = laid.rowHeights[index]
      const rowTopBorder = Math.max(0, ...laid.cellsByRow[index].map((cell) => cell.borderTopTwips))
      for (const cell of laid.cellsByRow[index]) {
        const cellHeight = rowHeightSum(
          cell.rowStart,
          Math.min(cell.rowEnd, laid.rowHeights.length - 1),
        )
        emitCell(page, cell, top, cellHeight, rowTopBorder)
      }
      for (const continuation of splitMergeContinuations.get(index) ?? []) {
        emitCell(page, continuation, top, height, rowTopBorder)
      }
      y += height
      pageHasContent = true
      emittedOnPage = true
    }
    const emitRepeatedHeaders = (): void => {
      for (let header = 0; header < laid.headerCount; header += 1) {
        const page = ensurePage()
        emitRow(header, page, y)
      }
    }
    const splittableRow = (index: number): boolean => {
      const row = table.rows[index]
      if (
        row.canSplit !== true ||
        row.heightRule === 'exact' ||
        row.storedHeightTwips !== undefined
      ) {
        return false
      }
      const rowCells = laid.cellsByRow[index]
      if (rowCells.length === 0 || rowCells.length !== row.cells.length) return false
      return true
    }
    const splitMergeContinuations = new Map<number, LaidCell[]>()
    const addSplitMergeContinuations = (rowIndex: number): void => {
      for (const cell of laid.cellsByRow[rowIndex]) {
        if (cell.rowEnd <= rowIndex) continue
        for (let row = rowIndex + 1; row <= cell.rowEnd; row += 1) {
          const existing = splitMergeContinuations.get(row) ?? []
          if (
            existing.some(
              (continuation) =>
                Math.abs(continuation.xTwips - cell.xTwips) <= 1 &&
                Math.abs(continuation.widthTwips - cell.widthTwips) <= 1,
            )
          )
            continue
          const borders: CellBorders = {}
          if (cell.borders.left) borders.left = cell.borders.left
          if (cell.borders.right) borders.right = cell.borders.right
          if (row === cell.rowEnd && cell.borders.bottom) borders.bottom = cell.borders.bottom
          existing.push({
            ...cell,
            rowStart: row,
            rowEnd: row,
            borders,
            borderTopTwips: 0,
            block: { lines: [], exactHeight: 0, borderBoxes: [] },
          })
          splitMergeContinuations.set(row, existing)
        }
      }
    }
    const emitSplitSlice = (
      state: LaidSplitRow,
      counts: number[],
      page: Page,
      top: number,
    ): void => {
      let maxExtent = 0
      const sliceCells = state.cells.map((cell, index) => {
        const count = counts[index] ?? 0
        const block = cellSliceBlock(cell, count)
        if (count > 0) {
          const margins = cell.laid.cell.margins.top + cell.laid.cell.margins.bottom
          maxExtent = Math.max(maxExtent, block.exactHeight + margins)
        }
        return { ...cell.laid, block }
      })
      const height = Math.floor(maxExtent + state.topBorder)
      addSplitMergeContinuations(splitRowIndex)
      for (const cell of sliceCells) emitCell(page, cell, top, height, state.topBorder)
      for (let index = 0; index < state.cells.length; index += 1) {
        state.cells[index].start += counts[index] ?? 0
      }
      y += height
      pageHasContent = true
      emittedOnPage = true
    }
    let rowIndex = 0
    let splitState: LaidSplitRow | undefined
    let splitRowIndex = -1
    while (rowIndex < laid.rowHeights.length) {
      if (splittableRow(rowIndex) && splitRowIndex !== rowIndex) {
        splitState = makeSplitRow(laid, rowIndex)
        splitRowIndex = splitState ? rowIndex : -1
      }
      if (splitState) {
        const available = contentBottom - y
        const remainingHeight = splitRowRemainingHeight(splitState)
        if (remainingHeight <= available + 0.01) {
          const page = ensurePage()
          if (splitState.cells.every((cell) => cell.start === 0)) {
            emitRow(rowIndex, page, y)
          } else {
            const counts = splitState.cells.map((cell) => cell.laid.block.lines.length - cell.start)
            emitSplitSlice(splitState, counts, page, y)
          }
          splitState = undefined
          splitRowIndex = -1
          rowIndex += 1
          continue
        }
        const counts = splitSliceCounts(splitState, available)
        if (counts) {
          const page = ensurePage()
          emitSplitSlice(splitState, counts, page, y)
          if (splitState.cells.every((cell) => cell.start >= cell.laid.block.lines.length)) {
            splitState = undefined
            splitRowIndex = -1
            rowIndex += 1
          }
          continue
        }
        if (pageHasContent || emittedOnPage) {
          startPage()
          emittedOnPage = false
          if (laid.headerCount > 0 && rowIndex >= laid.headerCount) {
            emitRepeatedHeaders()
            if (!splitSliceCounts(splitState, contentBottom - y)) {
              refuse('This document contains a table row taller than the page.')
            }
          }
          continue
        }
        refuse('This document contains a table row taller than the page.')
      }
      const height = laid.rowHeights[rowIndex]
      if (height > contentHeight + 0.01)
        refuse('This document contains a table row taller than the page.')
      if (y + height > contentBottom + 0.01 && (pageHasContent || emittedOnPage)) {
        startPage()
        emittedOnPage = false
        if (laid.headerCount > 0 && rowIndex >= laid.headerCount) {
          emitRepeatedHeaders()
        }
        if (y + height > contentBottom + 0.01 && emittedOnPage) {
          refuse('This document contains a table row taller than the page.')
        }
        continue
      }
      const page = ensurePage()
      emitRow(rowIndex, page, y)
      rowIndex += 1
    }
    y += laid.afterTwips
  }

  const layoutBlock = (
    paragraphs: Paragraph[],
    fields: PageFields,
    pageGeometry: PageGeometry,
  ): {
    lines: Array<{ line: LaidLine; top: number }>
    height: number
    borderBoxes: ParagraphBorderBox[]
  } => {
    const box: TextBox = {
      left: pageGeometry.marginLeft,
      right: pageGeometry.widthTwips - pageGeometry.marginRight,
    }
    const lines: Array<{ line: LaidLine; top: number }> = []
    const borderBoxes: ParagraphBorderBox[] = []
    let cursor = 0
    for (let pIndex = 0; pIndex < paragraphs.length; pIndex += 1) {
      const paragraph = paragraphs[pIndex]
      const spacing = paragraphSpacingWith(
        paragraph,
        paragraphs[pIndex - 1],
        paragraphs[pIndex + 1],
      )
      cursor += spacing.before
      const built = buildParagraphLines(paragraph, fonts, box, fields, undefined, defaultTabTwips)
      const shading = paragraph.props.shading
        ? {
            color: paragraph.props.shading,
            leftTwips: box.left + paragraph.props.indentLeft,
            rightTwips: box.right - paragraph.props.indentRight,
          }
        : undefined
      if (shading) for (const line of built.lines) line.shading = shading
      const borders = paragraph.props.borders
      const topPadding = borders?.top ? paragraphEdgeFlowPadding(borders.top) : 0
      const bottomPadding = borders?.bottom ? paragraphEdgeFlowPadding(borders.bottom) : 0
      cursor += topPadding
      const firstLineTop = cursor
      let lastLineTop = cursor
      for (const line of built.lines) {
        lastLineTop = cursor
        lines.push({ line, top: cursor })
        cursor += line.lineHeight
      }
      if (borders && built.lines.length > 0) {
        const last = built.lines[built.lines.length - 1]
        borderBoxes.push({
          borders,
          leftBoundaryTwips: box.left + paragraph.props.indentLeft,
          rightBoundaryTwips: box.right - paragraph.props.indentRight,
          topBoundaryTwips: firstLineTop,
          bottomBoundaryTwips: lastLineTop + last.textBottomTwips,
        })
      }
      cursor += bottomPadding
      cursor += spacing.after
    }
    return { lines, height: cursor, borderBoxes }
  }

  for (let sectionIndex = 0; sectionIndex < document.sections.length; sectionIndex += 1) {
    if (sectionIndex > 0) {
      const previousBreak = document.sections[sectionIndex - 1].breakAfter ?? 'nextPage'
      if (previousBreak === 'evenPage' || previousBreak === 'oddPage') {
        const nextSection = document.sections[sectionIndex]
        const lastNumber = pages.length > 0 ? displayedPageNumberAt(pages.length - 1) : 0
        const nextNumber = nextSection.pageNumberStart ?? lastNumber + 1
        const parityMismatch =
          (previousBreak === 'evenPage' && nextNumber % 2 !== 0) ||
          (previousBreak === 'oddPage' && nextNumber % 2 === 0)
        if (parityMismatch) addPage()
      }
    }
    const section = document.sections[sectionIndex]
    geometry = section.page
    contentBottom = geometry.heightTwips - geometry.marginBottom
    contentHeight = geometry.heightTwips - geometry.marginTop - geometry.marginBottom
    currentSectionIndex = sectionIndex
    sectionNeedsFirstPage = true
    const previousLineNumbering = activeLineNumbering
    activeLineNumbering = section.lineNumbering
    let maxHeaderHeight = 0
    for (const header of Object.values(section.headers)) {
      if (header) {
        maxHeaderHeight = Math.max(
          maxHeaderHeight,
          layoutBlock(
            header.paragraphs,
            { page: 1, totalPages: 1, pageFormat: section.pageNumberFormat },
            geometry,
          ).height,
        )
      }
    }
    const headerBottom = maxHeaderHeight > 0 ? geometry.headerDistanceTwips + maxHeaderHeight : 0
    bodyTop = Math.max(geometry.marginTop, headerBottom)
    if (sectionIndex > 0) {
      const previousBreak = document.sections[sectionIndex - 1].breakAfter ?? 'nextPage'
      if (previousBreak !== 'continuous') startPage()
    } else y = bodyTop
    if (activeLineNumbering) {
      const continuesAcrossSection =
        activeLineNumbering.restart === 'continuous' && previousLineNumbering !== undefined
      if (!continuesAcrossSection) lineNumberCount = activeLineNumbering.start
    }
    type ActiveBorderGroup = {
      borders: ParagraphBorders
      leftBoundaryTwips: number
      rightBoundaryTwips: number
      page?: Page
      topBoundaryTwips?: number
      bottomBoundaryTwips?: number
    }
    let borderGroup: ActiveBorderGroup | undefined
    let keepGroupEnd = -1
    const borderOffsets = (edge: ParagraphBorderEdge): number[] => paragraphEdgeOffsets(edge)
    const borderFlowPadding = (edge: ParagraphBorderEdge) => paragraphEdgeFlowPadding(edge)
    const flushBorderGroup = (): void => {
      const group = borderGroup
      borderGroup = undefined
      if (
        !group?.page ||
        group.topBoundaryTwips === undefined ||
        group.bottomBoundaryTwips === undefined
      ) {
        return
      }
      const page = group.page
      const borders = group.borders
      const pushStroke = (
        x1: number,
        y1: number,
        x2: number,
        y2: number,
        stroke: ParagraphBorderStroke,
      ) => {
        page.shapes.push({
          kind: 'line',
          x1Pt: x1 / 20,
          y1Pt: y1 / 20,
          x2Pt: x2 / 20,
          y2Pt: y2 / 20,
          color: stroke.color,
          widthPt: stroke.widthPt,
          ...(stroke.dash ? { dash: stroke.dash } : {}),
        })
      }
      const lefts = borders.left ? borderOffsets(borders.left) : [0]
      const rights = borders.right ? borderOffsets(borders.right) : [0]
      if (borders.top) {
        for (const [index, stroke] of paragraphBorderStrokes(borders.top).entries()) {
          const y = group.topBoundaryTwips - stroke.offsetTwips
          const x1 = group.leftBoundaryTwips - (lefts[Math.min(index, lefts.length - 1)] ?? 0)
          const x2 = group.rightBoundaryTwips + (rights[Math.min(index, rights.length - 1)] ?? 0)
          pushStroke(x1, y, x2, y, stroke)
        }
      }
      if (borders.bottom) {
        for (const [index, stroke] of paragraphBorderStrokes(borders.bottom).entries()) {
          const y = group.bottomBoundaryTwips + stroke.offsetTwips
          const x1 = group.leftBoundaryTwips - (lefts[Math.min(index, lefts.length - 1)] ?? 0)
          const x2 = group.rightBoundaryTwips + (rights[Math.min(index, rights.length - 1)] ?? 0)
          pushStroke(x1, y, x2, y, stroke)
        }
      }
      if (borders.left) {
        const tops = borders.top ? borderOffsets(borders.top) : [0]
        const bottoms = borders.bottom ? borderOffsets(borders.bottom) : [0]
        for (const [index, stroke] of paragraphBorderStrokes(borders.left).entries()) {
          const x = group.leftBoundaryTwips - stroke.offsetTwips
          const top = group.topBoundaryTwips - (tops[Math.min(index, tops.length - 1)] ?? 0)
          const bottom =
            group.bottomBoundaryTwips + (bottoms[Math.min(index, bottoms.length - 1)] ?? 0)
          pushStroke(x, top, x, bottom, stroke)
        }
      }
      if (borders.right) {
        const tops = borders.top ? borderOffsets(borders.top) : [0]
        const bottoms = borders.bottom ? borderOffsets(borders.bottom) : [0]
        for (const [index, stroke] of paragraphBorderStrokes(borders.right).entries()) {
          const x = group.rightBoundaryTwips + stroke.offsetTwips
          const top = group.topBoundaryTwips - (tops[Math.min(index, tops.length - 1)] ?? 0)
          const bottom =
            group.bottomBoundaryTwips + (bottoms[Math.min(index, bottoms.length - 1)] ?? 0)
          pushStroke(x, top, x, bottom, stroke)
        }
      }
    }
    for (let blockIndex = 0; blockIndex < section.blocks.length; blockIndex += 1) {
      const block = section.blocks[blockIndex]
      if (block.kind === 'table') {
        flushBorderGroup()
        placeTable(block.table)
        continue
      }
      const paragraph = block.paragraph
      const props = paragraph.props
      const previousBlock = section.blocks[blockIndex - 1]
      const nextBlock = section.blocks[blockIndex + 1]
      const previous = previousBlock?.kind === 'paragraph' ? previousBlock.paragraph : undefined
      const next = nextBlock?.kind === 'paragraph' ? nextBlock.paragraph : undefined
      const bordersMatch = (candidate: Paragraph | undefined): candidate is Paragraph =>
        !!candidate &&
        sameParagraphBorders(props.borders, candidate.props.borders) &&
        candidate.props.indentLeft === props.indentLeft &&
        candidate.props.indentRight === props.indentRight
      const continuesPrevious = !!props.borders && bordersMatch(previous) && !props.pageBreakBefore
      const continuesNext = !!props.borders && bordersMatch(next) && !next?.props.pageBreakBefore
      const box: TextBox = {
        left: geometry.marginLeft,
        right: geometry.widthTwips - geometry.marginRight,
      }
      const spacing = paragraphSpacingWith(paragraph, previous, next)

      if (pendingPage) startPage()
      if (props.pageBreakBefore && currentPage && pageHasContent) startPage()
      if (props.keepNext && blockIndex > keepGroupEnd) {
        let endIndex = blockIndex
        let cursorIndex = blockIndex
        while (cursorIndex < section.blocks.length - 1) {
          const current = section.blocks[cursorIndex]
          if (current.kind !== 'paragraph' || !current.paragraph.props.keepNext) break
          const following = section.blocks[cursorIndex + 1]
          if (following.kind === 'paragraph') {
            endIndex = cursorIndex + 1
            cursorIndex += 1
            continue
          }
          if (following.kind === 'table') {
            endIndex = cursorIndex + 1
          }
          break
        }
        let nextSectionFirst: DocumentBlock | undefined
        let nextSectionGeometry: PageGeometry | undefined
        const lastGroupBlock = section.blocks[endIndex]
        if (
          endIndex === section.blocks.length - 1 &&
          lastGroupBlock?.kind === 'paragraph' &&
          lastGroupBlock.paragraph.props.keepNext &&
          section.breakAfter === 'continuous'
        ) {
          const nextSection = document.sections[sectionIndex + 1]
          if (nextSection && nextSection.blocks.length > 0) {
            nextSectionFirst = nextSection.blocks[0]
            nextSectionGeometry = nextSection.page
          }
        }
        keepGroupEnd = endIndex
        if (
          (endIndex > blockIndex || nextSectionFirst !== undefined) &&
          currentPage &&
          pageHasContent &&
          !props.pageBreakBefore
        ) {
          let testY = y
          let fits = true
          for (let groupIndex = blockIndex; groupIndex <= endIndex; groupIndex += 1) {
            const groupBlock = section.blocks[groupIndex]
            if (groupBlock.kind === 'table') {
              const laid = laidTable(groupBlock.table, fonts, geometry, defaultTabTwips)
              const firstRow = laid.rowHeights[0]
              if (firstRow === undefined) break
              testY += firstRow
              if (testY > contentBottom + 0.01) fits = false
              break
            }
            if (groupBlock.kind !== 'paragraph') {
              fits = false
              break
            }
            const groupParagraph = groupBlock.paragraph
            const groupProps = groupParagraph.props
            if (groupProps.pageBreakBefore) {
              fits = false
              break
            }
            const built = buildParagraphLines(
              groupParagraph,
              fonts,
              box,
              undefined,
              undefined,
              defaultTabTwips,
            )
            const groupPrevBlock = section.blocks[groupIndex - 1]
            const groupNextBlock = section.blocks[groupIndex + 1]
            const groupSpacing = paragraphSpacingWith(
              groupParagraph,
              groupPrevBlock?.kind === 'paragraph' ? groupPrevBlock.paragraph : undefined,
              groupNextBlock?.kind === 'paragraph' ? groupNextBlock.paragraph : undefined,
            )
            const topPadding = groupProps.borders?.top
              ? paragraphEdgeFlowPadding(groupProps.borders.top)
              : 0
            const bottomPadding = groupProps.borders?.bottom
              ? paragraphEdgeFlowPadding(groupProps.borders.bottom)
              : 0
            testY += groupSpacing.before + topPadding
            for (const line of built.lines) {
              if (line.forcedBreakBefore) {
                fits = false
                break
              }
              testY += line.lineHeight
              if (testY > contentBottom + 0.01) {
                fits = false
                break
              }
            }
            if (!fits) break
            testY += bottomPadding + groupSpacing.after
          }
          if (fits && nextSectionFirst && nextSectionGeometry) {
            if (nextSectionFirst.kind === 'table') {
              const laid = laidTable(
                nextSectionFirst.table,
                fonts,
                nextSectionGeometry,
                defaultTabTwips,
              )
              const firstRow = laid.rowHeights[0]
              if (firstRow !== undefined) testY += firstRow
            } else if (nextSectionFirst.kind === 'paragraph') {
              const nextParagraph = nextSectionFirst.paragraph
              if (nextParagraph.props.pageBreakBefore) {
                fits = false
              } else {
                testY += layoutBlock(
                  [nextParagraph],
                  { page: 1, totalPages: 1 },
                  nextSectionGeometry,
                ).height
              }
            }
          }
          if (!fits || testY > contentBottom + 0.01) startPage()
        }
      }
      if (!props.borders) flushBorderGroup()
      if (props.borders && !continuesPrevious) {
        flushBorderGroup()
        borderGroup = {
          borders: props.borders,
          leftBoundaryTwips: box.left + props.indentLeft,
          rightBoundaryTwips: box.right - props.indentRight,
        }
      }
      const topBorderPadding =
        props.borders?.top && !continuesPrevious ? borderFlowPadding(props.borders.top) : 0
      const bottomBorderPadding =
        props.borders?.bottom && !continuesNext ? borderFlowPadding(props.borders.bottom) : 0
      const betweenBorderPadding =
        props.borders?.between && continuesPrevious
          ? paragraphBetweenPadding(props.borders.between)
          : 0
      y += spacing.before
      y += topBorderPadding
      y += betweenBorderPadding
      const topBottomAnchors = paragraph.items.filter(
        (item): item is Extract<typeof item, { kind: 'anchoredImage' }> =>
          item.kind === 'anchoredImage' && item.wrap === 'topAndBottom',
      )
      const squareAnchors = paragraph.items.filter(
        (item): item is Extract<typeof item, { kind: 'anchoredImage' }> =>
          item.kind === 'anchoredImage' && item.wrap === 'square',
      )
      if (topBottomAnchors.length > 0 || squareAnchors.length > 0) {
        const page = ensurePage()
        if (topBottomAnchors.length > 0) {
          let bands = pageWrapBands.get(page)
          if (!bands) {
            bands = []
            pageWrapBands.set(page, bands)
          }
          for (const anchor of topBottomAnchors) {
            const bounds = anchorBounds(anchor, resolveAnchorPosition(anchor, geometry))
            const topTwips = Math.max(0, bounds.topTwips - anchor.distanceTopTwips)
            const bottomTwips = Math.min(
              geometry.heightTwips,
              bounds.topTwips + bounds.heightTwips + anchor.distanceBottomTwips,
            )
            if (bottomTwips > topTwips) bands.push({ topTwips, bottomTwips })
          }
          bands.sort((a, b) => a.topTwips - b.topTwips)
        }
        if (squareAnchors.length > 0) {
          let sideBands = pageSideBands.get(page)
          if (!sideBands) {
            sideBands = []
            pageSideBands.set(page, sideBands)
          }
          for (const anchor of squareAnchors) {
            const visibleBounds = anchorBounds(anchor, resolveAnchorPosition(anchor, geometry))
            const bounds =
              anchor.rotation !== undefined
                ? croppedAnchorBounds(anchor, visibleBounds)
                : visibleBounds
            const topTwips = Math.max(0, bounds.topTwips - anchor.distanceTopTwips)
            const bottomTwips = Math.min(
              geometry.heightTwips,
              bounds.topTwips + bounds.heightTwips + anchor.distanceBottomTwips,
            )
            if (bottomTwips <= topTwips) continue
            const blockLeftTwips = bounds.leftTwips - anchor.distanceLeftTwips
            const blockRightTwips = bounds.leftTwips + bounds.widthTwips + anchor.distanceRightTwips
            const textLeftTwips = geometry.marginLeft
            const textRightTwips = geometry.widthTwips - geometry.marginRight
            const wrapText = anchor.wrapText
            const noSideRoom =
              (wrapText === 'left' && blockLeftTwips <= textLeftTwips + 0.01) ||
              (wrapText === 'right' && blockRightTwips >= textRightTwips - 0.01) ||
              (wrapText === 'largest' &&
                blockLeftTwips <= textLeftTwips + 0.01 &&
                blockRightTwips >= textRightTwips - 0.01)
            if (noSideRoom) {
              let bands = pageWrapBands.get(page)
              if (!bands) {
                bands = []
                pageWrapBands.set(page, bands)
              }
              bands.push({ topTwips, bottomTwips })
              bands.sort((a, b) => a.topTwips - b.topTwips)
              continue
            }
            sideBands.push({
              topTwips,
              bottomTwips,
              blockLeftTwips,
              blockRightTwips,
              ...(wrapText ? { wrapText } : {}),
              ...(anchor.wrapContour
                ? {
                    contour: anchor.wrapContour,
                    pictureLeftTwips: bounds.leftTwips,
                    pictureWidthTwips: bounds.widthTwips,
                    pictureTopTwips: bounds.topTwips,
                    pictureHeightTwips: bounds.heightTwips,
                    distanceLeftTwips: anchor.distanceLeftTwips,
                    distanceRightTwips: anchor.distanceRightTwips,
                  }
                : {}),
            })
          }
          sideBands.sort((a, b) => a.topTwips - b.topTwips)
        }
      }

      const paragraphTop = y
      const sideBands = currentPage ? (pageSideBands.get(currentPage) ?? []) : []
      const slotsCallback: LineSlotsCallback | undefined =
        sideBands.length > 0
          ? (relativeTop, contentHeightTwips, normalStartTwips, normalRightTwips) => {
              const lineTop = paragraphTop + relativeTop
              if (lineTop >= contentBottom - 0.01) return undefined
              const lineBottom = lineTop + contentHeightTwips
              const blocked: Array<[number, number]> = []
              for (const band of sideBands) {
                if (lineTop < band.bottomTwips && lineBottom > band.topTwips) {
                  let spanLeft = band.blockLeftTwips
                  let spanRight = band.blockRightTwips
                  if (
                    band.contour &&
                    band.pictureLeftTwips !== undefined &&
                    band.pictureWidthTwips !== undefined &&
                    band.pictureTopTwips !== undefined &&
                    band.pictureHeightTwips !== undefined
                  ) {
                    const span = contourHorizontalSpan(
                      band.contour,
                      lineTop,
                      lineBottom,
                      band.pictureTopTwips,
                      band.pictureHeightTwips,
                    )
                    if (span) {
                      spanLeft =
                        band.pictureLeftTwips +
                        span.left * band.pictureWidthTwips -
                        (band.distanceLeftTwips ?? 0)
                      spanRight =
                        band.pictureLeftTwips +
                        span.right * band.pictureWidthTwips +
                        (band.distanceRightTwips ?? 0)
                    }
                  }
                  const left = Math.max(normalStartTwips, spanLeft)
                  const right = Math.min(normalRightTwips, spanRight)
                  if (right <= left + 0.01) continue
                  if (band.wrapText === 'left') {
                    blocked.push([left, normalRightTwips])
                  } else if (band.wrapText === 'right') {
                    blocked.push([normalStartTwips, right])
                  } else if (band.wrapText === 'largest') {
                    const leftSpace = left - normalStartTwips
                    const rightSpace = normalRightTwips - right
                    if (leftSpace >= rightSpace) blocked.push([left, normalRightTwips])
                    else blocked.push([normalStartTwips, right])
                  } else {
                    blocked.push([left, right])
                  }
                }
              }
              if (blocked.length === 0) return undefined
              blocked.sort((a, b) => a[0] - b[0])
              const result: LineSlot[] = []
              let cursor = normalStartTwips
              for (const [left, right] of blocked) {
                if (left > cursor + 0.01) {
                  result.push({
                    leftTwips: cursor,
                    rightTwips: Math.min(left, normalRightTwips),
                  })
                }
                cursor = Math.max(cursor, right)
                if (cursor >= normalRightTwips - 0.01) break
              }
              if (cursor < normalRightTwips - 0.01) {
                result.push({ leftTwips: cursor, rightTwips: normalRightTwips })
              }
              return result
            }
          : undefined
      const { lines, trailingPageBreak } = buildParagraphLines(
        paragraph,
        fonts,
        box,
        undefined,
        slotsCallback,
        defaultTabTwips,
      )
      if (props.shading) {
        const shading: ParagraphShading = {
          color: props.shading,
          leftTwips: box.left + props.indentLeft,
          rightTwips: box.right - props.indentRight,
        }
        for (const line of lines) line.shading = shading
      }

      let index = 0
      while (index < lines.length) {
        const line = lines[index]
        if (line.forcedBreakBefore) {
          if (currentPage && pageHasContent) startPage()
          else pendingPage = false
        }
        if (!currentPage) ensurePage()
        const page = ensurePage()
        const pageBands = pageWrapBands.get(page) ?? []
        const remaining = lines.length - index
        let fit = 0
        let testY = y
        while (fit < remaining) {
          const next = lines[index + fit]
          if (next.forcedBreakBefore && fit > 0) break
          const candidateTop = skipWrapBands(testY, next, pageBands)
          const trialY = candidateTop + next.lineHeight
          if ((pageHasContent || fit > 0) && trialY > contentBottom + 0.01) break
          testY = trialY
          fit += 1
        }
        if (fit === 0) {
          if (pageHasContent) {
            startPage()
            continue
          }
          fit = 1
        }
        if (
          fit < remaining &&
          props.keepLines &&
          pageHasContent &&
          !lines[index + fit]?.forcedBreakBefore
        ) {
          startPage()
          continue
        }
        if (fit < remaining && props.widowControl !== false) {
          const afterSplit = remaining - fit
          if (fit < 2 || afterSplit < 2) {
            if (pageHasContent) {
              startPage()
              continue
            }
            // At the top of an empty page, place at least one line so progress is made.
            fit = Math.max(1, Math.min(fit, remaining - 1))
          }
        }
        let lineY = y
        let activeShading: ParagraphShading | undefined
        let shadingTop = 0
        let shadingBottom = 0
        for (let n = 0; n < fit; n += 1) {
          const placed = lines[index + n]
          lineY = skipWrapBands(lineY, placed, pageBands)
          const placedTop = lineY
          if (placed.shading) {
            if (placed.shading !== activeShading) {
              if (activeShading) {
                emitParagraphShading(page, activeShading, shadingTop, shadingBottom)
              }
              activeShading = placed.shading
              shadingTop = placedTop
            }
            shadingBottom = placedTop + placed.textBottomTwips
          } else if (activeShading) {
            emitParagraphShading(page, activeShading, shadingTop, shadingBottom)
            activeShading = undefined
          }
          if (borderGroup && props.borders) {
            if (!borderGroup.page) {
              borderGroup.page = page
              borderGroup.topBoundaryTwips = placedTop
            } else if (borderGroup.page !== page) {
              const old = borderGroup
              flushBorderGroup()
              borderGroup = {
                borders: old.borders,
                leftBoundaryTwips: old.leftBoundaryTwips,
                rightBoundaryTwips: old.rightBoundaryTwips,
                page,
                topBoundaryTwips: placedTop,
              }
            }
            borderGroup.bottomBoundaryTwips = placedTop + placed.textBottomTwips
          }
          if (index === 0 && n === 0 && continuesPrevious && props.borders?.between) {
            const betweenEdge = props.borders.between
            const lefts = props.borders.left ? borderOffsets(props.borders.left) : [0]
            const rights = props.borders.right ? borderOffsets(props.borders.right) : [0]
            for (const [lineIndex, offset] of borderOffsets(betweenEdge).entries()) {
              const lineY = placedTop - offset
              const x1 =
                (borderGroup?.leftBoundaryTwips ?? box.left + props.indentLeft) -
                (lefts[Math.min(lineIndex, lefts.length - 1)] ?? 0)
              const x2 =
                (borderGroup?.rightBoundaryTwips ?? box.right - props.indentRight) +
                (rights[Math.min(lineIndex, rights.length - 1)] ?? 0)
              page.shapes.push({
                kind: 'line',
                x1Pt: x1 / 20,
                y1Pt: lineY / 20,
                x2Pt: x2 / 20,
                y2Pt: lineY / 20,
                color: betweenEdge.color ?? '#000000',
                widthPt: betweenEdge.widthEighths / 8,
                ...(betweenEdge.style === 'dashed' || betweenEdge.style === 'dotted'
                  ? { dash: betweenEdge.style }
                  : {}),
              })
            }
          }
          emitLine(page, placed, placedTop)
          if (activeLineNumbering && !props.suppressLineNumbers) {
            lineNumberCount += 1
            if (lineNumberCount % activeLineNumbering.countBy === 0) {
              emitLineNumber(page, placed, placedTop, String(lineNumberCount), activeLineNumbering)
            }
          }
          lineY += placed.lineHeight
          pageHasContent = true
        }
        if (activeShading) {
          emitParagraphShading(page, activeShading, shadingTop, shadingBottom)
        }
        y = lineY
        index += fit
        if (index < lines.length) startPage()
      }
      if (props.borders && !continuesNext) flushBorderGroup()
      if (trailingPageBreak) pendingPage = true
      if (currentPage) y += bottomBorderPadding
      if (currentPage) y += spacing.after
    }
    flushBorderGroup()
  }
  if (pages.length === 0) addPage()

  const pageIndexByPage = new Map<Page, number>()
  for (let index = 0; index < pages.length; index += 1) pageIndexByPage.set(pages[index], index)
  const flushPendingAnchors = (): void => {
    for (const pending of pendingAnchors) {
      const pageIndex = pageIndexByPage.get(pending.page)
      if (pageIndex === undefined) continue
      const section = document.sections[pageSections[pageIndex]]
      const anchor = pending.anchor
      const position = resolveAnchorPosition(anchor, section.page)
      const bounds = anchorBounds(anchor, position)
      if (anchor.rotation !== undefined && !anchor.crop) {
        pending.page.images.push({
          assetId: anchor.assetId,
          xPt: bounds.leftTwips / 20,
          topPt: bounds.topTwips / 20,
          widthPt: bounds.widthTwips / 20,
          heightPt: bounds.heightTwips / 20,
          ...(anchor.alt ? { alt: anchor.alt } : {}),
          rotation: anchor.rotation,
          ...(anchor.legacyRotation ? { legacyRotation: true } : {}),
          ...(anchor.flipH ? { flipH: true } : {}),
          ...(anchor.flipV ? { flipV: true } : {}),
          sourceWidthPt: anchor.widthTwips / 20,
          sourceHeightPt: anchor.heightTwips / 20,
          ...(anchor.behindDoc ? {} : { front: true }),
        })
        continue
      }
      const crop = anchor.crop
      if (crop) {
        const cropWidth = 1 - crop.left - crop.right
        const cropHeight = 1 - crop.top - crop.bottom
        const fullWidthTwips =
          cropWidth > 0 ? Math.round(bounds.widthTwips / cropWidth) : bounds.widthTwips
        const fullHeightTwips =
          cropHeight > 0 ? Math.round(bounds.heightTwips / cropHeight) : bounds.heightTwips
        const cropLeftTwips = Math.round(fullWidthTwips * crop.left)
        const cropTopTwips = Math.round(fullHeightTwips * crop.top)
        pending.page.images.push({
          assetId: anchor.assetId,
          xPt: (bounds.leftTwips - cropLeftTwips) / 20,
          topPt: (bounds.topTwips - cropTopTwips) / 20,
          widthPt: fullWidthTwips / 20,
          heightPt: fullHeightTwips / 20,
          ...(anchor.alt ? { alt: anchor.alt } : {}),
          crop,
          ...(anchor.rotation !== undefined
            ? {
                rotation: anchor.rotation,
                ...(anchor.legacyRotation ? { legacyRotation: true } : {}),
                sourceWidthPt: anchor.widthTwips / 20,
                sourceHeightPt: anchor.heightTwips / 20,
              }
            : {}),
          ...(anchor.flipH ? { flipH: true } : {}),
          ...(anchor.flipV ? { flipV: true } : {}),
          ...(anchor.behindDoc ? {} : { front: true }),
        })
        continue
      }
      pending.page.images.push({
        assetId: anchor.assetId,
        xPt: position.xTwips / 20,
        topPt: position.yTwips / 20,
        widthPt: anchor.widthTwips / 20,
        heightPt: anchor.heightTwips / 20,
        ...(anchor.alt ? { alt: anchor.alt } : {}),
        ...(anchor.flipH ? { flipH: true } : {}),
        ...(anchor.flipV ? { flipV: true } : {}),
        ...(anchor.behindDoc ? {} : { front: true }),
      })
    }
    pendingAnchors.length = 0
  }
  flushPendingAnchors()

  const lastPageForSection = new Map<number, number>()
  for (let index = 0; index < pages.length; index += 1) {
    lastPageForSection.set(pageSections[index], index)
  }
  const hasPageStories = document.sections.some(
    (section) =>
      Object.keys(section.headers).length > 0 ||
      Object.keys(section.footers).length > 0 ||
      (section.footnotes?.length ?? 0) > 0,
  )
  if (hasPageStories) {
    const totalPages = pages.length
    let previousPageNumber = 0
    for (let index = 0; index < pages.length; index += 1) {
      const page = pages[index]
      const sectionIndex = pageSections[index]
      const section = document.sections[sectionIndex]
      const pageGeometry = section.page
      const pageNumber =
        pageFirstInSection[index] && section.pageNumberStart !== undefined
          ? section.pageNumberStart
          : previousPageNumber + 1
      previousPageNumber = pageNumber
      const fields: PageFields = {
        page: pageNumber,
        totalPages,
        pageFormat: section.pageNumberFormat,
      }
      const variant =
        pageFirstInSection[index] && section.differentFirstPage
          ? 'first'
          : document.evenAndOddHeaders && pageNumber % 2 === 0
            ? 'even'
            : 'default'
      const header = section.headers[variant]
      if (header) {
        const block = layoutBlock(header.paragraphs, fields, pageGeometry)
        emitBlockShading(page, block.lines, pageGeometry.headerDistanceTwips)
        emitParagraphBorderBoxes(page, block.borderBoxes, pageGeometry.headerDistanceTwips)
        for (const placed of block.lines) {
          emitLine(page, placed.line, pageGeometry.headerDistanceTwips + placed.top)
        }
      }
      const footer = section.footers[variant]
      if (footer) {
        const block = layoutBlock(footer.paragraphs, fields, pageGeometry)
        const blockTop = pageGeometry.heightTwips - pageGeometry.footerDistanceTwips - block.height
        emitBlockShading(page, block.lines, blockTop)
        emitParagraphBorderBoxes(page, block.borderBoxes, blockTop)
        for (const placed of block.lines) {
          emitLine(page, placed.line, blockTop + placed.top)
        }
      }
      // shortcut: legacy footnotes draw on the last page of their section, place them on the reference page when multi-page legacy footnote fixtures exist
      if (section.footnotes?.length && lastPageForSection.get(sectionIndex) === index) {
        const block = layoutBlock(section.footnotes, fields, pageGeometry)
        const last = block.lines[block.lines.length - 1]
        if (last) {
          const blockTop =
            pageGeometry.heightTwips -
            pageGeometry.marginBottom -
            LEGACY_FOOTNOTE_BOTTOM_GAP_TWIPS -
            (last.top + last.line.baselineOffset)
          emitBlockShading(page, block.lines, blockTop)
          emitParagraphBorderBoxes(page, block.borderBoxes, blockTop)
          for (const placed of block.lines) {
            emitLine(page, placed.line, blockTop + placed.top)
          }
        }
      }
    }
  }
  flushPendingAnchors()
  for (let index = 0; index < pages.length; index += 1) {
    const page = pages[index]
    const section = document.sections[pageSections[index]]
    const borders = section.pageBorders
    if (!borders) continue
    const geometry = section.page
    const widthPt = page.widthPt
    const heightPt = page.heightPt
    const pushFrame = (
      side: 'top' | 'bottom' | 'left' | 'right',
      stroke: ParagraphBorderStroke,
      inset: number,
    ) => {
      if (stroke.widthPt <= 0) return
      let x1: number
      let y1: number
      let x2: number
      let y2: number
      if (borders.offsetFrom === 'page') {
        if (side === 'top' || side === 'bottom') {
          const y = side === 'top' ? inset : heightPt - inset
          x1 = inset
          x2 = widthPt - inset
          y1 = y
          y2 = y
        } else {
          const x = side === 'left' ? inset : widthPt - inset
          x1 = x
          x2 = x
          y1 = inset
          y2 = heightPt - inset
        }
      } else if (side === 'top' || side === 'bottom') {
        const y =
          side === 'top'
            ? geometry.marginTop / 20 - inset
            : heightPt - geometry.marginBottom / 20 + inset
        x1 = geometry.marginLeft / 20 - inset
        x2 = widthPt - geometry.marginRight / 20 + inset
        y1 = y
        y2 = y
      } else {
        const x =
          side === 'left'
            ? geometry.marginLeft / 20 - inset
            : widthPt - geometry.marginRight / 20 + inset
        x1 = x
        x2 = x
        y1 = geometry.marginTop / 20 - inset
        y2 = heightPt - geometry.marginBottom / 20 + inset
      }
      page.shapes.push({
        kind: 'line',
        x1Pt: x1,
        y1Pt: y1,
        x2Pt: x2,
        y2Pt: y2,
        color: stroke.color,
        widthPt: stroke.widthPt,
        ...(stroke.dash ? { dash: stroke.dash } : {}),
      })
    }
    for (const side of ['top', 'bottom', 'left', 'right'] as const) {
      const edge = borders[side]
      if (!edge) continue
      for (const stroke of paragraphBorderStrokes(edge)) {
        pushFrame(side, stroke, stroke.offsetTwips / 20)
      }
    }
  }
  return pages
}
