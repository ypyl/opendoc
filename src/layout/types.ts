import type { ImageCrop, RunVerticalAlign, UnderlineStyle } from '../docx/model'

export type Fragment = {
  text: string
  /** Left edge in points from the page's left edge. */
  xPt: number
  /** Top edge of the line box in points from the page's top. */
  topPt: number
  /** Height of the line box in points. */
  lineHeightPt: number
  /** Natural single-spaced line height for the fragment font and size in points. */
  normalLineHeightPt: number
  /** Font ascent above the baseline for the fragment font and size in points. */
  fontAscentPt: number
  /** Baseline in points from the page's top. */
  baselinePt: number
  /** Advance width in points, including justification word spacing. */
  widthPt: number
  fontFamily: string
  fontSizePt: number
  bold: boolean
  italic: boolean
  underline: boolean
  underlineStyle?: UnderlineStyle
  underlineThickness?: 'heavy'
  underlineWords?: boolean
  underlineColor?: string
  strike: boolean
  strikeStyle?: 'double'
  color?: string
  highlight?: string
  letterSpacingPt?: number
  /** Horizontal glyph scale multiplier, for example 2 for 200%. */
  characterScale?: number
  /** Extra width per space in points, set on a justified fragment that has spaces. */
  wordSpacingPt?: number
  smallCaps?: boolean
  verticalAlign?: RunVerticalAlign
  /** Reference baseline shift in points, negative for superscript and positive for subscript. */
  baselineShiftPt?: number
  /** Top offset in points applied when drawing a smaller script run at that baseline. */
  verticalOffsetPt?: number
}

export type RectShape = {
  kind: 'rect'
  /** Left edge in points from the page's left edge. */
  xPt: number
  /** Top edge in points from the page's top. */
  yPt: number
  widthPt: number
  heightPt: number
  color: string
}

export type LineShape = {
  kind: 'line'
  x1Pt: number
  y1Pt: number
  x2Pt: number
  y2Pt: number
  color: string
  widthPt: number
  dash?: 'dashed' | 'dotted'
}

export type PolygonShape = {
  kind: 'polygon'
  points: Array<{ xPt: number; yPt: number }>
  color: string
}

export type Shape = RectShape | LineShape | PolygonShape

export type ImagePlacement = {
  assetId: string
  /** True for a picture that sits in a text line. */
  inline?: boolean
  /** Left edge in points from the page's left edge. */
  xPt: number
  /** Top edge in points from the page's top. */
  topPt: number
  widthPt: number
  heightPt: number
  alt?: string
  crop?: ImageCrop
  rotation?: number
  legacyRotation?: boolean
  flipH?: boolean
  flipV?: boolean
  sourceWidthPt?: number
  sourceHeightPt?: number
  /** True for an anchored image drawn in front of the text layer. */
  front?: boolean
}

export type Page = {
  widthPt: number
  heightPt: number
  shapes: Shape[]
  images: ImagePlacement[]
  fragments: Fragment[]
}
