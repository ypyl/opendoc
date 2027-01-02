import type { NumberFormat } from './numberFormat'

export type Align = 'left' | 'center' | 'right' | 'justify' | 'distribute'
export type LineRule = 'auto' | 'exact' | 'atLeast'
export type TabKind = 'left' | 'center' | 'right' | 'decimal' | 'bar'
export type TabLeader = 'dot' | 'hyphen' | 'underscore' | 'heavy' | 'middleDot'
export type UnderlineStyle = 'double' | 'dotted' | 'dashed' | 'wavy'
export type RunVerticalAlign = 'superscript' | 'subscript'

export type RunStyle = {
  family: string
  sizePt: number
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
  caps?: boolean
  /** Stored run language tag used for language-specific uppercase casing. */
  language?: string
  letterSpacingPt?: number
  /** Horizontal glyph scale multiplier, for example 2 for 200%. */
  characterScale?: number
  /** Positive fitText target width in twips; glyphs scale uniformly to occupy it. */
  fitTextTwips?: number
  smallCaps?: boolean
  verticalAlign?: RunVerticalAlign
  /** Signed baseline offset in points, positive raised and negative lowered. */
  positionPt?: number
  hidden?: boolean
}

export type ImageMediaType =
  | 'image/png'
  | 'image/jpeg'
  | 'image/gif'
  | 'image/bmp'
  | 'image/webp'
  | 'image/svg+xml'
  | 'image/x-icon'
  | 'image/avif'

export type ImageCrop = {
  left: number
  right: number
  top: number
  bottom: number
}

export type ImageAsset = {
  id: string
  mediaType: ImageMediaType
  bytes: Uint8Array
}

export type HorizontalAnchorPosition = {
  relativeFrom: 'page' | 'margin' | 'column'
  offsetTwips?: number
  align?: 'left' | 'center' | 'right'
}

export type VerticalAnchorPosition = {
  relativeFrom: 'page' | 'margin'
  offsetTwips?: number
  align?: 'top' | 'center' | 'bottom'
}

export type AnchorPosition = {
  horizontal: HorizontalAnchorPosition
  vertical: VerticalAnchorPosition
}

export type TabStop = { kind: TabKind; posTwips: number; leader?: TabLeader }

export type ParagraphProperties = {
  align: Align
  spacingBefore: number
  spacingAfter: number
  line: number
  lineRule: LineRule
  indentLeft: number
  indentRight: number
  /** Signed: positive is a first-line indent, negative is a hanging indent. */
  firstLine: number
  tabs: TabStop[]
  pageBreakBefore: boolean
  keepNext: boolean
  keepLines: boolean
  widowControl?: boolean
  suppressLineNumbers?: boolean
  paragraphStyleId?: string
  contextualSpacing: boolean
  numberingMarker?: { text: string; justify: 'center' | 'right'; style: RunStyle }
  shading?: string
  borders?: ParagraphBorders
}

export type InlineItem =
  | { kind: 'text'; text: string; style: RunStyle }
  | { kind: 'tab'; style: RunStyle }
  | { kind: 'break'; style: RunStyle }
  | { kind: 'pageBreak'; style: RunStyle }
  | { kind: 'pageField'; field: 'page' | 'totalPages'; style: RunStyle }
  | {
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
  | {
      kind: 'anchoredLine'
      xTwips: number
      yTwips: number
      widthTwips: number
      heightTwips: number
      color: string
      strokeWidthTwips: number
      arrowStart?: boolean
      arrowEnd?: boolean
      style: RunStyle
    }
  | {
      kind: 'anchoredImage'
      assetId: string
      widthTwips: number
      heightTwips: number
      alt?: string
      crop?: ImageCrop
      rotation?: number
      legacyRotation?: boolean
      flipH?: boolean
      flipV?: boolean
      style: RunStyle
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

export type Paragraph = {
  props: ParagraphProperties
  /** Resolved style of the paragraph mark, used for empty paragraphs and line metrics. */
  style: RunStyle
  items: InlineItem[]
}

export type PageGeometry = {
  widthTwips: number
  heightTwips: number
  marginTop: number
  marginRight: number
  marginBottom: number
  marginLeft: number
  headerDistanceTwips: number
  footerDistanceTwips: number
}

export type HeaderFooter = {
  paragraphs: Paragraph[]
}

export type HeaderFooterVariant = 'default' | 'first' | 'even'

export type HeaderFooterSet = Partial<Record<HeaderFooterVariant, HeaderFooter>>

export type BorderEdge = {
  style: string
  /** Border width in eighths of a point, as Word stores it. */
  widthEighths: number
  color?: string
}

export type ParagraphBorderStyle = 'single' | 'wave' | 'dashed' | 'dotted' | 'double' | 'emboss'

export type ParagraphBorderEdge = {
  style: ParagraphBorderStyle
  widthEighths: number
  color?: string
  spacePt: number
}

export type ParagraphBorders = {
  top?: ParagraphBorderEdge
  left?: ParagraphBorderEdge
  bottom?: ParagraphBorderEdge
  right?: ParagraphBorderEdge
  between?: ParagraphBorderEdge
}

export type PageBorders = {
  offsetFrom: 'page' | 'text'
  top?: ParagraphBorderEdge
  left?: ParagraphBorderEdge
  bottom?: ParagraphBorderEdge
  right?: ParagraphBorderEdge
}

export type CellBorders = {
  top?: BorderEdge
  left?: BorderEdge
  bottom?: BorderEdge
  right?: BorderEdge
}

export type CellMargins = {
  top: number
  right: number
  bottom: number
  left: number
}

export type VerticalAlign = 'top' | 'center' | 'bottom'

export type TableCell = {
  colStart: number
  colSpan: number
  vMerge: 'none' | 'restart' | 'continue'
  widthTwips: number
  margins: CellMargins
  borders: CellBorders
  shading?: string
  verticalAlign: VerticalAlign
  paragraphs: Paragraph[]
  /** Ordered cell content including nested tables, present when the cell contains one. */
  blocks?: DocumentBlock[]
}

export type TableRow = {
  cells: TableCell[]
  /** Stored per-row column widths when a legacy row differs from the table grid. */
  gridTwips?: number[]
  storedHeightTwips?: number
  heightRule?: 'atLeast' | 'exact'
  canSplit?: boolean
  isHeader: boolean
}

export type TableFloating = {
  offsetLeftTwips: number
  offsetTopTwips: number
  distanceLeftTwips: number
  distanceRightTwips: number
  distanceTopTwips: number
  distanceBottomTwips: number
  horizontalAlign?: 'left' | 'center' | 'right'
}

export type Table = {
  gridTwips: number[]
  autoFit?: boolean
  rows: TableRow[]
  /** Table-level cell margins, already inherited by each cell. */
  margins: CellMargins
  alignment?: 'left' | 'center' | 'right'
  indentTwips?: number
  shading?: string
  floating?: TableFloating
}

export type DocumentBlock =
  | { kind: 'paragraph'; paragraph: Paragraph }
  | { kind: 'table'; table: Table }

export type SectionBreak = 'nextPage' | 'continuous' | 'evenPage' | 'oddPage'

export type SectionLineNumbering = {
  start: number
  countBy: number
  distanceTwips: number
  restart: 'newPage' | 'newSection' | 'continuous'
  style: RunStyle
}

export type Section = {
  page: PageGeometry
  blocks: DocumentBlock[]
  headers: HeaderFooterSet
  footers: HeaderFooterSet
  differentFirstPage: boolean
  pageBorders?: PageBorders
  pageNumberFormat?: NumberFormat
  pageNumberStart?: number
  lineNumbering?: SectionLineNumbering
  footnotes?: Paragraph[]
  breakAfter?: SectionBreak
}

export type DocumentModel = {
  sections: Section[]
  evenAndOddHeaders: boolean
  defaultTabStopTwips?: number
  assets: ImageAsset[]
}

export type NoticeKind =
  | 'table'
  | 'drawing'
  | 'numbering'
  | 'headersFooters'
  | 'fields'
  | 'columns'
  | 'notes'
  | 'comments'
  | 'trackedChanges'
  | 'other'

export type NoticeCount = { kind: NoticeKind; count: number }

export type Notice = NoticeCount & { text: string }
