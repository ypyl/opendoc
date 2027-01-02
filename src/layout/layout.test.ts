// @vitest-environment node
import { beforeAll, describe, expect, it } from 'vite-plus/test'
import { layoutDocument, type LayoutResult } from '../engine/run'
import {
  DEFAULT_STYLES,
  anchoredPictureXml,
  buildDocx,
  complexField,
  drawingTextBoxXml,
  contentControlFallbackEntries,
  emptyContentControl,
  headerFooterXml,
  inlinePictureXml,
  listNumberingXml,
  listParagraph,
  pngStub,
  simpleField,
  tableCell,
  tableRow,
  tableXml,
  textParagraph,
  textRun,
  vmlTextBoxXml,
} from '../test/docx-builder'
import type { Fragment, LineShape, PolygonShape, RectShape } from './types'
import { legacyAnchoredLineDocument, legacyWordArtDocument } from '../test/legacy-drawing-fixture'
import {
  compareImages,
  comparePages,
  loadFixture,
  loadFonts,
  loadReference,
  pageLines,
  replaceLegacyFieldToken,
  type Reference,
  type ReferenceLine,
} from '../test/reference'

const TEST_PNG_SIGNATURE = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
const TEST_JPEG_SIGNATURE = new Uint8Array([0xff, 0xd8, 0xff])
const GIF_IMAGE = new Uint8Array([
  0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 0x01, 0x00, 0x01, 0x00, 0x80, 0x00, 0x00, 0x00, 0x00, 0x00,
  0xff, 0xff, 0xff, 0x21, 0xf9, 0x04, 0x01, 0x00, 0x00, 0x00, 0x00, 0x2c, 0x00, 0x00, 0x00, 0x00,
  0x01, 0x00, 0x01, 0x00, 0x00, 0x02, 0x01, 0x44, 0x00, 0x3b,
])
const BMP_IMAGE = new Uint8Array([
  0x42, 0x4d, 0x3a, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x36, 0x00, 0x00, 0x00, 0x28, 0x00,
  0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x00, 0x18, 0x00, 0x00, 0x00,
  0x00, 0x00, 0x04, 0x00, 0x00, 0x00, 0x13, 0x0b, 0x00, 0x00, 0x13, 0x0b, 0x00, 0x00, 0x00, 0x00,
  0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0xff, 0x00,
])
const WEBP_IMAGE = new Uint8Array([
  0x52, 0x49, 0x46, 0x46, 0x22, 0x00, 0x00, 0x00, 0x57, 0x45, 0x42, 0x50, 0x56, 0x50, 0x38, 0x20,
  0x16, 0x00, 0x00, 0x00, 0x30, 0x01, 0x00, 0x9d, 0x01, 0x2a, 0x01, 0x00, 0x01, 0x00, 0x0e, 0xc0,
  0xfe, 0x25, 0xa4, 0x00, 0x03, 0x70, 0x00, 0x00, 0x00, 0x00,
])

function findBytes(haystack: Uint8Array, needle: Uint8Array, start = 0): number {
  outer: for (let index = start; index + needle.length <= haystack.length; index += 1) {
    for (let offset = 0; offset < needle.length; offset += 1) {
      if (haystack[index + offset] !== needle[offset]) continue outer
    }
    return index
  }
  return -1
}

function patchImage(
  bytes: Uint8Array,
  signature: Uint8Array,
  occurrence: number,
  replacement: Uint8Array,
): Uint8Array {
  let at = -1
  let from = 0
  for (let index = 0; index <= occurrence; index += 1) {
    at = findBytes(bytes, signature, from)
    expect(at).toBeGreaterThanOrEqual(0)
    from = at + 1
  }
  const copy = bytes.slice()
  copy.set(replacement, at)
  return copy
}

let fonts: ReturnType<typeof loadFonts>
let a4: LayoutResult
let letter: LayoutResult
let table: LayoutResult
let lists: LayoutResult
let headerFooter: LayoutResult
let headerFooterImages: LayoutResult
let pictureCropsRotations: LayoutResult
let pictureFlips: LayoutResult
let storedResultFields: LayoutResult
let runHighlights: LayoutResult
let runShading: LayoutResult
let runCaps: LayoutResult
let doubleUnderlines: LayoutResult
let doubleStrikethrough: LayoutResult
let underlineStyles: LayoutResult
let runCharacterSpacing: LayoutResult
let tabStopAliases: LayoutResult
let characterScaling: LayoutResult
let characterHangingIndents: LayoutResult
let lineUnitSpacing: LayoutResult
let widowControl: LayoutResult
let hiddenRuns: LayoutResult
let pageNumbering: LayoutResult
let pageNumberZeroCircle: LayoutResult
let pageNumberTextFormats: LayoutResult
let listLabels: LayoutResult
let listTextFormats: LayoutResult
let tabStops: LayoutResult
let defaultTabStops: LayoutResult
let barTabStops: LayoutResult
let inheritedTabStops: LayoutResult
let tableRowSplitting: LayoutResult
let verticalMergeRowSplitting: LayoutResult
let trackedChanges: LayoutResult
let trackedChangesStories: LayoutResult
let trackedMoves: LayoutResult
let superscriptSubscript: LayoutResult
let smallCaps: LayoutResult
let paragraphShading: LayoutResult
let paragraphBorders: LayoutResult
let paragraphBorderStyles: LayoutResult
let decorativeBorders: LayoutResult
let paragraphBorderBetween: LayoutResult
let pageBorders: LayoutResult
let pageBorderStyles: LayoutResult
let paragraphBordersStories: LayoutResult
let keepParagraphs: LayoutResult
let contextualSpacing: LayoutResult
let extendedLeaders: LayoutResult
let pageBorderTextOffset: LayoutResult
let gutterLeft: LayoutResult
let gutterTop: LayoutResult
let keepNextTable: LayoutResult
let keepNextTableChain: LayoutResult
let distributedAlignment: LayoutResult
let wordsUnderline: LayoutResult
let heavyUnderlines: LayoutResult
let listLabelJustification: LayoutResult
let listZeroFormats: LayoutResult
let listEnclosedCircle: LayoutResult
let tableGridOffsets: LayoutResult
let characterIndents: LayoutResult
let characterIndentAliases: LayoutResult
let listLabelSuffix: LayoutResult
let characterRightIndents: LayoutResult
let contentControls: LayoutResult
let tableRowContentControls: LayoutResult
let inlineWrappers: LayoutResult
let cellMarginAliases: LayoutResult
let blockCustomXmlWrappers: LayoutResult
let tableCellContentControls: LayoutResult
let tableBorderStyles: LayoutResult
let tableBorderAliases: LayoutResult
let cellBorderClearing: LayoutResult
let rowTableExceptions: LayoutResult
let lineNumbering: LayoutResult
let lineNumberingNewPage: LayoutResult
let suppressLineNumbers: LayoutResult
let themeFonts: LayoutResult
let autoColorClearing: LayoutResult
let moreImageFormats: LayoutResult
let tableIndent: LayoutResult
let textPosition: LayoutResult
let trackedMovesStories: LayoutResult
let underlineColors: LayoutResult
let tightThroughWrap: LayoutResult
let images: LayoutResult
let headerVariants: LayoutResult
let sections: LayoutResult
let continuousSections: LayoutResult
let anchored: LayoutResult
let topBottom: LayoutResult
let squareWrap: LayoutResult
let midColumn: LayoutResult
let legacyBasic: LayoutResult
let legacyTable: LayoutResult
let legacyLists: LayoutResult
let legacyListLevels: LayoutResult
let legacyListLabels: LayoutResult
let legacyListTextFormats: LayoutResult
let legacyHeaderFooter: LayoutResult
let legacyHeaderVariants: LayoutResult
let legacySections: LayoutResult
let legacyInlinePictureCropping: LayoutResult
let legacyInlinePictureRotation: LayoutResult
let legacyInlinePictureCropRotation: LayoutResult
let legacyPictures: LayoutResult
let legacyTableProperties: LayoutResult
let legacyNestedTable: LayoutResult
let legacyFloatingTable: LayoutResult
let legacyWideFloatingTable: LayoutResult
let legacyRightFloatingTable: LayoutResult
let legacyWhitespaceTextbox: LayoutResult
let legacyTableStyle: LayoutResult
let legacyNotesComments: LayoutResult
let legacyTableRowLayout: LayoutResult
let legacyTableMergeSplit: LayoutResult
let legacyTableMixedRows: LayoutResult
let legacyFlowFormatting: LayoutResult
let legacyWordArt: LayoutResult
let legacyAnchoredLines: LayoutResult
let legacyAnchoredPictureCropping: LayoutResult
let legacyAnchoredPictureRotation: LayoutResult
let legacyAnchoredPictureWrappedRotation: LayoutResult
let legacyAnchoredPictureCropRotation: LayoutResult
let legacyAnchoredPictures: LayoutResult
let legacyTopBottomWrap: LayoutResult
let legacySquareWrap: LayoutResult
let legacyTightThroughWrap: LayoutResult
let legacyMidColumnWrap: LayoutResult
let legacyTextColours: LayoutResult
let legacyCustomTabs: LayoutResult
let legacyDecimalTabs: LayoutResult
let legacyTabLeaders: LayoutResult
let legacyParagraphStyles: LayoutResult
let legacyCharacterStyles: LayoutResult
let legacyBodyFields: LayoutResult
let legacyBodyPageFields: LayoutResult
let legacyBodyReferenceFields: LayoutResult
let legacyBodyFormTextFields: LayoutResult
let legacyBodyDocumentInfoFields: LayoutResult
let legacyStoredResultFields: LayoutResult
let legacyTrackedChanges: LayoutResult
let legacyHeaderFooterPictures: LayoutResult
let legacyHeaderFooterDocumentInfoFields: LayoutResult
let legacyHeaderFooterReferenceFields: LayoutResult
let legacyHeaderFooterRotatedPictures: LayoutResult
let legacyHeaderFooterInlineRotatedCrops: LayoutResult
let legacyPictureFlips: LayoutResult
let legacyHeaderFooterWrappedPictures: LayoutResult
let legacyHeaderFooterLists: LayoutResult
let legacyPageNumberRestarts: LayoutResult
let legacyPageNumberFormats: LayoutResult
let a4Ref: Reference
let letterRef: Reference
let tableRef: Reference
let listsRef: Reference
let headerFooterRef: Reference
let headerFooterImagesRef: Reference
let pictureCropsRotationsRef: Reference
let pictureFlipsRef: Reference
let storedResultFieldsRef: Reference
let runHighlightsRef: Reference
let runShadingRef: Reference
let runCapsRef: Reference
let doubleUnderlinesRef: Reference
let doubleStrikethroughRef: Reference
let underlineStylesRef: Reference
let runCharacterSpacingRef: Reference
let tabStopAliasesRef: Reference
let characterScalingRef: Reference
let characterHangingIndentsRef: Reference
let lineUnitSpacingRef: Reference
let widowControlRef: Reference
let hiddenRunsRef: Reference
let pageNumberingRef: Reference
let pageNumberZeroCircleRef: Reference
let pageNumberTextFormatsRef: Reference
let listLabelsRef: Reference
let listTextFormatsRef: Reference
let tabStopsRef: Reference
let defaultTabStopsRef: Reference
let barTabStopsRef: Reference
let inheritedTabStopsRef: Reference
let tableRowSplittingRef: Reference
let verticalMergeRowSplittingRef: Reference
let trackedChangesRef: Reference
let trackedChangesStoriesRef: Reference
let trackedMovesRef: Reference
let superscriptSubscriptRef: Reference
let smallCapsRef: Reference
let paragraphShadingRef: Reference
let paragraphBordersRef: Reference
let paragraphBorderStylesRef: Reference
let decorativeBordersRef: Reference
let paragraphBorderBetweenRef: Reference
let pageBordersRef: Reference
let pageBorderStylesRef: Reference
let paragraphBordersStoriesRef: Reference
let keepParagraphsRef: Reference
let contextualSpacingRef: Reference
let extendedLeadersRef: Reference
let pageBorderTextOffsetRef: Reference
let gutterLeftRef: Reference
let gutterTopRef: Reference
let keepNextTableRef: Reference
let keepNextTableChainRef: Reference
let distributedAlignmentRef: Reference
let wordsUnderlineRef: Reference
let heavyUnderlinesRef: Reference
let listLabelJustificationRef: Reference
let listZeroFormatsRef: Reference
let listEnclosedCircleRef: Reference
let tableGridOffsetsRef: Reference
let characterIndentsRef: Reference
let characterIndentAliasesRef: Reference
let listLabelSuffixRef: Reference
let characterRightIndentsRef: Reference
let contentControlsRef: Reference
let tableRowContentControlsRef: Reference
let inlineWrappersRef: Reference
let cellMarginAliasesRef: Reference
let blockCustomXmlWrappersRef: Reference
let tableCellContentControlsRef: Reference
let tableBorderStylesRef: Reference
let tableBorderAliasesRef: Reference
let cellBorderClearingRef: Reference
let rowTableExceptionsRef: Reference
let lineNumberingRef: Reference
let lineNumberingNewPageRef: Reference
let suppressLineNumbersRef: Reference
let themeFontsRef: Reference
let autoColorClearingRef: Reference
let moreImageFormatsRef: Reference
let tableIndentRef: Reference
let textPositionRef: Reference
let trackedMovesStoriesRef: Reference
let underlineColorsRef: Reference
let tightThroughWrapRef: Reference
let imagesRef: Reference
let headerVariantsRef: Reference
let sectionsRef: Reference
let continuousSectionsRef: Reference
let anchoredRef: Reference
let topBottomRef: Reference
let squareWrapRef: Reference
let midColumnRef: Reference
let legacyBasicRef: Reference
let legacyTableRef: Reference
let legacyListsRef: Reference
let legacyListLevelsRef: Reference
let legacyListLabelsRef: Reference
let legacyListTextFormatsRef: Reference
let legacyHeaderFooterRef: Reference
let legacyHeaderVariantsRef: Reference
let legacySectionsRef: Reference
let legacyInlinePictureCroppingRef: Reference
let legacyInlinePictureRotationRef: Reference
let legacyInlinePictureCropRotationRef: Reference
let legacyPicturesRef: Reference
let legacyTablePropertiesRef: Reference
let legacyNestedTableRef: Reference
let legacyFloatingTableRef: Reference
let legacyWideFloatingTableRef: Reference
let legacyRightFloatingTableRef: Reference
let legacyWhitespaceTextboxRef: Reference
let legacyTableStyleRef: Reference
let legacyNotesCommentsRef: Reference
let legacyTableRowLayoutRef: Reference
let legacyTableMergeSplitRef: Reference
let legacyAnchoredPictureCroppingRef: Reference
let legacyAnchoredPictureRotationRef: Reference
let legacyAnchoredPictureWrappedRotationRef: Reference
let legacyAnchoredPictureCropRotationRef: Reference
let legacyAnchoredPicturesRef: Reference
let legacyTopBottomWrapRef: Reference
let legacySquareWrapRef: Reference
let legacyTightThroughWrapRef: Reference
let legacyMidColumnWrapRef: Reference
let legacyTextColoursRef: Reference
let legacyCustomTabsRef: Reference
let legacyDecimalTabsRef: Reference
let legacyTabLeadersRef: Reference
let legacyParagraphStylesRef: Reference
let legacyCharacterStylesRef: Reference
let legacyBodyFieldsRef: Reference
let legacyBodyPageFieldsRef: Reference
let legacyBodyReferenceFieldsRef: Reference
let legacyBodyFormTextFieldsRef: Reference
let legacyBodyDocumentInfoFieldsRef: Reference
let legacyStoredResultFieldsRef: Reference
let legacyTrackedChangesRef: Reference
let legacyHeaderFooterPicturesRef: Reference
let legacyHeaderFooterDocumentInfoFieldsRef: Reference
let legacyHeaderFooterReferenceFieldsRef: Reference
let legacyHeaderFooterRotatedPicturesRef: Reference
let legacyHeaderFooterInlineRotatedCropsRef: Reference
let legacyPictureFlipsRef: Reference
let legacyHeaderFooterWrappedPicturesRef: Reference
let legacyHeaderFooterListsRef: Reference
let legacyPageNumberRestartsRef: Reference
let legacyPageNumberFormatsRef: Reference

beforeAll(async () => {
  fonts = loadFonts()
  a4 = await layoutDocument(loadFixture('paragraphs-a4.docx'), fonts)
  letter = await layoutDocument(loadFixture('letter-margins.docx'), fonts)
  table = await layoutDocument(loadFixture('table-simple.docx'), fonts)
  lists = await layoutDocument(loadFixture('lists.docx'), fonts)
  headerFooter = await layoutDocument(loadFixture('header-footer.docx'), fonts)
  headerFooterImages = await layoutDocument(loadFixture('header-footer-images.docx'), fonts)
  pictureCropsRotations = await layoutDocument(loadFixture('picture-crops-rotations.docx'), fonts)
  pictureFlips = await layoutDocument(loadFixture('picture-flips.docx'), fonts)
  storedResultFields = await layoutDocument(loadFixture('stored-result-fields.docx'), fonts)
  runHighlights = await layoutDocument(loadFixture('run-highlights.docx'), fonts)
  runShading = await layoutDocument(loadFixture('run-shading.docx'), fonts)
  runCaps = await layoutDocument(loadFixture('run-caps.docx'), fonts)
  doubleUnderlines = await layoutDocument(loadFixture('double-underlines.docx'), fonts)
  doubleStrikethrough = await layoutDocument(loadFixture('double-strikethrough.docx'), fonts)
  underlineStyles = await layoutDocument(loadFixture('underline-styles.docx'), fonts)
  runCharacterSpacing = await layoutDocument(loadFixture('run-character-spacing.docx'), fonts)
  tabStopAliases = await layoutDocument(loadFixture('tab-stop-aliases.docx'), fonts)
  characterScaling = await layoutDocument(loadFixture('run-character-scaling.docx'), fonts)
  characterHangingIndents = await layoutDocument(
    loadFixture('character-hanging-indents.docx'),
    fonts,
  )
  lineUnitSpacing = await layoutDocument(loadFixture('line-unit-spacing.docx'), fonts)
  widowControl = await layoutDocument(loadFixture('widow-control.docx'), fonts)
  hiddenRuns = await layoutDocument(loadFixture('hidden-runs.docx'), fonts)
  pageNumbering = await layoutDocument(loadFixture('page-numbering.docx'), fonts)
  pageNumberZeroCircle = await layoutDocument(loadFixture('page-number-zero-circle.docx'), fonts)
  pageNumberTextFormats = await layoutDocument(loadFixture('page-number-text-formats.docx'), fonts)
  listLabels = await layoutDocument(loadFixture('list-labels.docx'), fonts)
  listTextFormats = await layoutDocument(loadFixture('list-text-formats.docx'), fonts)
  tabStops = await layoutDocument(loadFixture('tab-stops.docx'), fonts)
  defaultTabStops = await layoutDocument(loadFixture('default-tab-stops.docx'), fonts)
  barTabStops = await layoutDocument(loadFixture('bar-tab-stops.docx'), fonts)
  inheritedTabStops = await layoutDocument(loadFixture('inherited-tab-stops.docx'), fonts)
  tableRowSplitting = await layoutDocument(loadFixture('table-row-splitting.docx'), fonts)
  verticalMergeRowSplitting = await layoutDocument(
    loadFixture('vertical-merge-row-splitting.docx'),
    fonts,
  )
  trackedChanges = await layoutDocument(loadFixture('tracked-changes.docx'), fonts)
  trackedChangesStories = await layoutDocument(loadFixture('tracked-changes-stories.docx'), fonts)
  trackedMoves = await layoutDocument(loadFixture('tracked-moves.docx'), fonts)
  superscriptSubscript = await layoutDocument(loadFixture('superscript-subscript.docx'), fonts)
  smallCaps = await layoutDocument(loadFixture('small-caps.docx'), fonts)
  paragraphShading = await layoutDocument(loadFixture('paragraph-shading.docx'), fonts)
  paragraphBorders = await layoutDocument(loadFixture('paragraph-borders.docx'), fonts)
  paragraphBorderStyles = await layoutDocument(loadFixture('paragraph-border-styles.docx'), fonts)
  decorativeBorders = await layoutDocument(loadFixture('decorative-borders.docx'), fonts)
  paragraphBorderBetween = await layoutDocument(loadFixture('paragraph-border-between.docx'), fonts)
  pageBorders = await layoutDocument(loadFixture('page-borders.docx'), fonts)
  pageBorderStyles = await layoutDocument(loadFixture('page-border-styles.docx'), fonts)
  paragraphBordersStories = await layoutDocument(
    loadFixture('paragraph-borders-stories.docx'),
    fonts,
  )
  keepParagraphs = await layoutDocument(loadFixture('keep-with-next-and-lines.docx'), fonts)
  contextualSpacing = await layoutDocument(loadFixture('contextual-spacing.docx'), fonts)
  extendedLeaders = await layoutDocument(loadFixture('extended-tab-leaders.docx'), fonts)
  pageBorderTextOffset = await layoutDocument(loadFixture('page-border-text-offset.docx'), fonts)
  gutterLeft = await layoutDocument(loadFixture('gutter-left.docx'), fonts)
  gutterTop = await layoutDocument(loadFixture('gutter-top.docx'), fonts)
  keepNextTable = await layoutDocument(loadFixture('keep-next-table.docx'), fonts)
  keepNextTableChain = await layoutDocument(loadFixture('keep-next-table-chain.docx'), fonts)
  distributedAlignment = await layoutDocument(loadFixture('distribute-alignment.docx'), fonts)
  wordsUnderline = await layoutDocument(loadFixture('words-underline.docx'), fonts)
  heavyUnderlines = await layoutDocument(loadFixture('heavy-underlines.docx'), fonts)
  listLabelJustification = await layoutDocument(loadFixture('list-label-justification.docx'), fonts)
  listZeroFormats = await layoutDocument(loadFixture('list-zero-formats.docx'), fonts)
  listEnclosedCircle = await layoutDocument(loadFixture('list-enclosed-circle-format.docx'), fonts)
  tableGridOffsets = await layoutDocument(loadFixture('table-grid-offsets.docx'), fonts)
  characterIndents = await layoutDocument(loadFixture('character-indent-units.docx'), fonts)
  characterIndentAliases = await layoutDocument(loadFixture('character-indent-aliases.docx'), fonts)
  listLabelSuffix = await layoutDocument(loadFixture('list-label-suffix-justification.docx'), fonts)
  characterRightIndents = await layoutDocument(loadFixture('character-right-indents.docx'), fonts)
  contentControls = await layoutDocument(loadFixture('content-controls.docx'), fonts)
  tableRowContentControls = await layoutDocument(
    loadFixture('table-row-content-controls.docx'),
    fonts,
  )
  inlineWrappers = await layoutDocument(loadFixture('inline-wrapper-elements.docx'), fonts)
  cellMarginAliases = await layoutDocument(loadFixture('cell-margin-aliases.docx'), fonts)
  blockCustomXmlWrappers = await layoutDocument(loadFixture('block-customxml-wrappers.docx'), fonts)
  tableCellContentControls = await layoutDocument(
    loadFixture('table-cell-content-controls.docx'),
    fonts,
  )
  tableBorderStyles = await layoutDocument(loadFixture('table-border-styles.docx'), fonts)
  tableBorderAliases = await layoutDocument(loadFixture('table-border-aliases.docx'), fonts)
  cellBorderClearing = await layoutDocument(loadFixture('cell-border-clearing.docx'), fonts)
  rowTableExceptions = await layoutDocument(
    loadFixture('row-table-property-exceptions.docx'),
    fonts,
  )
  lineNumbering = await layoutDocument(loadFixture('line-numbering.docx'), fonts)
  lineNumberingNewPage = await layoutDocument(loadFixture('line-numbering-new-page.docx'), fonts)
  suppressLineNumbers = await layoutDocument(loadFixture('suppress-line-numbers.docx'), fonts)
  themeFonts = await layoutDocument(loadFixture('theme-fonts.docx'), fonts)
  autoColorClearing = await layoutDocument(loadFixture('auto-color-clearing.docx'), fonts)
  moreImageFormats = await layoutDocument(loadFixture('more-image-formats.docx'), fonts)
  tableIndent = await layoutDocument(loadFixture('table-indent.docx'), fonts)
  textPosition = await layoutDocument(loadFixture('text-position.docx'), fonts)
  trackedMovesStories = await layoutDocument(loadFixture('tracked-moves-stories.docx'), fonts)
  underlineColors = await layoutDocument(loadFixture('underline-colors.docx'), fonts)
  tightThroughWrap = await layoutDocument(loadFixture('tight-through-wrap.docx'), fonts)
  images = await layoutDocument(loadFixture('images.docx'), fonts)
  headerVariants = await layoutDocument(loadFixture('header-variants.docx'), fonts)
  sections = await layoutDocument(loadFixture('sections.docx'), fonts)
  continuousSections = await layoutDocument(loadFixture('continuous-sections.docx'), fonts)
  anchored = await layoutDocument(loadFixture('anchored-images.docx'), fonts)
  topBottom = await layoutDocument(loadFixture('top-bottom-wrap.docx'), fonts)
  squareWrap = await layoutDocument(loadFixture('square-wrap.docx'), fonts)
  midColumn = await layoutDocument(loadFixture('mid-column-wrap.docx'), fonts)
  legacyBasic = await layoutDocument(loadFixture('legacy-basic.doc'), fonts)
  legacyTable = await layoutDocument(loadFixture('legacy-table.doc'), fonts)
  legacyLists = await layoutDocument(loadFixture('legacy-lists.doc'), fonts)
  legacyListLevels = await layoutDocument(loadFixture('legacy-list-levels.doc'), fonts)
  legacyListLabels = await layoutDocument(loadFixture('legacy-list-labels.doc'), fonts)
  legacyListTextFormats = await layoutDocument(loadFixture('legacy-list-text-formats.doc'), fonts)
  legacyHeaderFooter = await layoutDocument(loadFixture('legacy-header-footer.doc'), fonts)
  legacyHeaderVariants = await layoutDocument(loadFixture('legacy-header-variants.doc'), fonts)
  legacySections = await layoutDocument(loadFixture('legacy-sections.doc'), fonts)
  legacyInlinePictureCropping = await layoutDocument(
    loadFixture('legacy-inline-picture-cropping.doc'),
    fonts,
  )
  legacyInlinePictureRotation = await layoutDocument(
    loadFixture('legacy-inline-picture-rotation.doc'),
    fonts,
  )
  legacyInlinePictureCropRotation = await layoutDocument(
    loadFixture('legacy-inline-picture-crop-rotation.doc'),
    fonts,
  )
  legacyPictures = await layoutDocument(loadFixture('legacy-pictures.doc'), fonts)
  legacyTableProperties = await layoutDocument(loadFixture('legacy-table-properties.doc'), fonts)
  legacyNestedTable = await layoutDocument(loadFixture('legacy-nested-table.doc'), fonts)
  legacyFloatingTable = await layoutDocument(loadFixture('legacy-floating-table.doc'), fonts)
  legacyWideFloatingTable = await layoutDocument(
    loadFixture('legacy-floating-table-wide.doc'),
    fonts,
  )
  legacyRightFloatingTable = await layoutDocument(
    loadFixture('legacy-floating-table-right.doc'),
    fonts,
  )
  legacyWhitespaceTextbox = await layoutDocument(
    loadFixture('legacy-whitespace-paragraph-textbox.doc'),
    fonts,
  )
  legacyTableStyle = await layoutDocument(loadFixture('legacy-table-style.doc'), fonts)
  legacyNotesComments = await layoutDocument(loadFixture('legacy-notes-comments.doc'), fonts)
  legacyTableRowLayout = await layoutDocument(loadFixture('legacy-table-row-layout.doc'), fonts)
  legacyTableMergeSplit = await layoutDocument(loadFixture('legacy-table-merge-split.doc'), fonts)
  legacyTableMixedRows = await layoutDocument(loadFixture('legacy-table-mixed-rows.doc'), fonts)
  legacyFlowFormatting = await layoutDocument(loadFixture('legacy-flow-formatting.doc'), fonts)
  legacyWordArt = await layoutDocument(legacyWordArtDocument(), fonts)
  legacyAnchoredLines = await layoutDocument(legacyAnchoredLineDocument(), fonts)
  legacyAnchoredPictureCropping = await layoutDocument(
    loadFixture('legacy-anchored-picture-cropping.doc'),
    fonts,
  )
  legacyAnchoredPictureRotation = await layoutDocument(
    loadFixture('legacy-anchored-picture-rotation.doc'),
    fonts,
  )
  legacyAnchoredPictureWrappedRotation = await layoutDocument(
    loadFixture('legacy-anchored-picture-wrapped-rotation.doc'),
    fonts,
  )
  legacyAnchoredPictureCropRotation = await layoutDocument(
    loadFixture('legacy-anchored-picture-crop-rotation.doc'),
    fonts,
  )
  legacyAnchoredPictures = await layoutDocument(loadFixture('legacy-anchored-pictures.doc'), fonts)
  legacyTopBottomWrap = await layoutDocument(loadFixture('legacy-top-bottom-wrap.doc'), fonts)
  legacySquareWrap = await layoutDocument(loadFixture('legacy-square-wrap.doc'), fonts)
  legacyTightThroughWrap = await layoutDocument(loadFixture('legacy-tight-through-wrap.doc'), fonts)
  legacyMidColumnWrap = await layoutDocument(loadFixture('legacy-mid-column-wrap.doc'), fonts)
  legacyTextColours = await layoutDocument(loadFixture('legacy-text-colours.doc'), fonts)
  legacyCustomTabs = await layoutDocument(loadFixture('legacy-custom-tabs.doc'), fonts)
  legacyDecimalTabs = await layoutDocument(loadFixture('legacy-decimal-tabs.doc'), fonts)
  legacyTabLeaders = await layoutDocument(loadFixture('legacy-tab-leaders.doc'), fonts)
  legacyParagraphStyles = await layoutDocument(loadFixture('legacy-paragraph-styles.doc'), fonts)
  legacyCharacterStyles = await layoutDocument(loadFixture('legacy-character-styles.doc'), fonts)
  legacyBodyFields = await layoutDocument(loadFixture('legacy-body-fields.doc'), fonts)
  legacyBodyPageFields = await layoutDocument(loadFixture('legacy-body-page-fields.doc'), fonts)
  legacyBodyReferenceFields = await layoutDocument(
    loadFixture('legacy-body-reference-fields.doc'),
    fonts,
  )
  legacyBodyFormTextFields = await layoutDocument(
    loadFixture('legacy-body-form-text-fields.doc'),
    fonts,
  )
  legacyBodyDocumentInfoFields = await layoutDocument(
    loadFixture('legacy-body-document-info-fields.doc'),
    fonts,
  )
  legacyStoredResultFields = await layoutDocument(
    loadFixture('legacy-stored-result-fields.doc'),
    fonts,
  )
  legacyTrackedChanges = await layoutDocument(loadFixture('legacy-tracked-changes.doc'), fonts)
  legacyHeaderFooterPictures = await layoutDocument(
    loadFixture('legacy-header-footer-pictures.doc'),
    fonts,
  )
  legacyHeaderFooterDocumentInfoFields = await layoutDocument(
    loadFixture('legacy-header-footer-document-info-fields.doc'),
    fonts,
  )
  legacyHeaderFooterReferenceFields = await layoutDocument(
    loadFixture('legacy-header-footer-reference-fields.doc'),
    fonts,
  )
  legacyHeaderFooterRotatedPictures = await layoutDocument(
    loadFixture('legacy-header-footer-rotated-pictures.doc'),
    fonts,
  )
  legacyHeaderFooterInlineRotatedCrops = await layoutDocument(
    loadFixture('legacy-header-footer-inline-picture-crop-rotation.doc'),
    fonts,
  )
  legacyPictureFlips = await layoutDocument(loadFixture('legacy-picture-flips.doc'), fonts)
  legacyHeaderFooterWrappedPictures = await layoutDocument(
    loadFixture('legacy-header-footer-wrapped-pictures.doc'),
    fonts,
  )
  legacyHeaderFooterLists = await layoutDocument(
    loadFixture('legacy-header-footer-lists.doc'),
    fonts,
  )
  legacyPageNumberRestarts = await layoutDocument(
    loadFixture('legacy-page-number-restarts.doc'),
    fonts,
  )
  legacyPageNumberFormats = await layoutDocument(
    loadFixture('legacy-page-number-formats.doc'),
    fonts,
  )
  a4Ref = loadReference('paragraphs-a4.docx')
  letterRef = loadReference('letter-margins.docx')
  tableRef = loadReference('table-simple.docx')
  listsRef = loadReference('lists.docx')
  headerFooterRef = loadReference('header-footer.docx')
  headerFooterImagesRef = loadReference('header-footer-images.docx')
  pictureCropsRotationsRef = loadReference('picture-crops-rotations.docx')
  pictureFlipsRef = loadReference('picture-flips.docx')
  storedResultFieldsRef = loadReference('stored-result-fields.docx')
  runHighlightsRef = loadReference('run-highlights.docx')
  runShadingRef = loadReference('run-shading.docx')
  runCapsRef = loadReference('run-caps.docx')
  doubleUnderlinesRef = loadReference('double-underlines.docx')
  doubleStrikethroughRef = loadReference('double-strikethrough.docx')
  underlineStylesRef = loadReference('underline-styles.docx')
  runCharacterSpacingRef = loadReference('run-character-spacing.docx')
  tabStopAliasesRef = loadReference('tab-stop-aliases.docx')
  characterScalingRef = loadReference('run-character-scaling.docx')
  characterHangingIndentsRef = loadReference('character-hanging-indents.docx')
  lineUnitSpacingRef = loadReference('line-unit-spacing.docx')
  widowControlRef = loadReference('widow-control.docx')
  hiddenRunsRef = loadReference('hidden-runs.docx')
  pageNumberingRef = loadReference('page-numbering.docx')
  pageNumberZeroCircleRef = loadReference('page-number-zero-circle.docx')
  pageNumberTextFormatsRef = loadReference('page-number-text-formats.docx')
  listLabelsRef = loadReference('list-labels.docx')
  listTextFormatsRef = loadReference('list-text-formats.docx')
  tabStopsRef = loadReference('tab-stops.docx')
  defaultTabStopsRef = loadReference('default-tab-stops.docx')
  barTabStopsRef = loadReference('bar-tab-stops.docx')
  inheritedTabStopsRef = loadReference('inherited-tab-stops.docx')
  tableRowSplittingRef = loadReference('table-row-splitting.docx')
  verticalMergeRowSplittingRef = loadReference('vertical-merge-row-splitting.docx')
  trackedChangesRef = loadReference('tracked-changes.docx')
  trackedChangesStoriesRef = loadReference('tracked-changes-stories.docx')
  trackedMovesRef = loadReference('tracked-moves.docx')
  superscriptSubscriptRef = loadReference('superscript-subscript.docx')
  smallCapsRef = loadReference('small-caps.docx')
  paragraphShadingRef = loadReference('paragraph-shading.docx')
  paragraphBordersRef = loadReference('paragraph-borders.docx')
  paragraphBorderStylesRef = loadReference('paragraph-border-styles.docx')
  decorativeBordersRef = loadReference('decorative-borders.docx')
  paragraphBorderBetweenRef = loadReference('paragraph-border-between.docx')
  pageBordersRef = loadReference('page-borders.docx')
  pageBorderStylesRef = loadReference('page-border-styles.docx')
  paragraphBordersStoriesRef = loadReference('paragraph-borders-stories.docx')
  keepParagraphsRef = loadReference('keep-with-next-and-lines.docx')
  contextualSpacingRef = loadReference('contextual-spacing.docx')
  extendedLeadersRef = loadReference('extended-tab-leaders.docx')
  pageBorderTextOffsetRef = loadReference('page-border-text-offset.docx')
  gutterLeftRef = loadReference('gutter-left.docx')
  gutterTopRef = loadReference('gutter-top.docx')
  keepNextTableRef = loadReference('keep-next-table.docx')
  keepNextTableChainRef = loadReference('keep-next-table-chain.docx')
  distributedAlignmentRef = loadReference('distribute-alignment.docx')
  wordsUnderlineRef = loadReference('words-underline.docx')
  heavyUnderlinesRef = loadReference('heavy-underlines.docx')
  listLabelJustificationRef = loadReference('list-label-justification.docx')
  listZeroFormatsRef = loadReference('list-zero-formats.docx')
  listEnclosedCircleRef = loadReference('list-enclosed-circle-format.docx')
  tableGridOffsetsRef = loadReference('table-grid-offsets.docx')
  characterIndentsRef = loadReference('character-indent-units.docx')
  characterIndentAliasesRef = loadReference('character-indent-aliases.docx')
  listLabelSuffixRef = loadReference('list-label-suffix-justification.docx')
  characterRightIndentsRef = loadReference('character-right-indents.docx')
  contentControlsRef = loadReference('content-controls.docx')
  tableRowContentControlsRef = loadReference('table-row-content-controls.docx')
  inlineWrappersRef = loadReference('inline-wrapper-elements.docx')
  cellMarginAliasesRef = loadReference('cell-margin-aliases.docx')
  blockCustomXmlWrappersRef = loadReference('block-customxml-wrappers.docx')
  tableCellContentControlsRef = loadReference('table-cell-content-controls.docx')
  tableBorderStylesRef = loadReference('table-border-styles.docx')
  tableBorderAliasesRef = loadReference('table-border-aliases.docx')
  cellBorderClearingRef = loadReference('cell-border-clearing.docx')
  rowTableExceptionsRef = loadReference('row-table-property-exceptions.docx')
  lineNumberingRef = loadReference('line-numbering.docx')
  lineNumberingNewPageRef = loadReference('line-numbering-new-page.docx')
  suppressLineNumbersRef = loadReference('suppress-line-numbers.docx')
  themeFontsRef = loadReference('theme-fonts.docx')
  autoColorClearingRef = loadReference('auto-color-clearing.docx')
  moreImageFormatsRef = loadReference('more-image-formats.docx')
  tableIndentRef = loadReference('table-indent.docx')
  textPositionRef = loadReference('text-position.docx')
  trackedMovesStoriesRef = loadReference('tracked-moves-stories.docx')
  underlineColorsRef = loadReference('underline-colors.docx')
  tightThroughWrapRef = loadReference('tight-through-wrap.docx')
  imagesRef = loadReference('images.docx')
  headerVariantsRef = loadReference('header-variants.docx')
  sectionsRef = loadReference('sections.docx')
  continuousSectionsRef = loadReference('continuous-sections.docx')
  anchoredRef = loadReference('anchored-images.docx')
  topBottomRef = loadReference('top-bottom-wrap.docx')
  squareWrapRef = loadReference('square-wrap.docx')
  midColumnRef = loadReference('mid-column-wrap.docx')
  legacyBasicRef = loadReference('legacy-basic.doc')
  legacyTableRef = loadReference('legacy-table.doc')
  legacyListsRef = loadReference('legacy-lists.doc')
  legacyListLevelsRef = loadReference('legacy-list-levels.doc')
  legacyListLabelsRef = loadReference('legacy-list-labels.doc')
  legacyListTextFormatsRef = loadReference('legacy-list-text-formats.doc')
  legacyHeaderFooterRef = loadReference('legacy-header-footer.doc')
  legacyHeaderVariantsRef = loadReference('legacy-header-variants.doc')
  legacySectionsRef = loadReference('legacy-sections.doc')
  legacyInlinePictureCroppingRef = loadReference('legacy-inline-picture-cropping.doc')
  legacyInlinePictureRotationRef = loadReference('legacy-inline-picture-rotation.doc')
  legacyInlinePictureCropRotationRef = loadReference('legacy-inline-picture-crop-rotation.doc')
  legacyPicturesRef = loadReference('legacy-pictures.doc')
  legacyTablePropertiesRef = loadReference('legacy-table-properties.doc')
  legacyNestedTableRef = loadReference('legacy-nested-table.doc')
  legacyFloatingTableRef = loadReference('legacy-floating-table.doc')
  legacyWideFloatingTableRef = loadReference('legacy-floating-table-wide.doc')
  legacyRightFloatingTableRef = loadReference('legacy-floating-table-right.doc')
  legacyWhitespaceTextboxRef = loadReference('legacy-whitespace-paragraph-textbox.doc')
  legacyTableStyleRef = loadReference('legacy-table-style.doc')
  legacyNotesCommentsRef = loadReference('legacy-notes-comments.doc')
  legacyTableRowLayoutRef = loadReference('legacy-table-row-layout.doc')
  legacyTableMergeSplitRef = loadReference('legacy-table-merge-split.doc')
  legacyAnchoredPictureCroppingRef = loadReference('legacy-anchored-picture-cropping.doc')
  legacyAnchoredPictureRotationRef = loadReference('legacy-anchored-picture-rotation.doc')
  legacyAnchoredPictureWrappedRotationRef = loadReference(
    'legacy-anchored-picture-wrapped-rotation.doc',
  )
  legacyAnchoredPictureCropRotationRef = loadReference('legacy-anchored-picture-crop-rotation.doc')
  legacyAnchoredPicturesRef = loadReference('legacy-anchored-pictures.doc')
  legacyTopBottomWrapRef = loadReference('legacy-top-bottom-wrap.doc')
  legacySquareWrapRef = loadReference('legacy-square-wrap.doc')
  legacyTightThroughWrapRef = loadReference('legacy-tight-through-wrap.doc')
  legacyMidColumnWrapRef = loadReference('legacy-mid-column-wrap.doc')
  legacyTextColoursRef = loadReference('legacy-text-colours.doc')
  legacyCustomTabsRef = loadReference('legacy-custom-tabs.doc')
  legacyDecimalTabsRef = loadReference('legacy-decimal-tabs.doc')
  legacyTabLeadersRef = loadReference('legacy-tab-leaders.doc')
  legacyParagraphStylesRef = loadReference('legacy-paragraph-styles.doc')
  legacyCharacterStylesRef = loadReference('legacy-character-styles.doc')
  legacyBodyFieldsRef = loadReference('legacy-body-fields.doc')
  legacyBodyPageFieldsRef = loadReference('legacy-body-page-fields.doc')
  legacyBodyReferenceFieldsRef = loadReference('legacy-body-reference-fields.doc')
  legacyBodyFormTextFieldsRef = loadReference('legacy-body-form-text-fields.doc')
  legacyBodyDocumentInfoFieldsRef = loadReference('legacy-body-document-info-fields.doc')
  legacyStoredResultFieldsRef = loadReference('legacy-stored-result-fields.doc')
  legacyTrackedChangesRef = loadReference('legacy-tracked-changes.doc')
  legacyHeaderFooterPicturesRef = loadReference('legacy-header-footer-pictures.doc')
  legacyHeaderFooterDocumentInfoFieldsRef = loadReference(
    'legacy-header-footer-document-info-fields.doc',
  )
  legacyHeaderFooterReferenceFieldsRef = loadReference('legacy-header-footer-reference-fields.doc')
  legacyHeaderFooterRotatedPicturesRef = loadReference('legacy-header-footer-rotated-pictures.doc')
  legacyHeaderFooterInlineRotatedCropsRef = loadReference(
    'legacy-header-footer-inline-picture-crop-rotation.doc',
  )
  legacyPictureFlipsRef = loadReference('legacy-picture-flips.doc')
  legacyHeaderFooterWrappedPicturesRef = loadReference('legacy-header-footer-wrapped-pictures.doc')
  legacyHeaderFooterListsRef = loadReference('legacy-header-footer-lists.doc')
  legacyPageNumberRestartsRef = loadReference('legacy-page-number-restarts.doc')
  legacyPageNumberFormatsRef = loadReference('legacy-page-number-formats.doc')
})

function allFragments(result: LayoutResult): Fragment[] {
  return result.pages.flatMap((page) => page.fragments)
}

function findFragment(result: LayoutResult, text: string): Fragment {
  const found = allFragments(result).find((fragment) => fragment.text === text)
  if (!found) throw new Error(`no fragment ${text}`)
  return found
}

function findFragmentStarting(result: LayoutResult, text: string): Fragment {
  const found = allFragments(result).find((fragment) => fragment.text.startsWith(text))
  if (!found) throw new Error(`no fragment starting ${text}`)
  return found
}

function pageIndexOf(result: LayoutResult, text: string): number {
  return result.pages.findIndex((page) =>
    page.fragments.some((fragment) => fragment.text.includes(text)),
  )
}

function findRefLine(reference: Reference, start: string): ReferenceLine {
  for (const page of reference.pages) {
    for (const line of page.lines) {
      if (line.text.startsWith(start)) return line
    }
  }
  throw new Error(`no reference line starting ${start}`)
}

describe('layout against the LibreOffice reference', () => {
  it('draws an A4 page with its margins', () => {
    expect(a4.pages[0].widthPt).toBeCloseTo(595.3, 1)
    expect(a4.pages[0].heightPt).toBeCloseTo(841.89, 1)
    const line = pageLines(a4.pages[0]).find((l) => l.text.startsWith('Left aligned paragraph'))!
    const ref = findRefLine(a4Ref, 'Left aligned paragraph')
    expect(line.xPt).toBeGreaterThanOrEqual(72)
    expect(Math.abs(line.xPt - ref.xPt)).toBeLessThanOrEqual(0.5)
  })

  it('draws a Letter page with custom margins', () => {
    expect(letter.pages[0].widthPt).toBeCloseTo(612, 1)
    expect(letter.pages[0].heightPt).toBeCloseTo(792, 1)
    const line = pageLines(letter.pages[0]).find((l) =>
      l.text.startsWith('Letter size with custom margins'),
    )!
    const ref = findRefLine(letterRef, 'Letter size with custom margins')
    expect(line.xPt).toBeGreaterThanOrEqual(54)
    expect(Math.abs(line.xPt - ref.xPt)).toBeLessThanOrEqual(0.5)
  })

  it('wraps left-aligned text at the reference line breaks', () => {
    const start = pageLines(a4.pages[0]).findIndex((line) =>
      line.text.startsWith('Left aligned paragraph'),
    )
    const end = pageLines(a4.pages[0]).findIndex((line) => line.text.startsWith('numbers.'))
    const ours = pageLines(a4.pages[0]).slice(start, end + 1)
    const refStart = a4Ref.pages[0].lines.findIndex((line) =>
      line.text.startsWith('Left aligned paragraph'),
    )
    const refEnd = a4Ref.pages[0].lines.findIndex((line) => line.text.startsWith('numbers.'))
    const refs = a4Ref.pages[0].lines.slice(refStart, refEnd + 1)
    expect(ours.map((line) => line.text)).toEqual(refs.map((line) => line.text))
  })

  it('keeps inline character styles on their line', () => {
    const bold = findFragment(a4, 'bold')
    const italic = findFragment(a4, 'italic')
    const underline = findFragment(a4, 'underline')
    const strikethrough = findFragment(a4, 'strikethrough')
    expect(bold.bold).toBe(true)
    expect(italic.italic).toBe(true)
    expect(underline.underline).toBe(true)
    expect(strikethrough.strike).toBe(true)
    expect(bold.baselinePt).toBeCloseTo(italic.baselinePt, 2)
    expect(italic.baselinePt).toBeCloseTo(underline.baselinePt, 2)
    expect(underline.baselinePt).toBeCloseTo(strikethrough.baselinePt, 2)
    expect(bold.xPt).toBeLessThan(italic.xPt)
    expect(italic.xPt).toBeLessThan(underline.xPt)
    expect(underline.xPt).toBeLessThan(strikethrough.xPt)
  })

  it('places centred, right-aligned and justified paragraphs like the reference', () => {
    const page1 = pageLines(letter.pages[0])
    const page1Ref = letterRef.pages[0].lines
    for (const prefix of [
      'Centred paragraph in the middle of the page.',
      'Right aligned paragraph in the middle of the page.',
      'Justified paragraph.',
    ]) {
      const ours = page1.find((line) => line.text.startsWith(prefix))!
      const ref = page1Ref.find((line) => line.text.startsWith(prefix))!
      expect(Math.abs(ours.xPt - ref.xPt)).toBeLessThanOrEqual(0.5)
      expect(Math.abs(ours.baselinePt - ref.baselinePt)).toBeLessThanOrEqual(0.5)
    }
    expect(comparePages(letter.pages, letterRef)).toEqual([])
  })

  it('applies spacing before and after paragraphs', () => {
    const lines = pageLines(a4.pages[0])
    const before = lines.find((line) => line.text.startsWith('numbers.'))!
    const after = lines.find((line) => line.text.startsWith('Centred paragraph on one line.'))!
    const refBefore = findRefLine(a4Ref, 'numbers.')
    const refAfter = findRefLine(a4Ref, 'Centred paragraph on one line.')
    const gap = after.baselinePt - before.baselinePt
    const refGap = refAfter.baselinePt - refBefore.baselinePt
    expect(Math.abs(gap - refGap)).toBeLessThanOrEqual(0.5)
  })

  it('applies single, one-and-a-half and exact line spacing', () => {
    const lines = pageLines(a4.pages[0])
    const gapAfterLine = (start: string): number => {
      const index = lines.findIndex((line) => line.text.startsWith(start))
      if (index < 0) throw new Error(`no line starting ${start}`)
      return lines[index + 1].baselinePt - lines[index].baselinePt
    }
    expect(gapAfterLine('fox jumps over the lazy dog while')).toBeCloseTo(14.5, 1)
    expect(gapAfterLine('One and a half line spacing')).toBeCloseTo(20.15, 1)
    expect(gapAfterLine('Exact eighteen point line height')).toBeCloseTo(18, 1)
  })

  it('indents first lines and hanging lines', () => {
    const firstLine = findFragmentStarting(a4, 'First line indented')
    const secondLine = findFragmentStarting(a4, 'layout engine measures every word')
    const firstLineRef = findRefLine(a4Ref, 'First line indented')
    const secondLineRef = findRefLine(a4Ref, 'layout engine measures every word')
    expect(Math.abs(firstLine.xPt - firstLineRef.xPt)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(secondLine.xPt - secondLineRef.xPt)).toBeLessThanOrEqual(0.5)

    const label = findFragment(a4, 'Hanging indent:')
    const labelRef = findRefLine(a4Ref, 'Hanging indent:')
    expect(Math.abs(label.xPt - labelRef.xPt)).toBeLessThanOrEqual(0.5)
    const value = findFragmentStarting(a4, 'the label sits at the margin')
    const valueRef = labelRef.spans[1]
    expect(Math.abs(value.xPt - valueRef.xPt)).toBeLessThanOrEqual(0.5)
    const continuation = findFragmentStarting(a4, 'brown fox jumps over the lazy dog')
    const continuationRef = findRefLine(a4Ref, 'brown fox jumps over the lazy dog')
    expect(Math.abs(continuation.xPt - continuationRef.xPt)).toBeLessThanOrEqual(0.5)
    expect(continuation.xPt).toBeGreaterThan(label.xPt)
  })

  it('aligns text at left, centre and right tab stops', () => {
    for (const start of ['Left tab:', 'Centred:', 'Right:']) {
      const refLine = findRefLine(a4Ref, start)
      const pageNumber = a4Ref.pages.findIndex((page) => page.lines.includes(refLine))
      const ourLines = pageLines(a4.pages[pageNumber])
      const ours = ourLines.find((line) => line.text.startsWith(start))!
      expect(ours).toBeDefined()
      const refParts = refLine.spans
      const ourParts = ours.fragments
      expect(ourParts.length).toBeGreaterThanOrEqual(2)
      expect(Math.abs(ourParts[0].xPt - refParts[0].xPt)).toBeLessThanOrEqual(0.5)
      expect(
        Math.abs(ourParts[ourParts.length - 1].xPt - refParts[refParts.length - 1].xPt),
      ).toBeLessThanOrEqual(0.5)
    }
  })

  it('starts a new page at an explicit break', () => {
    expect(pageIndexOf(a4, 'Ended by an explicit page break.')).toBe(1)
    expect(pageIndexOf(a4, 'This paragraph starts a new page')).toBe(2)
  })

  it('starts a new page before a marked paragraph', () => {
    const page = a4.pages[2]
    const first = pageLines(page)[0]
    expect(
      first.text.startsWith('This paragraph starts a new page because pageBreakBefore is set.'),
    ).toBe(true)
    expect(first.baselinePt).toBeCloseTo(82.7, 1)
  })

  it('moves lines that do not fit onto the next page', () => {
    expect(a4.pages).toHaveLength(5)
    expect(comparePages(a4.pages, a4Ref)).toEqual([])
    const fifthPageFirst = pageLines(a4.pages[4])[0]
    expect(fifthPageFirst.text.startsWith('Filler paragraph 27.')).toBe(true)
    expect(pageLines(a4.pages[3])).toHaveLength(39)
  })
})

function rectsOf(result: LayoutResult, pageIndex: number, color?: string): RectShape[] {
  return result.pages[pageIndex].shapes.filter(
    (shape): shape is RectShape =>
      shape.kind === 'rect' && (color === undefined || shape.color === color),
  )
}

function linesOf(result: LayoutResult, pageIndex: number): LineShape[] {
  return result.pages[pageIndex].shapes.filter((shape): shape is LineShape => shape.kind === 'line')
}

describe('table layout against the reference', () => {
  it('matches the table fixture text and positions', () => {
    expect(comparePages(table.pages, tableRef)).toEqual([])
  })

  it('draws a table after its preceding paragraph', () => {
    const page1 = table.pages[0]
    const before = findFragment(table, 'A simple table follows this paragraph.')
    const header = page1.fragments.find((fragment) => fragment.text === 'Item')!
    const refBefore = findRefLine(tableRef, 'A simple table follows this paragraph.')
    const refHeader = findRefLine(tableRef, 'Item')
    expect(header.baselinePt).toBeGreaterThan(before.baselinePt)
    expect(Math.abs(before.baselinePt - refBefore.baselinePt)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(header.baselinePt - refHeader.baselinePt)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(header.xPt - refHeader.xPt)).toBeLessThanOrEqual(0.5)
  })

  it('gives each column the width the table stores', () => {
    const shading = rectsOf(table, 0, '#d9e2f3')
    expect(shading).toHaveLength(4)
    expect(shading.map((rect) => rect.widthPt)).toEqual([110, 55, 90, 95])
    expect(shading.map((rect) => rect.xPt)).toEqual([71.625, 181.625, 236.625, 326.625])
    expect(shading[0].yPt).toBeCloseTo(94.5, 2)
  })

  it('wraps cell text inside the column width', () => {
    const page = pageLines(table.pages[0])
    const first = page.find((line) => line.text.startsWith('Blue ink cartridge,'))!
    const second = page.find((line) => line.text.startsWith('pack of 10'))!
    const left = 71.625
    const right = left + 110
    for (const line of [first, second]) {
      const cellFragments = line.fragments.filter((fragment) => fragment.xPt < right)
      expect(cellFragments.length).toBeGreaterThan(0)
      for (const fragment of cellFragments) {
        expect(fragment.xPt).toBeGreaterThanOrEqual(left - 0.01)
        expect(fragment.xPt + fragment.widthPt).toBeLessThanOrEqual(right + 0.01)
      }
    }
    expect(second.baselinePt).toBeGreaterThan(first.baselinePt)
  })

  it('offsets cell text by the cell margins', () => {
    const shading = rectsOf(table, 0, '#d9e2f3')
    const item = table.pages[0].fragments.find((fragment) => fragment.text === 'Item')!
    const qty = table.pages[0].fragments.find((fragment) => fragment.text === 'Qty')!
    expect(item.xPt - shading[0].xPt).toBeCloseTo(5.5, 1)
    expect(item.topPt - shading[0].yPt).toBeCloseTo(3.75, 1)
    const second = shading[1]
    const secondRight = second.xPt + second.widthPt
    expect(secondRight - (qty.xPt + qty.widthPt)).toBeCloseTo(5.5, 1)
  })

  it('aligns cell text vertically as the cell requests', () => {
    const page2 = table.pages[1].fragments
    const top = page2.find((fragment) => fragment.text === 'Top aligned')!
    const centre = page2.find((fragment) => fragment.text === 'Centred')!
    const bottom = page2.find((fragment) => fragment.text === 'Bottom aligned')!
    const defaultTop = page2.find((fragment) => fragment.text === 'Default top')!
    expect(defaultTop.baselinePt).toBeCloseTo(top.baselinePt, 2)
    expect(Math.abs(centre.baselinePt - top.baselinePt - 6.75)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(bottom.baselinePt - top.baselinePt - 13.55)).toBeLessThanOrEqual(0.5)
    expect(centre.baselinePt).toBeLessThan(bottom.baselinePt)
  })

  it('draws the background shading of a cell', () => {
    const page1 = rectsOf(table, 0)
    expect(rectsOf(table, 0, '#d9e2f3')).toHaveLength(4)
    const mergedShade = page1.filter((rect) => rect.color === '#fff2cc')
    expect(mergedShade).toHaveLength(1)
    expect(mergedShade[0].heightPt).toBeGreaterThan(50)
    const page2 = rectsOf(table, 1, '#f2f2f2')
    expect(page2).toHaveLength(2)
    expect(page2[0].widthPt).toBeCloseTo(255, 1)
    expect(page2[1].widthPt).toBeCloseTo(95, 1)
  })

  it('draws the borders around and between cells', () => {
    const borders = linesOf(table, 0)
    const outer = borders.find(
      (line) =>
        line.color === '#404040' &&
        Math.abs(line.y1Pt - line.y2Pt) < 0.001 &&
        Math.abs(line.y1Pt - 94.5) < 0.01 &&
        Math.abs(line.x1Pt - 71.625) < 0.01 &&
        Math.abs(line.x2Pt - 181.625) < 0.01,
    )
    expect(outer).toBeDefined()
    expect(outer!.widthPt).toBeCloseTo(0.75, 2)
    const inner = borders.find(
      (line) =>
        line.color === '#808080' &&
        Math.abs(line.x1Pt - line.x2Pt) < 0.001 &&
        Math.abs(line.x1Pt - 181.625) < 0.01 &&
        Math.abs(line.y1Pt - 94.5) < 0.01,
    )
    expect(inner).toBeDefined()
    expect(inner!.widthPt).toBeCloseTo(0.75, 2)
    expect(borders.every((line) => line.color === '#404040' || line.color === '#808080')).toBe(true)
  })

  it('spans a cell across the columns of its grid span', () => {
    const shading = rectsOf(table, 1, '#f2f2f2')
    const subtotal = table.pages[1].fragments.find(
      (fragment) => fragment.text === 'Subtotal for the spring order',
    )!
    const spanRight = shading[0].xPt + shading[0].widthPt
    expect(shading[0].widthPt).toBeCloseTo(255, 1)
    expect(subtotal.xPt).toBeGreaterThan(shading[0].xPt)
    expect(subtotal.xPt + subtotal.widthPt).toBeLessThanOrEqual(spanRight)
    expect(spanRight - (subtotal.xPt + subtotal.widthPt)).toBeCloseTo(5.5, 1)
  })

  it('merges a cell down the rows of its vertical merge', () => {
    const merged = rectsOf(table, 0, '#fff2cc')[0]
    expect(merged.heightPt).toBeCloseTo(72.7, 1)
    const stock = pageLines(table.pages[0]).find((line) => line.text.startsWith('Stock note:'))!
    const shelf = pageLines(table.pages[0]).find((line) => line.text === 'shelf.')!
    expect(stock.baselinePt).toBeGreaterThan(merged.yPt)
    expect(shelf.baselinePt).toBeGreaterThan(stock.baselinePt)
    expect(shelf.baselinePt).toBeLessThan(merged.yPt + merged.heightPt)
  })

  it('makes a row tall enough for its tallest cell', () => {
    const page = pageLines(table.pages[0])
    const blue = page.find((line) => line.text.startsWith('Blue ink cartridge,'))!
    const next = page.find((line) => line.text.startsWith('Foldback clips'))!
    const refBlue = findRefLine(tableRef, 'Blue ink cartridge,')
    const refNext = findRefLine(tableRef, 'Foldback clips')
    expect(Math.abs(next.baselinePt - blue.baselinePt - 43.7)).toBeLessThanOrEqual(0.5)
    expect(
      Math.abs(next.baselinePt - blue.baselinePt - (refNext.baselinePt - refBlue.baselinePt)),
    ).toBeLessThanOrEqual(0.5)
  })

  it('honours a stored row height', () => {
    const page2 = table.pages[1].fragments
    const top = page2.find((fragment) => fragment.text === 'Top aligned')!
    const subtotal = page2.find((fragment) => fragment.text === 'Subtotal for the spring order')!
    const refTop = findRefLine(tableRef, 'Top aligned')
    const refSubtotal = findRefLine(tableRef, 'Subtotal')
    expect(subtotal.baselinePt - top.baselinePt).toBeGreaterThan(29.2)
    expect(
      Math.abs(subtotal.baselinePt - top.baselinePt - (refSubtotal.baselinePt - refTop.baselinePt)),
    ).toBeLessThanOrEqual(0.5)
  })

  it('moves a row that does not fit onto the next page', () => {
    expect(pageIndexOf(table, 'Wipes, screen 100')).toBe(1)
    expect(table.pages[0].fragments.some((fragment) => fragment.text.includes('Wipes'))).toBe(false)
    const page2 = pageLines(table.pages[1]).map((line) => line.text)
    expect(page2.some((text) => text.startsWith('Wipes, screen 100'))).toBe(true)
    expect(page2).toContain('pack')
    expect(page2.some((text) => text.startsWith('Label printer roll'))).toBe(true)
  })

  it('repeats the header row on the next page', () => {
    const first = pageLines(table.pages[1])[0]
    const refFirst = tableRef.pages[1].lines[0]
    expect(first.text).toBe('Item Qty Unit price Total')
    expect(Math.abs(first.baselinePt - refFirst.baselinePt)).toBeLessThanOrEqual(0.5)
    expect(pageLines(table.pages[0]).some((line) => line.text === first.text)).toBe(true)
  })

  it('refuses a table row taller than the page', async () => {
    const bytes = buildDocx({
      body:
        textParagraph('Before') +
        tableXml(
          [
            tableRow(
              [tableCell(textParagraph('Too tall'))],
              '<w:trHeight w:val="30000" w:hRule="atLeast"/>',
            ),
          ],
          { grid: [2000] },
        ),
    })
    await expect(layoutDocument(bytes, fonts)).rejects.toThrow(/taller than the page/)
  })
})

function allLineTexts(result: LayoutResult): string[] {
  return result.pages.flatMap((_, index) => pageLines(result.pages[index]).map((line) => line.text))
}

describe('list layout against the reference', () => {
  it('matches the lists fixture text and positions', () => {
    expect(comparePages(lists.pages, listsRef)).toEqual([])
  })

  it('draws numbered markers before numbered paragraphs', () => {
    const line = pageLines(lists.pages[0]).find((item) =>
      item.text.startsWith('1. Prepare the order'),
    )!
    expect(line).toBeDefined()
    const marker = line.fragments.find((fragment) => fragment.text === '1.')!
    const text = line.fragments.find((fragment) => fragment.text === 'Prepare the order')!
    expect(marker).toBeDefined()
    expect(text).toBeDefined()
    expect(marker.xPt).toBeLessThan(text.xPt)
    expect(marker.baselinePt).toBeCloseTo(text.baselinePt, 2)
  })

  it('draws bullets before bulleted paragraphs', () => {
    const page = pageLines(lists.pages[0])
    const bullet = page.find((line) => line.text === '\u2022 Wireless keyboards')!
    const dashed = page.find((line) => line.text === '\u2013 Compact layout')!
    expect(bullet).toBeDefined()
    expect(dashed).toBeDefined()
    expect(bullet.fragments[0].text).toBe('\u2022')
    expect(dashed.fragments[0].text).toBe('\u2013')
  })

  it('uses decimal, letter and Roman number formats', () => {
    const texts = allLineTexts(lists)
    for (const expected of [
      '3. Starts at three',
      '4. Next is four',
      'A. Upper letter first',
      'B. Upper letter second',
      'C. Upper letter third',
      'i. Lower Roman first',
      'ii. Lower Roman second',
      'iii. Lower Roman third',
      'iv. Lower Roman fourth',
      'I. Upper Roman first',
      'II. Upper Roman second',
    ]) {
      expect(texts).toContain(expected)
    }
  })

  it('uses a multi-level pattern in the marker', () => {
    const texts = allLineTexts(lists)
    expect(texts).toContain('1.a. Confirm the delivery address')
    expect(texts).toContain('1.b. Choose a payment method')
    expect(texts).toContain('2.a. Add a packing slip')
    expect(texts).toContain('2.b. Seal the box')
  })

  it('starts numbering at the stored start value', () => {
    const texts = allLineTexts(lists)
    expect(texts).toContain('3. Starts at three')
    expect(texts).toContain('4. Next is four')
  })

  it('restarts a lower level when a higher level advances', () => {
    const markers = pageLines(lists.pages[0])
      .map((line) => line.text)
      .filter((text) => /^\d\.[a-z]\. /.test(text))
    expect(markers).toEqual([
      '1.a. Confirm the delivery address',
      '1.b. Choose a payment method',
      '2.a. Add a packing slip',
      '2.b. Seal the box',
    ])
  })

  it('aligns list markers and text at the stored list indent', () => {
    const line = pageLines(lists.pages[0]).find((item) =>
      item.text.startsWith('1. Prepare the order'),
    )!
    const marker = line.fragments.find((fragment) => fragment.text === '1.')!
    const text = line.fragments.find((fragment) => fragment.text === 'Prepare the order')!
    expect(Math.abs(marker.xPt - 90.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(text.xPt - 108.1)).toBeLessThanOrEqual(0.5)
  })

  it('aligns wrapped list lines with the text after the marker', () => {
    const page = pageLines(lists.pages[0])
    const first = page.find((line) => line.text.startsWith('\u2022 Ergonomic vertical mice'))!
    const wrapped = page.find((line) => line.text === 'weeks on one charge')!
    const text = first.fragments.find((fragment) => fragment.text.startsWith('Ergonomic'))!
    expect(Math.abs(wrapped.xPt - text.xPt)).toBeLessThanOrEqual(0.1)
    expect(wrapped.baselinePt).toBeGreaterThan(first.baselinePt)
  })

  it('draws nested levels with their own marker and indent', () => {
    const page = pageLines(lists.pages[0])
    const level0 = page.find((line) => line.text === '\u2022 Wireless keyboards')!
    const level1 = page.find((line) => line.text === '\u2013 Compact layout')!
    const level0Text = level0.fragments.find((fragment) => fragment.text === 'Wireless keyboards')!
    const level1Text = level1.fragments.find((fragment) => fragment.text === 'Compact layout')!
    expect(Math.abs(level0.fragments[0].xPt - 90.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(level0Text.xPt - 108.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(level1.fragments[0].xPt - 126.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(level1Text.xPt - 144.1)).toBeLessThanOrEqual(0.5)
    expect(level1.fragments[0].xPt).toBeGreaterThan(level0.fragments[0].xPt)
  })

  it('continues numbering through successive paragraphs of a list', () => {
    const texts = allLineTexts(lists)
    expect(texts).toContain('1. Prepare the order')
    expect(texts).toContain('2. Pack the parcel')
    expect(texts).toContain('1. First list item one')
    expect(texts).toContain('2. First list item two')
  })

  it('continues numbering when a list crosses a page break', () => {
    expect(lists.pages).toHaveLength(2)
    expect(allLineTexts({ ...lists, pages: [lists.pages[0]] })).toContain('I. Upper Roman first')
    expect(pageLines(lists.pages[1])[0].text).toBe('II. Upper Roman second')
    expect(Math.abs(pageLines(lists.pages[1])[0].baselinePt - 82.7)).toBeLessThanOrEqual(0.5)
  })

  it('keeps separate numbered lists independent', () => {
    const texts = pageLines(lists.pages[0]).map((line) => line.text)
    expect(texts).toContain('1. First list item one')
    expect(texts).toContain('2. First list item two')
    expect(texts).toContain('1. Second list item one')
    expect(texts).toContain('2. Second list item two')
  })

  it('restarts numbering at a stored starting override', () => {
    const texts = pageLines(lists.pages[1]).map((line) => line.text)
    expect(texts).toContain('5. Override starts at five')
    expect(texts).toContain('6. Override continues at six')
  })

  it('draws a list inside a table cell', async () => {
    const numberingXml = listNumberingXml({
      abstracts: [{ id: 0, levels: [{ format: 'decimal', text: '%1.', left: 720, hanging: 360 }] }],
      nums: [{ id: 1, abstractId: 0 }],
    })
    const body = tableXml(
      [
        tableRow([
          tableCell(
            listParagraph('Cell one', { numId: 1 }) + listParagraph('Cell two', { numId: 1 }),
          ),
        ]),
      ],
      { grid: [4000] },
    )
    const result = await layoutDocument(buildDocx({ body, numberingXml }), fonts)
    expect(result.notices).toEqual([])
    const texts = result.pages[0].fragments.map((fragment) => fragment.text)
    expect(texts).toContain('1.')
    expect(texts).toContain('Cell one')
    expect(texts).toContain('2.')
    expect(texts).toContain('Cell two')
  })

  it('lets a direct paragraph indent win over the list level indent', async () => {
    const numberingXml = listNumberingXml({
      abstracts: [{ id: 0, levels: [{ format: 'decimal', text: '%1.', left: 720, hanging: 360 }] }],
      nums: [{ id: 1, abstractId: 0 }],
    })
    const body = listParagraph('Direct indent', {
      numId: 1,
      pPr: '<w:ind w:left="1440" w:hanging="720"/>',
    })
    const result = await layoutDocument(buildDocx({ body, numberingXml }), fonts)
    const marker = result.pages[0].fragments.find((fragment) => fragment.text === '1.')!
    const text = result.pages[0].fragments.find((fragment) => fragment.text === 'Direct indent')!
    expect(marker.xPt).toBeCloseTo(72 + 36, 1)
    expect(text.xPt).toBeCloseTo(72 + 72, 1)
  })

  it('draws an unsupported list paragraph without a marker and reports it', async () => {
    const body = listParagraph('Missing numbering', { numId: 7 })
    const result = await layoutDocument(buildDocx({ body }), fonts)
    expect(result.notices.map((notice) => notice.text)).toContain('Skipped content: 1 list.')
    const text = result.pages[0].fragments.map((fragment) => fragment.text)
    expect(text).toEqual(['Missing numbering'])
  })
})

describe('header, footer and page field layout against the reference', () => {
  it('matches the header-footer fixture text and positions', () => {
    expect(comparePages(headerFooter.pages, headerFooterRef)).toEqual([])
  })

  it('draws the default header on every page', () => {
    expect(headerFooter.pages).toHaveLength(3)
    headerFooter.pages.forEach((page, index) => {
      const header = pageLines(page).find((line) => line.text === 'Quarterly report')!
      const refHeader = headerFooterRef.pages[index].lines[0]
      expect(header).toBeDefined()
      expect(Math.abs(header.baselinePt - refHeader.baselinePt)).toBeLessThanOrEqual(0.5)
      expect(Math.abs(header.xPt - refHeader.xPt)).toBeLessThanOrEqual(0.5)
    })
  })

  it('draws the default footer on every page', () => {
    expect(headerFooter.pages).toHaveLength(3)
    headerFooter.pages.forEach((page, index) => {
      const lines = pageLines(page)
      const footer = lines[lines.length - 1]
      const refFooter = headerFooterRef.pages[index].lines.at(-1)!
      expect(footer.text).toBe(`Page ${index + 1} of 3`)
      expect(Math.abs(footer.baselinePt - refFooter.baselinePt)).toBeLessThanOrEqual(0.5)
      expect(Math.abs(footer.xPt - refFooter.xPt)).toBeLessThanOrEqual(0.5)
    })
  })

  it('places the header and footer at the stored distances', async () => {
    const header = pageLines(headerFooter.pages[0]).find(
      (line) => line.text === 'Quarterly report',
    )!
    const footer = pageLines(headerFooter.pages[0]).at(-1)!
    expect(Math.abs(header.baselinePt - 39.05)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(footer.baselinePt - 787.65)).toBeLessThanOrEqual(0.5)

    const footerPart = headerFooterXml(
      'footer',
      `<w:p><w:pPr><w:jc w:val="right"/></w:pPr>${textRun('Page ')}${simpleField('PAGE', '1')}${textRun(' of ')}${simpleField('NUMPAGES', '1')}</w:p>`,
    )
    const headerPart = headerFooterXml(
      'header',
      textParagraph('Custom places', '<w:jc w:val="center"/>'),
    )
    const result = await layoutDocument(
      buildDocx({
        body: textParagraph('Body'),
        headerXml: headerPart,
        footerXml: footerPart,
        headerDistanceTwips: 400,
        footerDistanceTwips: 1000,
      }),
      fonts,
    )
    const lines = pageLines(result.pages[0])
    const placedHeader = lines.find((line) => line.text === 'Custom places')!
    const placedFooter = lines.find((line) => line.text === 'Page 1 of 1')!
    expect(Math.abs(placedHeader.baselinePt - 30.7)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(placedFooter.baselinePt - 780.1)).toBeLessThanOrEqual(0.5)
  })

  it('keeps header and footer alignment and formatting', () => {
    const page = headerFooter.pages[0]
    const headerLine = pageLines(page).find((line) => line.text === 'Quarterly report')!
    const footerLine = pageLines(page).at(-1)!
    const headerText = headerLine.fragments[0]
    expect(headerText.bold).toBe(true)
    expect(Math.abs(headerText.xPt - 260.05)).toBeLessThanOrEqual(0.5)
    expect(footerLine.text).toBe('Page 1 of 3')
    expect(Math.abs(footerLine.xPt - 474.2)).toBeLessThanOrEqual(0.5)
  })

  it('resolves a PAGE field for each page', () => {
    headerFooter.pages.forEach((page, index) => {
      const footer = pageLines(page).at(-1)!
      expect(footer.text).toBe(`Page ${index + 1} of 3`)
    })
  })

  it('resolves a NUMPAGES field to the final page count', async () => {
    headerFooter.pages.forEach((page) => {
      expect(pageLines(page).at(-1)!.text).toContain('of 3')
    })
    const footerPart = headerFooterXml(
      'footer',
      `<w:p><w:pPr><w:jc w:val="right"/></w:pPr>${textRun('Page ')}${simpleField('PAGE', '1')}${textRun(' of ')}${simpleField('NUMPAGES', '9')}</w:p>`,
    )
    const body =
      '<w:p><w:r><w:t>First page</w:t><w:br w:type="page"/><w:t>Second page</w:t></w:r></w:p>'
    const result = await layoutDocument(buildDocx({ body, footerXml: footerPart }), fonts)
    expect(result.pages).toHaveLength(2)
    expect(pageLines(result.pages[0]).at(-1)!.text).toBe('Page 1 of 2')
    expect(pageLines(result.pages[1]).at(-1)!.text).toBe('Page 2 of 2')
    expect(pageLines(result.pages[0]).map((line) => line.text)).not.toContain('Page 1 of 9')
  })

  it('resolves simple and complex field encodings', async () => {
    const fixtureFooter = pageLines(headerFooter.pages[0]).at(-1)!
    expect(fixtureFooter.text).toBe('Page 1 of 3')
    const footerPart = headerFooterXml(
      'footer',
      `<w:p><w:pPr><w:jc w:val="center"/></w:pPr>${textRun('Page ')}${simpleField('PAGE', '9')}${textRun(' of ')}${complexField('NUMPAGES', '9')}</w:p>`,
    )
    const body = '<w:p><w:r><w:t>First</w:t><w:br w:type="page"/><w:t>Second</w:t></w:r></w:p>'
    const result = await layoutDocument(buildDocx({ body, footerXml: footerPart }), fonts)
    expect(result.notices).toEqual([])
    expect(pageLines(result.pages[0]).at(-1)!.text).toBe('Page 1 of 2')
    expect(pageLines(result.pages[1]).at(-1)!.text).toBe('Page 2 of 2')
  })
})

describe('docx header and footer picture layout against the reference', () => {
  it('keeps layout unchanged around header and footer pictures', () => {
    expect(headerFooterImages.pages).toHaveLength(2)
    expect(headerFooterImages.notices).toEqual([])
    expect(comparePages(headerFooterImages.pages, headerFooterImagesRef)).toEqual([])
    expect(compareImages(headerFooterImages.pages, headerFooterImagesRef)).toEqual([])
    for (const [index, page] of headerFooterImages.pages.entries()) {
      expect(page.images).toHaveLength(3)
      const lines = pageLines(page)
      expect(lines.map((line) => line.text)).toEqual([
        'Header logo end',
        index === 0 ? 'First page body text.' : 'Second page body text.',
        `Footer page ${index + 1} of 2`,
      ])
    }
  })

  it('repeats header and footer pictures with their stories', () => {
    for (const page of headerFooterImages.pages) {
      expect(page.images.map((image) => image.alt)).toEqual([
        'Header logo',
        'Footer logo',
        'Footer badge',
      ])
      const bounds = [
        [296.4, 35.35],
        [56.7, 699.95],
        [483.3, 699.95],
      ]
      for (const [index, [xPt, topPt]] of bounds.entries()) {
        expect(Math.abs(page.images[index].xPt - xPt)).toBeLessThanOrEqual(0.5)
        expect(Math.abs(page.images[index].topPt - topPt)).toBeLessThanOrEqual(0.5)
        expect(page.images[index].widthPt).toBeCloseTo(56.7, 1)
        expect(page.images[index].heightPt).toBeCloseTo(28.35, 1)
      }
    }
  })
})

describe('docx picture flips layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const imageOf = (alt: string) => pictureFlips.pages[0].images.find((image) => image.alt === alt)!
  const lines = () => pageLines(pictureFlips.pages[0])
  const line = (text: string) => lines().find((candidate) => candidate.text === text)!

  it('draws .docx inline pictures with horizontal and vertical flips', () => {
    expect(pictureFlips.pages).toHaveLength(1)
    expect(pictureFlips.notices).toEqual([])
    const horizontal = imageOf('Inline flip horizontal')
    expect(horizontal).toMatchObject({ flipH: true })
    expect(horizontal.flipV).toBeUndefined()
    expectNear(horizontal.xPt, 120.9)
    expectNear(horizontal.topPt, 98.0)
    expectNear(horizontal.widthPt, 108)
    expectNear(horizontal.heightPt, 54)
    const vertical = imageOf('Inline flip vertical')
    expect(vertical).toMatchObject({ flipV: true })
    expect(vertical.flipH).toBeUndefined()
    expectNear(vertical.xPt, 108.6)
    expectNear(vertical.topPt, 163.8)
    expectNear(vertical.widthPt, 72)
    expectNear(vertical.heightPt, 36)
    const both = imageOf('Inline flip both')
    expect(both).toMatchObject({ flipH: true, flipV: true })
    expectNear(both.xPt, 95.7)
    expectNear(both.topPt, 211.65)
    const plain = imageOf('Inline unflipped')
    expect(plain.flipH).toBeUndefined()
    expect(plain.flipV).toBeUndefined()
    expectNear(plain.xPt, 96.25)
    expectNear(plain.topPt, 259.5)
  })

  it('draws .docx anchored and story pictures with flips', () => {
    const anchored = imageOf('Anchored flip horizontal')
    expect(anchored).toMatchObject({ flipH: true })
    expect(anchored.flipV).toBeUndefined()
    expectNear(anchored.xPt, 72.0)
    expectNear(anchored.topPt, 71.95)
    expectNear(anchored.widthPt, 144)
    expectNear(anchored.heightPt, 72)
    const header = imageOf('Header flip vertical')
    expect(header).toMatchObject({ flipV: true })
    expectNear(header.xPt, 107.15)
    expectNear(header.topPt, 35.35)
    expectNear(header.widthPt, 56.7)
    expectNear(header.heightPt, 28.35)
    const footer = imageOf('Footer flip horizontal')
    expect(footer).toMatchObject({ flipH: true })
    expectNear(footer.xPt, 104.1)
    expectNear(footer.topPt, 716.45)
    expectNear(footer.widthPt, 56.7)
    expectNear(footer.heightPt, 28.35)
  })

  it('keeps .docx layout unchanged around flipped pictures', () => {
    expect(comparePages(pictureFlips.pages, pictureFlipsRef)).toEqual([])
    expect(compareImages(pictureFlips.pages, pictureFlipsRef)).toEqual([])
    const all = lines()
    expect(all).toHaveLength(9)
    expect(all.map((candidate) => candidate.text)).toEqual(
      pictureFlipsRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
    expectNear(line('Header end').xPt, 72.1)
    expectNear(line('Header end').baselinePt, 63.8)
    expectNear(line('Before flipped pictures.').baselinePt, 86.25)
    expectNear(line('After flipped pictures.').baselinePt, 340.55)
    expectNear(line('Footer end').baselinePt, 744.85)
  })
})

describe('docx picture crops and rotations layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const imageByAlt = (page: LayoutResult['pages'][number], alt: string) => {
    const image = page.images.find((candidate) => candidate.alt === alt)
    if (!image) throw new Error(`missing image ${alt}`)
    return image
  }

  it('draws .docx inline pictures with stored crops and rotations', () => {
    expect(pictureCropsRotations.notices).toEqual([])
    const page = pictureCropsRotations.pages[0]
    const horizontal = imageByAlt(page, 'Inline horizontal crop')
    expect(horizontal).toMatchObject({
      crop: { left: 0.25, right: 0.25, top: 0, bottom: 0 },
    })
    expect(horizontal.rotation).toBeUndefined()
    expectNear(horizontal.xPt, 92.25)
    expectNear(horizontal.topPt, 126.4)
    expectNear(horizontal.widthPt, 216.3)
    expectNear(horizontal.heightPt, 54)
    const vertical = imageByAlt(page, 'Inline vertical crop')
    expect(vertical).toMatchObject({
      crop: { left: 0, right: 0, top: 0.25, bottom: 0.25 },
    })
    expectNear(vertical.xPt, 134.1)
    expectNear(vertical.topPt, 165.1)
    expectNear(vertical.widthPt, 108)
    expectNear(vertical.heightPt, 108.2)
    const rotated = imageByAlt(page, 'Inline rotated')
    expect(rotated).toMatchObject({ rotation: 90 })
    expect(rotated.crop).toBeUndefined()
    expectNear(rotated.xPt, 113.1)
    expectNear(rotated.topPt, 258)
    expectNear(rotated.widthPt, 54)
    expectNear(rotated.heightPt, 108)
    const cropRotated = imageByAlt(page, 'Inline cropped rotated')
    expect(cropRotated).toMatchObject({
      rotation: 90,
      crop: { left: 0, right: 0.25, top: 0, bottom: 0 },
    })
    expectNear(cropRotated.xPt, 151.8)
    expectNear(cropRotated.topPt, 377.9)
    expectNear(cropRotated.widthPt, 72.05)
    expectNear(cropRotated.heightPt, 108)
  })

  it('draws .docx anchored pictures with stored crops and rotations', () => {
    const page = pictureCropsRotations.pages[1]
    const behind = imageByAlt(page, 'Anchored behind crop')
    expect(behind).toMatchObject({
      crop: { left: 0.25, right: 0.25, top: 0, bottom: 0 },
    })
    expect(behind.rotation).toBeUndefined()
    expect(behind.front).toBeUndefined()
    expectNear(behind.xPt, 17.85)
    expectNear(behind.topPt, 71.95)
    expectNear(behind.widthPt, 216.3)
    expectNear(behind.heightPt, 54)
    const front = imageByAlt(page, 'Anchored front crop')
    expect(front).toMatchObject({
      front: true,
      crop: { left: 0, right: 0, top: 0.25, bottom: 0.25 },
    })
    expectNear(front.xPt, 432)
    expectNear(front.topPt, 114.55)
    expectNear(front.widthPt, 108)
    expectNear(front.heightPt, 108.3)
    const rotated = imageByAlt(page, 'Anchored rotated')
    expect(rotated).toMatchObject({ rotation: 90, front: true })
    expect(rotated.crop).toBeUndefined()
    expectNear(rotated.xPt, 263.2)
    expectNear(rotated.topPt, 44.95)
    expectNear(rotated.widthPt, 54)
    expectNear(rotated.heightPt, 108)
    const wrapped = imageByAlt(page, 'Anchored wrapped crop rotation')
    expect(wrapped).toMatchObject({
      rotation: 90,
      front: true,
      crop: { left: 0, right: 0.25, top: 0, bottom: 0 },
    })
    expectNear(wrapped.xPt, 72)
    expectNear(wrapped.topPt, 193.45)
    expectNear(wrapped.widthPt, 72.05)
    expectNear(wrapped.heightPt, 108)
    const wrappedLine = pageLines(page).find((line) => line.text.startsWith('line beside'))!
    expect(wrappedLine.text.startsWith('line beside')).toBe(true)
    expectNear(wrappedLine.xPt, 153.25)
  })

  it('draws .docx header and footer pictures with stored crops and rotations', () => {
    for (const [index, page] of pictureCropsRotations.pages.entries()) {
      const header = imageByAlt(page, 'Header rotated')
      expect(header).toMatchObject({
        rotation: 90,
        crop: { left: 0.25, right: 0.25, top: 0, bottom: 0 },
      })
      expectNear(header.xPt, 303.35)
      expectNear(header.topPt, 35.4)
      expectNear(header.widthPt, 56.85)
      expectNear(header.heightPt, 56.7)
      const footer = imageByAlt(page, 'Footer rotated')
      expect(footer).toMatchObject({
        rotation: 90,
        crop: { left: 0.25, right: 0.25, top: 0, bottom: 0 },
      })
      expectNear(footer.xPt, 425.15)
      expectNear(footer.topPt, 685.75)
      expectNear(footer.widthPt, 56.75)
      expectNear(footer.heightPt, 56.7)
      const lines = pageLines(page)
      expect(lines[0].text).toBe('Header rotated end')
      expect(lines[lines.length - 1].text).toBe(`Footer page ${index + 1} of 2`)
    }
  })

  it('keeps .docx page layout unchanged around cropped and rotated pictures', () => {
    expect(pictureCropsRotations.pages).toHaveLength(2)
    expect(pictureCropsRotations.notices).toEqual([])
    expect(comparePages(pictureCropsRotations.pages, pictureCropsRotationsRef)).toEqual([])
    expect(compareImages(pictureCropsRotations.pages, pictureCropsRotationsRef)).toEqual([])
    expect(pictureCropsRotations.pages.map((page) => page.images.length)).toEqual([6, 6])
  })
})

describe('docx stored-result fields layout against the reference', () => {
  it('draws .docx body stored-result fields with stored result text', () => {
    expect(storedResultFields.notices).toEqual([])
    const page1 = pageLines(storedResultFields.pages[0])
    const page2 = pageLines(storedResultFields.pages[1])
    expect(page1.filter((line) => line.text.startsWith('Body')).map((line) => line.text)).toEqual([
      'Body merge: Acme Corp / Fixture User',
      'Body variables: North / Embedded result / Control result',
      'Body text fields: Quoted result / Yes',
      'Body form field: Form value',
    ])
    const mergeLine = page1.find((line) => line.text.startsWith('Body merge'))!
    expect(mergeLine.baselinePt).toBeCloseTo(82.7, 0)
    expect(mergeLine.text).toContain('Acme Corp')
    expect(page2.map((line) => line.text)).toContain(
      'Second page field: Fixture Report / stored-result-fields.docx',
    )
    expect(page2.map((line) => line.text)).toContain('Second page number: 2 of 2')
  })

  it('draws .docx header and footer stored-result fields with stored result text', () => {
    for (const page of storedResultFields.pages) {
      const lines = pageLines(page)
      const header = lines[0]
      expect(header.text).toBe('Header field: Fixture Report / Fixture Author')
      expect(header.baselinePt).toBeCloseTo(46.1, 0)
      const footer = lines[lines.length - 1]
      expect(footer.text).toMatch(/^Footer field: North - Page \d of 2$/)
      expect(footer.baselinePt).toBeCloseTo(744.85, 0)
    }
  })

  it('keeps .docx story page fields dynamic with stored-result fields', () => {
    expect(
      storedResultFields.pages.map((page) => {
        const lines = pageLines(page)
        return lines[lines.length - 1].text
      }),
    ).toEqual(['Footer field: North - Page 1 of 2', 'Footer field: North - Page 2 of 2'])
    expect(storedResultFields.pages.map((page) => pageLines(page)[0].text)).toEqual([
      'Header field: Fixture Report / Fixture Author',
      'Header field: Fixture Report / Fixture Author',
    ])
  })

  it('keeps .docx page layout unchanged around stored-result fields', () => {
    expect(storedResultFields.pages).toHaveLength(2)
    expect(storedResultFields.notices).toEqual([])
    expect(comparePages(storedResultFields.pages, storedResultFieldsRef)).toEqual([])
    expect(
      storedResultFields.pages.map((page) => pageLines(page).map((line) => line.text)),
    ).toEqual(storedResultFieldsRef.pages.map((page) => page.lines.map((line) => line.text)))
  })
})

describe('docx run highlights layout against the reference', () => {
  const lines = () => pageLines(runHighlights.pages[0])
  const line = (text: string) => lines().find((candidate) => candidate.text === text)!

  it('draws .docx highlighted runs with stored background colours', () => {
    expect(runHighlights.pages).toHaveLength(1)
    expect(runHighlights.notices).toEqual([])
    const body = line('Body: Yellow body plain Green body.')
    expect(body.fragments.map((fragment) => fragment.text)).toEqual([
      'Body: ',
      'Yellow body',
      ' plain ',
      'Green body',
      '.',
    ])
    expect(body.fragments[0].highlight).toBeUndefined()
    expect(body.fragments[1].highlight).toBe('#ffff00')
    expect(body.fragments[2].highlight).toBeUndefined()
    expect(body.fragments[3].highlight).toBe('#00ff00')
  })

  it('applies .docx highlights in table cells and headers or footers', () => {
    const cell = line('Cell: Cyan cell.')
    expect(cell.fragments.map((fragment) => fragment.text)).toEqual(['Cell: ', 'Cyan cell', '.'])
    expect(cell.fragments[1].highlight).toBe('#00ffff')
    const header = lines()[0]
    expect(header.text).toBe('Header: Magenta head.')
    expect(header.fragments.find((fragment) => fragment.text === 'Magenta head')).toMatchObject({
      highlight: '#ff00ff',
    })
    const footer = lines()[lines().length - 1]
    expect(footer.text).toBe('Footer: Blue foot.')
    expect(footer.fragments.find((fragment) => fragment.text === 'Blue foot')).toMatchObject({
      highlight: '#0000ff',
    })
  })

  it('keeps .docx layout unchanged around highlighted runs', () => {
    expect(runHighlights.pages).toHaveLength(1)
    expect(runHighlights.notices).toEqual([])
    expect(comparePages(runHighlights.pages, runHighlightsRef)).toEqual([])
    expect(lines().map((candidate) => candidate.text)).toEqual(
      runHighlightsRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
  })
})

describe('docx run shading layout against the reference', () => {
  const lines = () => pageLines(runShading.pages[0])
  const line = (text: string) => lines().find((candidate) => candidate.text === text)!

  it('draws .docx shaded runs with stored fill backgrounds', () => {
    expect(runShading.pages).toHaveLength(1)
    expect(runShading.notices).toEqual([])
    const body = line('Body: Cream body plain Blue body.')
    expect(body.fragments.map((fragment) => fragment.text)).toEqual([
      'Body: ',
      'Cream body',
      ' plain ',
      'Blue body',
      '.',
    ])
    expect(body.fragments[0].highlight).toBeUndefined()
    expect(body.fragments[1].highlight).toBe('#fff2cc')
    expect(body.fragments[2].highlight).toBeUndefined()
    expect(body.fragments[3].highlight).toBe('#d9e2f3')
  })

  it('applies .docx run shading in table cells and headers or footers', () => {
    const cell = line('Cell: Green cell.')
    expect(cell.fragments.find((fragment) => fragment.text === 'Green cell')).toMatchObject({
      highlight: '#e2efda',
    })
    const header = lines()[0]
    expect(header.text).toBe('Header: Peach head.')
    expect(header.fragments.find((fragment) => fragment.text === 'Peach head')).toMatchObject({
      highlight: '#fce4d6',
    })
    const footer = lines()[lines().length - 1]
    expect(footer.text).toBe('Footer: Lavender foot.')
    expect(footer.fragments.find((fragment) => fragment.text === 'Lavender foot')).toMatchObject({
      highlight: '#ede7f6',
    })
  })

  it('keeps .docx layout unchanged around shaded runs', () => {
    expect(runShading.pages).toHaveLength(1)
    expect(runShading.notices).toEqual([])
    expect(comparePages(runShading.pages, runShadingRef)).toEqual([])
    expect(lines().map((candidate) => candidate.text)).toEqual(
      runShadingRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
  })
})

describe('docx all-caps run layout against the reference', () => {
  const lines = () => pageLines(runCaps.pages[0])
  const line = (text: string) => lines().find((candidate) => candidate.text === text)!
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('draws .docx all-caps body runs in uppercase', () => {
    expect(runCaps.pages).toHaveLength(1)
    expect(runCaps.notices).toEqual([])
    const body = line('Body: MIXED CASE BODY plain ITALIC CAPPED TEXT.')
    expect(body.fragments.map((fragment) => fragment.text)).toEqual([
      'Body: ',
      'MIXED CASE BODY',
      ' plain ',
      'ITALIC CAPPED TEXT',
      '.',
    ])
    expectNear(body.fragments[1].xPt, 100.05)
    expect(body.fragments[1]).toMatchObject({ bold: true, italic: false })
    expect(body.fragments[3]).toMatchObject({ bold: false, italic: true })
  })

  it('applies .docx all-caps formatting in table cells and headers or footers', () => {
    const header = lines()[0]
    expect(header.text).toBe('Header: HEADER MIXED.')
    expect(header.fragments.map((fragment) => fragment.text)).toEqual([
      'Header: ',
      'HEADER MIXED',
      '.',
    ])
    const cell = line('Cell: CAPPED CELL.')
    expect(cell.fragments.map((fragment) => fragment.text)).toEqual(['Cell: ', 'CAPPED CELL', '.'])
    const footer = lines()[lines().length - 1]
    expect(footer.text).toBe('Footer: FOOTER MIXED.')
    expect(footer.fragments.map((fragment) => fragment.text)).toEqual([
      'Footer: ',
      'FOOTER MIXED',
      '.',
    ])
  })

  it('wraps .docx all-caps text at reference line breaks', () => {
    const wrapped = lines().filter(
      (candidate) =>
        candidate.text.startsWith('CAPPED TEXT WRAPS') ||
        candidate.text.startsWith('MATCH THE REFERENCE'),
    )
    expect(wrapped).toHaveLength(2)
    expect(wrapped.map((candidate) => candidate.text)).toEqual(
      runCapsRef.pages[0].lines.slice(3, 5).map((referenceLine) => referenceLine.text),
    )
    expectNear(wrapped[0].xPt, 72.1)
    expectNear(wrapped[1].xPt, 72.1)
  })

  it('keeps .docx layout unchanged around all-caps runs', () => {
    expect(runCaps.pages).toHaveLength(1)
    expect(runCaps.notices).toEqual([])
    expect(comparePages(runCaps.pages, runCapsRef)).toEqual([])
    expect(lines().map((candidate) => candidate.text)).toEqual(
      runCapsRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
  })

  it('draws builder .docx all-caps runs with formatting', async () => {
    const body =
      '<w:p><w:r><w:rPr><w:caps/><w:b/>' +
      '<w:highlight w:val="yellow"/></w:rPr><w:t>Mixed case</w:t></w:r>' +
      '<w:r><w:t xml:space="preserve"> plain</w:t></w:r></w:p>'
    const result = await layoutDocument(buildDocx({ body }), fonts)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments.find((fragment) => fragment.text === 'MIXED CASE')).toMatchObject({
      bold: true,
      highlight: '#ffff00',
    })
    expect(fragments.find((fragment) => fragment.text === ' plain')).toMatchObject({
      bold: false,
    })
  })
})

describe('docx double underlines layout against the reference', () => {
  const lines = () => pageLines(doubleUnderlines.pages[0])
  const line = (text: string) => lines().find((candidate) => candidate.text === text)!
  const fragment = (lineText: string, text: string) =>
    line(lineText).fragments.find((candidate) => candidate.text === text)!

  it('draws .docx double-underlined body runs with double underlines', () => {
    expect(doubleUnderlines.pages).toHaveLength(1)
    expect(doubleUnderlines.notices).toEqual([])
    const body = line(
      'Body: Double body single Single line bold Bold red highlight Yellow highlight.',
    )
    expect(body.fragments.map((entry) => entry.text)).toEqual([
      'Body: ',
      'Double body',
      ' single ',
      'Single line',
      ' bold ',
      'Bold red',
      ' highlight ',
      'Yellow highlight',
      '.',
    ])
    expect(body.fragments[1]).toMatchObject({ underline: true, underlineStyle: 'double' })
    expect(body.fragments[3]).toMatchObject({ underline: true })
    expect(body.fragments[3].underlineStyle).toBeUndefined()
  })

  it('applies .docx double underlines in table cells and headers or footers', () => {
    expect(fragment('Cell: Double cell.', 'Double cell')).toMatchObject({
      underline: true,
      underlineStyle: 'double',
    })
    expect(fragment('Header: Double header.', 'Double header')).toMatchObject({
      underline: true,
      underlineStyle: 'double',
    })
    expect(fragment('Footer: Double footer.', 'Double footer')).toMatchObject({
      underline: true,
      underlineStyle: 'double',
    })
  })

  it('preserves surrounding .docx formatting around double-underlined runs', () => {
    const bodyText =
      'Body: Double body single Single line bold Bold red highlight Yellow highlight.'
    expect(fragment(bodyText, 'Bold red')).toMatchObject({
      bold: true,
      italic: true,
      color: '#c00000',
      underline: false,
    })
    expect(fragment(bodyText, 'Yellow highlight')).toMatchObject({
      highlight: '#ffff00',
      underline: false,
    })
    expect(fragment(bodyText, 'Double body')).toMatchObject({
      bold: false,
      italic: false,
      underline: true,
      underlineStyle: 'double',
    })
  })

  it('keeps .docx layout unchanged around double-underlined runs', () => {
    expect(doubleUnderlines.pages).toHaveLength(1)
    expect(doubleUnderlines.notices).toEqual([])
    expect(comparePages(doubleUnderlines.pages, doubleUnderlinesRef)).toEqual([])
    expect(lines().map((candidate) => candidate.text)).toEqual(
      doubleUnderlinesRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
  })

  it('draws builder .docx double-underlined runs', async () => {
    const body =
      '<w:p><w:r><w:rPr><w:u w:val="double"/></w:rPr><w:t>Double</w:t></w:r>' +
      '<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t xml:space="preserve"> Single</w:t></w:r></w:p>'
    const result = await layoutDocument(buildDocx({ body }), fonts)
    expect(result.notices).toEqual([])
    expect(result.pages[0].fragments.find((entry) => entry.text === 'Double')).toMatchObject({
      underline: true,
      underlineStyle: 'double',
    })
    const single = result.pages[0].fragments.find((entry) => entry.text === ' Single')
    expect(single).toMatchObject({ underline: true })
    expect(single?.underlineStyle).toBeUndefined()
  })
})

describe('docx double strikethrough layout against the reference', () => {
  const lines = () => pageLines(doubleStrikethrough.pages[0])
  const bodyLine = () => lines().find((candidate) => candidate.text.startsWith('Body:'))!
  const bodyFragment = (text: string) =>
    bodyLine().fragments.find((candidate) => candidate.text === text)!
  const fragment = (lineText: string, text: string) =>
    lines()
      .find((candidate) => candidate.text === lineText)!
      .fragments.find((candidate) => candidate.text === text)!

  it('draws .docx double-struck body runs with double strike-through', () => {
    expect(doubleStrikethrough.pages).toHaveLength(1)
    expect(doubleStrikethrough.notices).toEqual([])
    expect(bodyFragment('Double body')).toMatchObject({
      strike: true,
      strikeStyle: 'double',
    })
    expect(bodyFragment('Single strike')).toMatchObject({ strike: true })
    expect(bodyFragment('Single strike').strikeStyle).toBeUndefined()
  })

  it('applies .docx double strike-through in table cells and headers or footers', () => {
    expect(fragment('Cell: Double cell.', 'Double cell')).toMatchObject({
      strike: true,
      strikeStyle: 'double',
    })
    expect(fragment('Header: Double header.', 'Double header')).toMatchObject({
      strike: true,
      strikeStyle: 'double',
    })
    expect(fragment('Footer: Double footer.', 'Double footer')).toMatchObject({
      strike: true,
      strikeStyle: 'double',
    })
  })

  it('preserves surrounding .docx formatting around double-struck runs', () => {
    expect(bodyFragment('Bold red')).toMatchObject({
      bold: true,
      italic: true,
      color: '#c00000',
      strike: false,
    })
    expect(bodyFragment('Yellow highlight')).toMatchObject({
      highlight: '#ffff00',
      strike: false,
    })
    expect(bodyFragment('Single under')).toMatchObject({
      underline: true,
      strike: false,
    })
    expect(bodyFragment('Double body')).toMatchObject({
      bold: false,
      italic: false,
      underline: false,
      strike: true,
      strikeStyle: 'double',
    })
  })

  it('keeps .docx layout unchanged around double-struck runs', () => {
    expect(doubleStrikethrough.pages).toHaveLength(1)
    expect(doubleStrikethrough.notices).toEqual([])
    expect(comparePages(doubleStrikethrough.pages, doubleStrikethroughRef)).toEqual([])
    expect(lines().map((candidate) => candidate.text)).toEqual(
      doubleStrikethroughRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
  })

  it('draws builder .docx double-struck runs', async () => {
    const body =
      '<w:p><w:r><w:rPr><w:dstrike/></w:rPr><w:t>Double</w:t></w:r>' +
      '<w:r><w:rPr><w:strike/></w:rPr><w:t xml:space="preserve"> Single</w:t></w:r></w:p>'
    const result = await layoutDocument(buildDocx({ body }), fonts)
    expect(result.notices).toEqual([])
    expect(result.pages[0].fragments.find((entry) => entry.text === 'Double')).toMatchObject({
      strike: true,
      strikeStyle: 'double',
    })
    const single = result.pages[0].fragments.find((entry) => entry.text === ' Single')
    expect(single).toMatchObject({ strike: true })
    expect(single?.strikeStyle).toBeUndefined()
  })
})

describe('docx widow control layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const linesOfPage = (pageIndex: number) => pageLines(widowControl.pages[pageIndex])

  it('keeps .docx paragraphs whole across page breaks with widow control', () => {
    expect(widowControl.pages).toHaveLength(6)
    expect(widowControl.notices).toEqual([])
    const first = linesOfPage(0)
    expect(first.map((line) => line.text)).toEqual([
      'Default spacer 1.',
      'Default spacer 2.',
      'Default spacer 3.',
      'Default spacer 4.',
      'Default spacer 5.',
    ])
    const second = linesOfPage(1)
    expect(second).toHaveLength(5)
    expect(second[0].text.startsWith('Target ')).toBe(true)
    expectNear(second[0].baselinePt, 52.0)
    expect(second[4].text).toBe('Default after target.')
    expectNear(second[4].baselinePt, 132.0)
    const fifth = linesOfPage(4)
    expect(fifth.map((line) => line.text)).toEqual([
      'On spacer 1.',
      'On spacer 2.',
      'On spacer 3.',
      'On spacer 4.',
      'On spacer 5.',
    ])
    const sixth = linesOfPage(5)
    expect(sixth).toHaveLength(5)
    expect(sixth[0].text.startsWith('Target ')).toBe(true)
    expect(sixth[4].text).toBe('On after target.')
  })

  it('allows .docx single-line splits with widow control off', () => {
    const third = linesOfPage(2)
    expect(third).toHaveLength(6)
    expect(third[5].text.startsWith('Target ')).toBe(true)
    expectNear(third[5].baselinePt, 152.0)
    const fourth = linesOfPage(3)
    expect(fourth).toHaveLength(4)
    expect(fourth[0].text.startsWith('word ')).toBe(true)
    expectNear(fourth[0].baselinePt, 52.0)
    expect(fourth[3].text).toBe('Off after target.')
    expectNear(fourth[3].baselinePt, 112.0)
  })

  it('keeps .docx layout unchanged around widow control', () => {
    expect(comparePages(widowControl.pages, widowControlRef)).toEqual([])
    expect(widowControl.pages).toHaveLength(widowControlRef.pages.length)
    for (let pageIndex = 0; pageIndex < widowControl.pages.length; pageIndex += 1) {
      expect(linesOfPage(pageIndex).map((line) => line.text)).toEqual(
        widowControlRef.pages[pageIndex].lines.map((line) => line.text),
      )
    }
    expectNear(linesOfPage(0)[0].baselinePt, 52.0)
    expectNear(linesOfPage(0)[4].baselinePt, 132.0)
    expectNear(linesOfPage(2)[5].baselinePt, 152.0)
    expectNear(linesOfPage(3)[0].baselinePt, 52.0)
    expectNear(linesOfPage(3)[3].baselinePt, 112.0)
    expectNear(linesOfPage(5)[4].baselinePt, 132.0)
  })
})

describe('docx line-unit spacing layout against the reference', () => {
  const lines = () => pageLines(lineUnitSpacing.pages[0])
  const line = (text: string) => lines().find((candidate) => candidate.text === text)!
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('draws .docx line-unit paragraph spacing before and after', () => {
    expect(lineUnitSpacing.pages).toHaveLength(1)
    expect(lineUnitSpacing.notices).toEqual([])
    expectNear(line('Header first.').baselinePt, 46.1)
    expectNear(line('Header before lines.').baselinePt, 71.55)
    expectNear(line('Before line-unit spacing.').baselinePt, 85.0)
    expectNear(line('After lines 100.').baselinePt, 98.45)
    expectNear(line('Following after lines 100.').baselinePt, 123.9)
    expectNear(line('Before lines 100.').baselinePt, 149.35)
    expectNear(line('After lines 200.').baselinePt, 162.8)
    expectNear(line('Following after lines 200.').baselinePt, 200.25)
    expectNear(line('Before lines 200.').baselinePt, 237.7)
    const cellOne = line('Cell line one.')
    expectNear(cellOne.xPt, 77.5)
    expectNear(cellOne.baselinePt, 414.4)
    expectNear(line('Cell line two.').baselinePt, 439.85)
    expectNear(line('After line-unit spacing.').baselinePt, 453.3)
    expectNear(line('Footer first.').baselinePt, 728.4)
    expectNear(line('Footer second.').baselinePt, 753.85)
  })

  it('prefers .docx explicit paragraph spacing over line-unit values', () => {
    expectNear(line('Explicit before 480.').baselinePt, 275.15)
    expectNear(line('Explicit before wins.').baselinePt, 312.6)
    expectNear(line('Explicit after 480.').baselinePt, 326.05)
    expectNear(line('Explicit after wins.').baselinePt, 363.5)
    expectNear(line('Following explicit after.').baselinePt, 400.95)
  })

  it('keeps .docx layout unchanged around line-unit paragraph spacing', () => {
    expect(lineUnitSpacing.pages).toHaveLength(1)
    expect(lineUnitSpacing.notices).toEqual([])
    expect(comparePages(lineUnitSpacing.pages, lineUnitSpacingRef)).toEqual([])
    const all = lines()
    expect(all).toHaveLength(19)
    expect(all.map((candidate) => candidate.text)).toEqual(
      lineUnitSpacingRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
    expectNear(line('Before line-unit spacing.').xPt, 72.1)
    expectNear(line('After line-unit spacing.').xPt, 72.1)
  })
})

describe('docx character indent aliases layout against the reference', () => {
  const lines = () => pageLines(characterIndentAliases.pages[0])
  const line = (prefix: string) => lines().find((candidate) => candidate.text.startsWith(prefix))!
  const lineAt = (baseline: number) =>
    lines().find((candidate) => Math.abs(candidate.baselinePt - baseline) <= 0.5)!
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('draws .docx startChars and endChars indent aliases', () => {
    expect(characterIndentAliases.pages).toHaveLength(1)
    expect(characterIndentAliases.notices).toEqual([])
    const start = line('Start alias ')
    expectNear(start.xPt, 83.1)
    expectNear(start.baselinePt, 105.2)
    expectNear(lineAt(119.7).xPt, 83.1)
    const startTwo = line('Start two ')
    expectNear(startTwo.xPt, 94.1)
    expectNear(startTwo.baselinePt, 142.2)
    expectNear(lineAt(156.7).xPt, 94.1)
    const end = line('End alias ')
    expectNear(end.xPt, 72.1)
    expectNear(end.baselinePt, 179.2)
    expectNear(lineAt(193.7).xPt, 72.1)
    expect(end.text.split(' ').length).toBe(83)
    const endOne = line('End one ')
    expectNear(endOne.xPt, 72.1)
    expectNear(endOne.baselinePt, 216.2)
    expect(endOne.text.split(' ').length).toBe(85)
    expectNear(line('Left control ').xPt, 83.1)
    expectNear(line('Left control ').baselinePt, 253.2)
    expectNear(line('Right control ').xPt, 72.1)
    expectNear(line('Right control ').baselinePt, 290.2)
    const startExplicit = line('Start explicit ')
    expectNear(startExplicit.xPt, 94.1)
    expectNear(startExplicit.baselinePt, 327.2)
    const endExplicit = line('End explicit ')
    expectNear(endExplicit.xPt, 72.1)
    expectNear(endExplicit.baselinePt, 364.2)
    expect(endExplicit.text.split(' ').length).toBe(80)
  })

  it('keeps .docx layout unchanged around character indent aliases', () => {
    expect(characterIndentAliases.pages).toHaveLength(1)
    expect(characterIndentAliases.notices).toEqual([])
    expect(comparePages(characterIndentAliases.pages, characterIndentAliasesRef)).toEqual([])
    const all = lines()
    expect(all).toHaveLength(18)
    expect(all.map((candidate) => candidate.text)).toEqual(
      characterIndentAliasesRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
    expectNear(line('Before character indent aliases.').xPt, 72.1)
    expectNear(line('Before character indent aliases.').baselinePt, 82.7)
    expectNear(line('After character indent aliases.').xPt, 72.1)
    expectNear(line('After character indent aliases.').baselinePt, 401.2)
  })
})

describe('docx character hanging indents layout against the reference', () => {
  const lines = () => pageLines(characterHangingIndents.pages[0])
  const line = (prefix: string) => lines().find((candidate) => candidate.text.startsWith(prefix))!
  const lineAt = (baseline: number) =>
    lines().find((candidate) => Math.abs(candidate.baselinePt - baseline) <= 0.5)!
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('draws .docx character-unit hanging indents', () => {
    expect(characterHangingIndents.pages).toHaveLength(1)
    expect(characterHangingIndents.notices).toEqual([])
    const twip = line('Twip left ')
    expectNear(twip.xPt, 72.1)
    expectNear(twip.baselinePt, 105.55)
    expect(lineAt(120.05).text).toBe('word word end.')
    expectNear(lineAt(120.05).xPt, 83.1)
    const wide = line('Wide left ')
    expectNear(wide.xPt, 72.1)
    expectNear(wide.baselinePt, 142.55)
    expectNear(lineAt(157.05).xPt, 83.1)
    const two = line('Two chars ')
    expectNear(two.xPt, 72.1)
    expectNear(two.baselinePt, 179.55)
    expectNear(lineAt(194.05).xPt, 94.1)
    const control = line('Twip control ')
    expectNear(control.xPt, 90.1)
    expectNear(control.baselinePt, 290.55)
    expectNear(lineAt(305.05).xPt, 108.1)
    const cell = line('Cell ')
    expectNear(cell.xPt, 88.5)
    expectNear(cell.baselinePt, 364.55)
    expectNear(lineAt(379.05).xPt, 99.5)
    const header = line('Header ')
    expectNear(header.xPt, 83.1)
    expectNear(header.baselinePt, 46.1)
    expectNear(lineAt(60.6).xPt, 94.1)
    const footer = line('Footer ')
    expectNear(footer.xPt, 83.1)
    expectNear(footer.baselinePt, 730.35)
    expectNear(lineAt(744.85).xPt, 94.1)
  })

  it('combines .docx character left and hanging indents like the reference', () => {
    const one = line('Char base one ')
    expectNear(one.xPt, 83.1)
    expectNear(one.baselinePt, 216.55)
    expectNear(lineAt(231.05).xPt, 94.1)
    const two = line('Char base two ')
    expectNear(two.xPt, 83.1)
    expectNear(two.baselinePt, 253.55)
    expectNear(lineAt(268.05).xPt, 105.1)
    const charTwip = line('Char twip control ')
    expectNear(charTwip.xPt, 65.1)
    expectNear(charTwip.baselinePt, 327.55)
    expectNear(lineAt(342.05).xPt, 83.1)
  })

  it('keeps .docx layout unchanged around character-unit hanging indents', () => {
    expect(comparePages(characterHangingIndents.pages, characterHangingIndentsRef)).toEqual([])
    const all = lines()
    expect(all).toHaveLength(22)
    expect(all.map((candidate) => candidate.text)).toEqual(
      characterHangingIndentsRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
    expectNear(line('Before character hanging indents.').xPt, 72.1)
    expectNear(line('Before character hanging indents.').baselinePt, 83.05)
    expectNear(line('After character hanging indents.').xPt, 72.1)
    expectNear(line('After character hanging indents.').baselinePt, 401.5)
  })
})

describe('docx list enclosed circle format layout against the reference', () => {
  const lines = () => pageLines(listEnclosedCircle.pages[0])
  const line = (text: string) => lines().find((candidate) => candidate.text === text)!
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('draws .docx decimalEnclosedCircle low markers', () => {
    expect(listEnclosedCircle.pages).toHaveLength(1)
    expect(listEnclosedCircle.notices).toEqual([])
    for (const [text, baseline] of [
      ['\u2460. Circle item one.', 112.4],
      ['\u2461. Circle item two.', 138.4],
      ['\u2462. Circle item three.', 164.4],
    ] as const) {
      const marked = line(text)
      expectNear(marked.xPt, 90.1)
      expectNear(marked.baselinePt, baseline)
    }
  })

  it('draws .docx decimalEnclosedCircle high markers', () => {
    for (const [text, baseline] of [
      ['\u2472. High item nineteen.', 216.4],
      ['\u2473. High item twenty.', 242.4],
      ['\u3251. High item twenty-one.', 268.4],
      ['\u3252. High item twenty-two.', 294.4],
    ] as const) {
      const marked = line(text)
      expectNear(marked.xPt, 90.1)
      expectNear(marked.baselinePt, baseline)
    }
  })

  it('keeps .docx layout unchanged around decimalEnclosedCircle lists', () => {
    expect(listEnclosedCircle.pages).toHaveLength(1)
    expect(listEnclosedCircle.notices).toEqual([])
    expect(comparePages(listEnclosedCircle.pages, listEnclosedCircleRef)).toEqual([])
    const all = lines()
    expect(all).toHaveLength(10)
    expect(all.map((candidate) => candidate.text)).toEqual(
      listEnclosedCircleRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
    expectNear(line('Before enclosed circle lists.').xPt, 72.1)
    expectNear(line('Before enclosed circle lists.').baselinePt, 86.4)
    expectNear(line('After enclosed circle lists.').xPt, 72.1)
    expectNear(line('After enclosed circle lists.').baselinePt, 320.4)
  })
})

describe('docx list zero formats layout against the reference', () => {
  const lines = () => pageLines(listZeroFormats.pages[0])
  const line = (text: string) => lines().find((candidate) => candidate.text === text)!
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('draws .docx decimal-zero list markers', () => {
    expect(listZeroFormats.pages).toHaveLength(1)
    expect(listZeroFormats.notices).toEqual([])
    for (const [text, baseline] of [
      ['01. Zero item one.', 105.2],
      ['02. Zero item two.', 127.7],
      ['03. Zero item three.', 150.2],
      ['09. Override nine.', 352.7],
      ['10. Override ten.', 375.2],
    ] as const) {
      const marked = line(text)
      expectNear(marked.xPt, 90.1)
      expectNear(marked.baselinePt, baseline)
    }
  })

  it('draws .docx none-format list markers', () => {
    for (const [text, baseline] of [
      ['. None dot one.', 195.2],
      ['. None dot two.', 217.7],
      ['None bare one.', 240.2],
      ['None bare two.', 262.7],
      ['Note : None label one.', 285.2],
      ['Note : None label two.', 307.7],
    ] as const) {
      const marked = line(text)
      expectNear(marked.xPt, 90.1)
      expectNear(marked.baselinePt, baseline)
    }
  })

  it('keeps .docx layout unchanged around decimal-zero and none lists', () => {
    expect(listZeroFormats.pages).toHaveLength(1)
    expect(listZeroFormats.notices).toEqual([])
    expect(comparePages(listZeroFormats.pages, listZeroFormatsRef)).toEqual([])
    const all = lines()
    expect(all).toHaveLength(15)
    expect(all.map((candidate) => candidate.text)).toEqual(
      listZeroFormatsRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
    expectNear(line('Before zero-format lists.').xPt, 72.1)
    expectNear(line('Before zero-format lists.').baselinePt, 82.7)
    expectNear(line('After zero-format lists.').xPt, 72.1)
    expectNear(line('After zero-format lists.').baselinePt, 397.7)
  })
})

describe('docx character scaling layout against the reference', () => {
  const lines = () => pageLines(characterScaling.pages[0])
  const line = (text: string) => lines().find((candidate) => candidate.text === text)!
  const fragmentOf = (text: string) =>
    characterScaling.pages[0].fragments.find((fragment) => fragment.text === text)!
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('draws .docx expanded and condensed character-scaled runs', () => {
    expect(characterScaling.pages).toHaveLength(1)
    expect(characterScaling.notices).toEqual([])
    const body = line('Body: Expanded plain Condensed.')
    expect(body.fragments.map((fragment) => fragment.text)).toEqual([
      'Body: ',
      'Expanded',
      ' plain ',
      'Condensed',
      '.',
    ])
    expect(body.fragments[1]).toMatchObject({ characterScale: 2, bold: true })
    expectNear(body.fragments[0].xPt, 72.1)
    expectNear(body.fragments[1].xPt, 100.0)
    expectNear(body.fragments[1].widthPt, 90)
    expectNear(body.fragments[2].xPt, 190.0)
    expect(body.fragments[3]).toMatchObject({ characterScale: 0.5, color: '#c00000' })
    expectNear(body.fragments[3].xPt, 216.82)
    expectNear(body.fragments[3].widthPt, 25.02)
    expectNear(body.fragments[4].xPt, 241.84)
    const head = fragmentOf('Scaled head')
    expect(head).toMatchObject({ characterScale: 1.5 })
    expectNear(head.xPt, 110.11)
    expectNear(head.widthPt, 80.31)
    const cell = fragmentOf('Scaled cell')
    expect(cell).toMatchObject({ characterScale: 2 })
    expectNear(cell.xPt, 98.97)
    expectNear(cell.widthPt, 92.82)
    const foot = fragmentOf('Scaled foot')
    expect(foot).toMatchObject({ characterScale: 0.75 })
    expectNear(foot.xPt, 107.08)
    expectNear(foot.widthPt, 37.41)
  })

  it('wraps .docx character-scaled text like the reference', () => {
    const wrapped = lines().slice(3, 7)
    expect(wrapped.map((candidate) => candidate.text)).toEqual(
      characterScalingRef.pages[0].lines.slice(3, 7).map((referenceLine) => referenceLine.text),
    )
    for (const candidate of wrapped) {
      expectNear(candidate.xPt, 72.1)
      expect(candidate.fragments[0]).toMatchObject({ characterScale: 2 })
    }
    expectNear(line('Expanded scaled text wraps across several lines').baselinePt, 127.7)
    expectNear(line('with double horizontal advance on every glyph so').baselinePt, 142.2)
    expectNear(line('the line breaks match the reference layout positions').baselinePt, 156.7)
    expectNear(line('and spacing.').baselinePt, 171.2)
  })

  it('keeps .docx layout unchanged around character-scaled runs', () => {
    expect(characterScaling.pages).toHaveLength(1)
    expect(characterScaling.notices).toEqual([])
    expect(comparePages(characterScaling.pages, characterScalingRef)).toEqual([])
    expect(lines().map((candidate) => candidate.text)).toEqual(
      characterScalingRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
    expectNear(line('Before character scaling.').baselinePt, 82.7)
    expectNear(line('Cell: Scaled cell.').xPt, 77.25)
    expectNear(line('After character scaling.').baselinePt, 217.15)
  })
})

describe('docx character spacing layout against the reference', () => {
  const lines = () => pageLines(runCharacterSpacing.pages[0])
  const line = (text: string) => lines().find((candidate) => candidate.text === text)!
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('draws .docx expanded character spacing at reference positions', () => {
    expect(runCharacterSpacing.pages).toHaveLength(1)
    expect(runCharacterSpacing.notices).toEqual([])
    const body = line('Body: Expanded plain Condensed.')
    expect(body.fragments.map((fragment) => fragment.text)).toEqual([
      'Body: ',
      'Expanded',
      ' plain ',
      'Condensed',
      '.',
    ])
    expect(body.fragments[1]).toMatchObject({
      letterSpacingPt: 1,
      bold: true,
      widthPt: expect.any(Number) as number,
    })
    expectNear(body.fragments[0].xPt, 72.1)
    expectNear(body.fragments[1].xPt, 100.05)
    expectNear(body.fragments[2].xPt, 153.0)
  })

  it('draws .docx condensed character spacing at reference positions', () => {
    const body = line('Body: Expanded plain Condensed.')
    expect(body.fragments[3]).toMatchObject({
      letterSpacingPt: -0.5,
      color: '#c00000',
    })
    expectNear(body.fragments[3].xPt, 179.85)
    expectNear(body.fragments[4].xPt, 225.85)
  })

  it('wraps .docx spaced text at reference line breaks', () => {
    const first = line(
      'Expanded spaced text wraps across several lines with extra advance between every',
    )
    const second = line(
      'character so the line breaks match the reference layout positions and spacing.',
    )
    expect(first.fragments[0]).toMatchObject({ letterSpacingPt: 1 })
    expect(second.fragments[0]).toMatchObject({ letterSpacingPt: 1 })
    expectNear(first.xPt, 72.1)
    expectNear(second.xPt, 72.1)
    expect(
      lines()
        .slice(3, 5)
        .map((candidate) => candidate.text),
    ).toEqual(
      runCharacterSpacingRef.pages[0].lines.slice(3, 5).map((referenceLine) => referenceLine.text),
    )
  })

  it('keeps .docx layout unchanged around character-spaced runs', () => {
    expect(runCharacterSpacing.pages).toHaveLength(1)
    expect(runCharacterSpacing.notices).toEqual([])
    expect(comparePages(runCharacterSpacing.pages, runCharacterSpacingRef)).toEqual([])
    expect(lines().map((candidate) => candidate.text)).toEqual(
      runCharacterSpacingRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
  })

  it('draws builder .docx expanded and condensed spaced runs', async () => {
    const body =
      '<w:p><w:r><w:rPr><w:spacing w:val="40"/><w:b/></w:rPr><w:t>Wild</w:t></w:r>' +
      '<w:r><w:rPr><w:spacing w:val="-20"/><w:color w:val="00AA00"/>' +
      '</w:rPr><w:t xml:space="preserve"> Tight</w:t></w:r>' +
      '<w:r><w:rPr><w:spacing w:val="0"/></w:rPr><w:t xml:space="preserve"> Zero</w:t></w:r></w:p>'
    const result = await layoutDocument(buildDocx({ body }), fonts)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments.find((fragment) => fragment.text === 'Wild')).toMatchObject({
      letterSpacingPt: 2,
      bold: true,
    })
    expect(fragments.find((fragment) => fragment.text === ' Tight')).toMatchObject({
      letterSpacingPt: -1,
      color: '#00aa00',
    })
    expect(fragments.find((fragment) => fragment.text === ' Zero')?.letterSpacingPt).toBeUndefined()
  })
})

describe('docx hidden runs layout against the reference', () => {
  const lines = () => pageLines(hiddenRuns.pages[0])
  const line = (text: string) => lines().find((candidate) => candidate.text === text)!

  it('omits .docx hidden body runs while keeping visible text positions', () => {
    expect(hiddenRuns.pages).toHaveLength(1)
    expect(hiddenRuns.notices).toEqual([])
    const body = line('Body: visible tail.')
    expect(body.xPt).toBeCloseTo(72, 1)
    expect(body.text).not.toContain('hidden body words')
    expect(lines()[0].text).toBe('Header: visible tail.')
  })

  it('omits .docx hidden runs in table cells and headers or footers', () => {
    expect(line('Cell: visible tail.').xPt).toBeCloseTo(77.15, 1)
    expect(lines()[lines().length - 1].text).toBe('Footer: visible tail.')
    const allText = hiddenRuns.pages[0].fragments.map((fragment) => fragment.text).join(' ')
    expect(allText).not.toMatch(/hidden (body|cell|head|foot) words|hidden words that/)
  })

  it('preserves .docx wrapping around hidden runs', () => {
    expect(
      lines()
        .slice(3, 5)
        .map((candidate) => candidate.text),
    ).toEqual(hiddenRunsRef.pages[0].lines.slice(3, 5).map((referenceLine) => referenceLine.text))
    expect(lines()[3].xPt).toBeCloseTo(72, 1)
    expect(lines()[4].xPt).toBeCloseTo(72, 1)
    expect(lines()[3].text).not.toContain('hidden words')
  })

  it('keeps .docx layout unchanged around hidden runs', () => {
    expect(hiddenRuns.pages).toHaveLength(1)
    expect(hiddenRuns.notices).toEqual([])
    expect(comparePages(hiddenRuns.pages, hiddenRunsRef)).toEqual([])
    expect(lines().map((candidate) => candidate.text)).toEqual(
      hiddenRunsRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
  })

  it('omits builder .docx hidden runs from layout', async () => {
    const body =
      '<w:p><w:r><w:t xml:space="preserve">Before </w:t></w:r>' +
      '<w:r><w:rPr><w:vanish/></w:rPr><w:t>Hidden words</w:t></w:r>' +
      '<w:r><w:t xml:space="preserve"> after.</w:t></w:r></w:p>'
    const result = await layoutDocument(buildDocx({ body }), fonts)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments.map((fragment) => fragment.text).join('')).toBe('Before  after.')
    expect(JSON.stringify(fragments)).not.toContain('Hidden words')
  })
})

describe('docx underline styles layout against the reference', () => {
  const lines = () => pageLines(underlineStyles.pages[0])
  const line = (text: string) => lines().find((candidate) => candidate.text === text)!
  const fragment = (lineText: string, text: string) =>
    line(lineText).fragments.find((candidate) => candidate.text === text)!

  it('draws .docx dotted underlines in body runs', () => {
    expect(underlineStyles.pages).toHaveLength(1)
    expect(underlineStyles.notices).toEqual([])
    const bodyText = 'Body: Dotted plain Dashed Wavy Heavy dotted Bold red.'
    expect(fragment(bodyText, 'Dotted')).toMatchObject({
      underline: true,
      underlineStyle: 'dotted',
    })
    expect(fragment(bodyText, 'Heavy dotted')).toMatchObject({
      underline: true,
      underlineStyle: 'dotted',
    })
  })

  it('draws .docx dashed underlines in body runs', () => {
    const bodyText = 'Body: Dotted plain Dashed Wavy Heavy dotted Bold red.'
    expect(fragment(bodyText, 'Dashed')).toMatchObject({
      underline: true,
      underlineStyle: 'dashed',
    })
    const bold = fragment(bodyText, 'Bold red')
    expect(bold).toMatchObject({
      underline: true,
      underlineStyle: 'dashed',
      bold: true,
      color: '#c00000',
    })
  })

  it('draws .docx wavy underlines in table cells and headers or footers', () => {
    const bodyText = 'Body: Dotted plain Dashed Wavy Heavy dotted Bold red.'
    expect(fragment(bodyText, 'Wavy')).toMatchObject({
      underline: true,
      underlineStyle: 'wavy',
    })
    expect(fragment('Cell: Wavy cell.', 'Wavy cell')).toMatchObject({
      underline: true,
      underlineStyle: 'wavy',
    })
    expect(fragment('Header: Wavy head.', 'Wavy head')).toMatchObject({
      underline: true,
      underlineStyle: 'wavy',
    })
    expect(fragment('Footer: Dashed foot.', 'Dashed foot')).toMatchObject({
      underline: true,
      underlineStyle: 'dashed',
    })
    expect(Math.abs(line('Cell: Wavy cell.').xPt - 77.25)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(line('Header: Wavy head.').xPt - 72.1)).toBeLessThanOrEqual(0.5)
  })

  it('keeps .docx layout unchanged around styled underlines', () => {
    expect(underlineStyles.pages).toHaveLength(1)
    expect(underlineStyles.notices).toEqual([])
    expect(comparePages(underlineStyles.pages, underlineStylesRef)).toEqual([])
    expect(lines().map((candidate) => candidate.text)).toEqual(
      underlineStylesRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
  })
})

describe('docx section page numbering layout against the reference', () => {
  const headerAndFooter = (pageIndex: number) => {
    const lines = pageLines(pageNumbering.pages[pageIndex])
    return [lines[0].text, lines[lines.length - 1].text]
  }

  it('restarts .docx page numbers at a stored section start', () => {
    expect(pageNumbering.pages).toHaveLength(5)
    expect(pageNumbering.notices).toEqual([])
    expect(headerAndFooter(0)).toEqual(['Odd header - Page v', 'Odd footer - Page v'])
    expect(headerAndFooter(3)).toEqual(['Odd header - Page E', 'Odd footer - Page E'])
    expect(headerAndFooter(4)).toEqual(['Even header - Page F', 'Even footer - Page F'])
  })

  it('continues .docx page numbering across sections without a restart', () => {
    expect(headerAndFooter(1)).toEqual(['Even header - Page VI', 'Even footer - Page VI'])
    expect(headerAndFooter(2)).toEqual(['Odd header - Page VII', 'Odd footer - Page VII'])
  })

  it('draws .docx page fields in stored Roman and letter formats', async () => {
    expect(headerAndFooter(0)[0]).toContain('Page v')
    expect(headerAndFooter(1)[0]).toContain('Page VI')
    expect(headerAndFooter(3)[1]).toContain('Page E')
    expect(headerAndFooter(4)[1]).toContain('Page F')
    const footerXml = headerFooterXml(
      'footer',
      `<w:p>${textRun('Page ')}${complexField('PAGE', '1')}${textRun(' of ')}${simpleField('NUMPAGES', '2')}</w:p>`,
    )
    const body = textParagraph('One') + textParagraph('Two', '<w:pageBreakBefore/>')
    const result = await layoutDocument(
      buildDocx({
        body,
        footerXml,
        sectExtra: '<w:pgNumType w:fmt="upperRoman" w:start="5"/>',
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(
      result.pages.map((page) => {
        const lines = pageLines(page)
        return lines[lines.length - 1].text
      }),
    ).toEqual(['Page V of 2', 'Page VI of 2'])
  })

  it('selects .docx even and odd headers and footers from displayed page numbers', () => {
    expect(headerAndFooter(0)).toEqual(['Odd header - Page v', 'Odd footer - Page v'])
    expect(headerAndFooter(1)).toEqual(['Even header - Page VI', 'Even footer - Page VI'])
    expect(headerAndFooter(2)).toEqual(['Odd header - Page VII', 'Odd footer - Page VII'])
    expect(headerAndFooter(3)).toEqual(['Odd header - Page E', 'Odd footer - Page E'])
    expect(headerAndFooter(4)).toEqual(['Even header - Page F', 'Even footer - Page F'])
  })

  it('keeps .docx page layout unchanged with restarted and formatted page numbering', () => {
    expect(comparePages(pageNumbering.pages, pageNumberingRef)).toEqual([])
    expect(pageNumbering.pages.map((page) => pageLines(page).map((line) => line.text))).toEqual(
      pageNumberingRef.pages.map((page) => page.lines.map((line) => line.text)),
    )
  })

  it('reports unsupported .docx page numbering settings', async () => {
    const footerXml = headerFooterXml(
      'footer',
      `<w:p>${textRun('Page ')}${complexField('PAGE', '1')}${textRun(' of ')}${simpleField('NUMPAGES', '2')}</w:p>`,
    )
    const body = textParagraph('One') + textParagraph('Two', '<w:pageBreakBefore/>')
    const result = await layoutDocument(
      buildDocx({
        body,
        footerXml,
        sectExtra: '<w:pgNumType w:fmt="chicago" w:start="0"/>',
      }),
      fonts,
    )
    expect(result.notices).toMatchObject([{ kind: 'other', count: 2 }])
    expect(
      result.pages.map((page) => {
        const lines = pageLines(page)
        return lines[lines.length - 1].text
      }),
    ).toEqual(['Page 1 of 2', 'Page 2 of 2'])
  })
})

describe('docx zero and circled page number layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const headerAndFooter = (pageIndex: number) => {
    const lines = pageLines(pageNumberZeroCircle.pages[pageIndex])
    return [lines[0].text, lines[lines.length - 1].text]
  }

  it('draws .docx zero-padded page numbers', () => {
    expect(pageNumberZeroCircle.pages).toHaveLength(2)
    expect(pageNumberZeroCircle.notices).toEqual([])
    expect(headerAndFooter(0)).toEqual(['Header page 01', 'Footer page 01'])
    const lines = pageLines(pageNumberZeroCircle.pages[0])
    expect(lines[1].text).toBe('Section one body.')
    expectNear(lines[0].xPt, 72.1)
    expectNear(lines[0].baselinePt, 46.1)
    expectNear(lines[2].baselinePt, 753.85)
  })

  it('draws .docx circled page numbers', () => {
    expect(headerAndFooter(1)).toEqual(['Header page \u246a', 'Footer page \u246a'])
    const lines = pageLines(pageNumberZeroCircle.pages[1])
    expect(lines[1].text).toBe('Section two body.')
    expectNear(lines[0].xPt, 72.1)
    expectNear(lines[0].baselinePt, 46.1)
    expectNear(lines[1].baselinePt, 82.7)
    expectNear(lines[2].baselinePt, 753.85)
  })

  it('keeps .docx layout unchanged around zero and circled page numbers', () => {
    expect(comparePages(pageNumberZeroCircle.pages, pageNumberZeroCircleRef)).toEqual([])
    expect(
      pageNumberZeroCircle.pages.map((page) => pageLines(page).map((line) => line.text)),
    ).toEqual(pageNumberZeroCircleRef.pages.map((page) => page.lines.map((line) => line.text)))
  })

  it('formats circled page numbers outside the circled range as decimals', async () => {
    const footerXml = headerFooterXml(
      'footer',
      `<w:p>${textRun('Page ')}${complexField('PAGE', '51')}</w:p>`,
    )
    const result = await layoutDocument(
      buildDocx({
        body: textParagraph('One'),
        footerXml,
        sectExtra: '<w:pgNumType w:fmt="decimalEnclosedCircle" w:start="51"/>',
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const lines = pageLines(result.pages[0])
    expect(lines[lines.length - 1].text).toBe('Page 51')
  })
})

describe('docx text page number format layout against the reference', () => {
  const headerAndFooter = (pageIndex: number) => {
    const lines = pageLines(pageNumberTextFormats.pages[pageIndex])
    return [lines[0].text, lines[lines.length - 1].text]
  }

  it('draws .docx ordinal page numbers in headers and footers', () => {
    expect(pageNumberTextFormats.pages).toHaveLength(5)
    expect(pageNumberTextFormats.notices).toEqual([])
    expect(headerAndFooter(0)).toEqual(['Header - Page 5th', 'Footer - Page 5th'])
  })

  it('draws .docx cardinal-text page numbers in headers and footers', () => {
    expect(headerAndFooter(1)).toEqual(['Header - Page Six', 'Footer - Page Six'])
    expect(headerAndFooter(2)).toEqual(['Header - Page Seven', 'Footer - Page Seven'])
  })

  it('draws .docx ordinal-text page numbers in headers and footers', () => {
    expect(headerAndFooter(3)).toEqual(['Header - Page Fifth', 'Footer - Page Fifth'])
    expect(headerAndFooter(4)).toEqual(['Header - Page Sixth', 'Footer - Page Sixth'])
  })

  it('keeps .docx layout unchanged around text-format page numbers', () => {
    expect(pageNumberTextFormats.pages).toHaveLength(5)
    expect(pageNumberTextFormats.notices).toEqual([])
    expect(comparePages(pageNumberTextFormats.pages, pageNumberTextFormatsRef)).toEqual([])
    expect(
      pageNumberTextFormats.pages.map((page) => pageLines(page).map((line) => line.text)),
    ).toEqual(pageNumberTextFormatsRef.pages.map((page) => page.lines.map((line) => line.text)))
  })

  it('draws builder .docx ordinal and text page fields with decimal totals', async () => {
    const footerXml = headerFooterXml(
      'footer',
      `<w:p>${textRun('Page ')}${complexField('PAGE', '1')}${textRun(' of ')}${simpleField('NUMPAGES', '2')}</w:p>`,
    )
    const body = textParagraph('One') + textParagraph('Two', '<w:pageBreakBefore/>')
    const cases: Array<[string, string[]]> = [
      ['ordinal', ['Page 1st of 2', 'Page 2nd of 2']],
      ['cardinalText', ['Page One of 2', 'Page Two of 2']],
      ['ordinalText', ['Page First of 2', 'Page Second of 2']],
    ]
    for (const [format, expected] of cases) {
      const result = await layoutDocument(
        buildDocx({
          body,
          footerXml,
          sectExtra: `<w:pgNumType w:fmt="${format}" w:start="1"/>`,
        }),
        fonts,
      )
      expect(result.notices).toEqual([])
      expect(
        result.pages.map((page) => {
          const lines = pageLines(page)
          return lines[lines.length - 1].text
        }),
      ).toEqual(expected)
    }
  })
})

describe('docx list labels layout against the reference', () => {
  const lines = () => pageLines(listLabels.pages[0])
  const line = (text: string) => lines().find((candidate) => candidate.text === text)!
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('draws .docx list markers with space suffixes', () => {
    expect(listLabels.pages).toHaveLength(1)
    expect(listLabels.notices).toEqual([])
    const first = line('a. Space suffix item')
    expectNear(first.xPt, 90.1)
    expectNear(first.baselinePt, 105.2)
    const wrapped = line('at the stored list text indent.')
    expectNear(wrapped.xPt, 108.1)
    expectNear(wrapped.baselinePt, 142.2)
  })

  it('draws .docx list markers without a suffix', () => {
    const first = line('b.aNothing suffix item')
    expectNear(first.xPt, 108.1)
    expectNear(first.baselinePt, 164.7)
    const wrapped = line('starts at the stored list text indent.')
    expectNear(wrapped.xPt, 144.1)
    expectNear(wrapped.baselinePt, 201.7)
  })

  it('renders .docx legal list placeholders in decimal', () => {
    expectNear(line('1.1. Legal nested one').xPt, 108.1)
    expectNear(line('1.1. Legal nested one').baselinePt, 269.2)
    expectNear(line('1.2. Legal nested two').xPt, 108.1)
    expectNear(line('2.1. Legal nested under second').xPt, 108.1)
    expectNear(line('a. Letter outer root').xPt, 90.1)
    expectNear(line('b. Letter outer second').xPt, 90.1)
  })

  it('keeps .docx page layout unchanged around list suffixes and legal numbering', () => {
    expect(listLabels.notices).toEqual([])
    expect(comparePages(listLabels.pages, listLabelsRef)).toEqual([])
    expect(lines().map((candidate) => candidate.text)).toEqual(
      listLabelsRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
  })

  it('reports unsupported .docx list suffixes', async () => {
    const numberingXml = listNumberingXml({
      abstracts: [{ id: 0, levels: [{ format: 'decimal', text: '%1.', suff: 'square' }] }],
      nums: [{ id: 1, abstractId: 0 }],
    })
    const result = await layoutDocument(
      buildDocx({ body: listParagraph('Visible item', { numId: 1 }), numberingXml }),
      fonts,
    )
    expect(result.notices).toMatchObject([{ kind: 'numbering', count: 1 }])
    expect(pageLines(result.pages[0]).map((candidate) => candidate.text)).toContain('Visible item')
  })
})

describe('docx list text formats layout against the reference', () => {
  const lines = () => pageLines(listTextFormats.pages[0])
  const line = (text: string) => lines().find((candidate) => candidate.text === text)!
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('draws .docx ordinal list markers with correct suffixes', () => {
    expect(listTextFormats.pages).toHaveLength(1)
    expect(listTextFormats.notices).toEqual([])
    const first = line('1st First ordinal item')
    expect(first.fragments.map((fragment) => fragment.text)).toEqual(['1st', 'First ordinal item'])
    expectNear(first.fragments[0].xPt, 90.1)
    expectNear(first.fragments[1].xPt, 108.1)
    expect(line('2ndSecond ordinal item')).toBeDefined()
    expect(line('3rd Third ordinal item')).toBeDefined()
    expect(line('11th Eleventh ordinal item')).toBeDefined()
    expect(line('12th Twelfth ordinal item')).toBeDefined()
    expect(line('13th Thirteenth ordinal item')).toBeDefined()
    expect(line('21st Twenty-first ordinal item')).toBeDefined()
    expect(line('22nd Twenty-second ordinal item')).toBeDefined()
    const long = line(
      '101st One hundred first ordinal item with enough words to wrap onto a second line at the',
    )
    expect(long.fragments.map((fragment) => fragment.text)).toEqual([
      '101st',
      'One hundred first ordinal item with enough words to wrap onto a second line at the',
    ])
    expectNear(long.fragments[0].xPt, 90.1)
    expectNear(long.fragments[1].xPt, 143.0)
    expectNear(line('stored list text indent.').xPt, 108.1)
  })

  it('draws .docx cardinal-text list markers in title-case words', () => {
    expect(line('One One cardinal item').fragments[0]).toMatchObject({ text: 'One' })
    expect(line('Two Two cardinal item').fragments[0]).toMatchObject({ text: 'Two' })
    expect(line('Twenty-one Twenty-one cardinal item').fragments[0]).toMatchObject({
      text: 'Twenty-one',
    })
    expect(line('One hundred one One hundred one cardinal item').fragments[0]).toMatchObject({
      text: 'One hundred one',
    })
    expectNear(line('One One cardinal item').fragments[0].xPt, 90.1)
    expectNear(line('One One cardinal item').fragments[1].xPt, 143.0)
  })

  it('draws .docx ordinal-text list markers with the final word ordinalized', () => {
    expect(line('First First word item').fragments[0]).toMatchObject({ text: 'First' })
    expect(line('Second Second word item').fragments[0]).toMatchObject({ text: 'Second' })
    expect(line('Eleventh Eleventh word item').fragments[0]).toMatchObject({ text: 'Eleventh' })
    expect(line('Twenty-first Twenty-first word item').fragments[0]).toMatchObject({
      text: 'Twenty-first',
    })
    expect(line('One hundredth One hundredth word item').fragments[0]).toMatchObject({
      text: 'One hundredth',
    })
    expect(line('One hundred first One hundred first word item').fragments[0]).toMatchObject({
      text: 'One hundred first',
    })
    expectNear(line('Twenty-first Twenty-first word item').fragments[0].xPt, 90.1)
  })

  it('keeps .docx layout unchanged around text-format list markers', () => {
    expect(listTextFormats.pages).toHaveLength(1)
    expect(listTextFormats.notices).toEqual([])
    expect(comparePages(listTextFormats.pages, listTextFormatsRef)).toEqual([])
    expect(lines().map((candidate) => candidate.text)).toEqual(
      listTextFormatsRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
    expect(lines()[0].text).toBe('Before text-format lists.')
    expect(lines()[lines().length - 1].text).toBe('After text-format lists.')
  })

  it('draws builder .docx ordinal and text list markers', async () => {
    const numberingXml = listNumberingXml({
      abstracts: [
        {
          id: 0,
          levels: [{ format: 'ordinal', text: '%1', left: 720, hanging: 360 }],
        },
        {
          id: 1,
          levels: [{ format: 'cardinalText', text: '%1', left: 720, hanging: 360 }],
        },
        {
          id: 2,
          levels: [{ format: 'ordinalText', text: '%1', left: 720, hanging: 360 }],
        },
      ],
      nums: [
        { id: 1, abstractId: 0 },
        { id: 2, abstractId: 1 },
        { id: 3, abstractId: 2 },
      ],
    })
    const body =
      listParagraph('Ordinal builder item', { numId: 1, ilvl: 0 }) +
      listParagraph('Cardinal builder item', { numId: 2, ilvl: 0 }) +
      listParagraph('Ordinal text builder item', { numId: 3, ilvl: 0 })
    const result = await layoutDocument(buildDocx({ body, numberingXml }), fonts)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments.map((fragment) => fragment.text)
    expect(fragments).toContain('1st')
    expect(fragments).toContain('One')
    expect(fragments).toContain('First')
  })
})

describe('docx tab stop aliases layout against the reference', () => {
  const lines = () => pageLines(tabStopAliases.pages[0])
  const line = (predicate: (text: string) => boolean) =>
    lines().find((candidate) => predicate(candidate.text))!
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('draws .docx start and end tab stop aliases', () => {
    expect(tabStopAliases.pages).toHaveLength(1)
    expect(tabStopAliases.notices).toEqual([])
    const start = line((text) => text === 'Start alias: start value')
    expectNear(start.xPt, 72.1)
    expectNear(start.baselinePt, 105.2)
    expect(start.fragments.map((fragment) => fragment.text)).toEqual([
      'Start alias:',
      'start value',
    ])
    expectNear(start.fragments[1].xPt, 216.0)
    const end = line((text) => text === 'End alias: end value')
    expectNear(end.baselinePt, 127.7)
    expectNear(end.fragments[1].xPt, 316.47)
    const left = line((text) => text === 'Left control: left value')
    expectNear(left.baselinePt, 195.2)
    expectNear(left.fragments[1].xPt, 216.0)
    const right = line((text) => text === 'Right control: right value')
    expectNear(right.baselinePt, 217.7)
    expectNear(right.fragments[1].xPt, 312.5)
  })

  it('draws .docx tab stop aliases with leaders', () => {
    const dots = line((text) => text.startsWith('Start dots:'))
    expectNear(dots.baselinePt, 150.2)
    expect(dots.fragments[0].text).toBe('Start dots:...................................')
    expectNear(dots.fragments[0].widthPt, 144)
    expect(dots.fragments[1].text).toBe('dots')
    expectNear(dots.fragments[1].xPt, 216.0)
    const hyphens = line((text) => text.startsWith('End hyphens:'))
    expectNear(hyphens.baselinePt, 172.7)
    expect(hyphens.fragments[0].text).toBe(
      'End hyphens:--------------------------------------------------------',
    )
    expectNear(hyphens.fragments[0].widthPt, 250.13)
    expect(hyphens.fragments[1].text).toBe('hyphens')
    expectNear(hyphens.fragments[1].xPt, 322.13)
  })

  it('keeps .docx layout unchanged around tab stop aliases', () => {
    expect(tabStopAliases.pages).toHaveLength(1)
    expect(tabStopAliases.notices).toEqual([])
    expect(comparePages(tabStopAliases.pages, tabStopAliasesRef)).toEqual([])
    const all = lines()
    expect(all).toHaveLength(8)
    expect(all.map((candidate) => candidate.text)).toEqual(
      tabStopAliasesRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
    expectNear(line((text) => text === 'Before tab stop aliases.').xPt, 72.1)
    expectNear(line((text) => text === 'Before tab stop aliases.').baselinePt, 82.7)
    expectNear(line((text) => text === 'After tab stop aliases.').xPt, 72.1)
    expectNear(line((text) => text === 'After tab stop aliases.').baselinePt, 240.2)
  })
})

describe('docx tab stops and leaders layout against the reference', () => {
  const lines = () => pageLines(tabStops.pages[0])
  const line = (prefix: string) => lines().find((candidate) => candidate.text.startsWith(prefix))!
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('aligns .docx decimal tab stops on the decimal point', () => {
    expect(tabStops.notices).toEqual([])
    const decimal = line('Decimal:')
    expect(decimal.fragments).toHaveLength(2)
    expectNear(decimal.fragments[1].xPt, 199.4)
    expectNear(decimal.baselinePt, 172.7)
    const whole = line('Whole:')
    expect(whole.fragments).toHaveLength(2)
    expectNear(whole.fragments[1].xPt + whole.fragments[1].widthPt, 216)
    expectNear(whole.baselinePt, 195.2)
  })

  it('fills .docx tab gaps with stored dot leaders', () => {
    const leader = line('Dots')
    expect(leader.text).toMatch(/^Dots\.{10,}value$/)
    expectNear(leader.baselinePt, 217.7)
    const value = leader.fragments[leader.fragments.length - 1]
    expectNear(value.xPt, 216)
  })

  it('fills .docx tab gaps with stored hyphen leaders', () => {
    const leader = line('Hyphens')
    expect(leader.text).toMatch(/^Hyphens-{10,}value$/)
    expectNear(leader.baselinePt, 240.2)
    const value = leader.fragments[leader.fragments.length - 1]
    expectNear(value.xPt + value.widthPt, 360)
  })

  it('fills .docx tab gaps with stored underscore leaders', () => {
    const leader = line('Underscore')
    expect(leader.text).toMatch(/^Underscore_{10,}value$/)
    expectNear(leader.baselinePt, 262.7)
    const value = leader.fragments[leader.fragments.length - 1]
    expectNear(value.xPt, 254)
  })

  it('keeps .docx text layout unchanged around tab stops and leaders', () => {
    expect(tabStops.pages).toHaveLength(1)
    expect(tabStops.notices).toEqual([])
    expect(comparePages(tabStops.pages, tabStopsRef)).toEqual([])
    expect(lines().map((candidate) => candidate.text)).toEqual(
      tabStopsRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
    expectNear(line('Left tab:').fragments[1].xPt, 216.1)
    expectNear(line('Centred:').fragments[1].xPt, 330.75)
    expectNear(line('Right:').fragments[1].xPt, 477.05)
  })
})

describe('docx default tab stops layout against the reference', () => {
  const lines = () => pageLines(defaultTabStops.pages[0])
  const line = (prefix: string) => lines().find((candidate) => candidate.text.startsWith(prefix))!
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const settings = (inner: string) =>
    '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    inner +
    '</w:settings>'
  const tabParagraph = '<w:p><w:r><w:t>Default:</w:t><w:tab/><w:t>value</w:t></w:r></w:p>'

  it('advances .docx tabs at the stored default interval', async () => {
    expect(defaultTabStops.notices).toEqual([])
    const body = line('Body:')
    expect(body.fragments.map((fragment) => fragment.text)).toEqual(['Body:', 'One', 'Two'])
    const reference = findRefLine(defaultTabStopsRef, 'Body:')
    expectNear(body.fragments[0].xPt, reference.spans[0].xPt)
    expectNear(body.fragments[1].xPt, reference.spans[1].xPt)
    expectNear(body.fragments[2].xPt, reference.spans[2].xPt)
    expectNear(body.fragments[1].xPt, 144.1)
    expectNear(body.fragments[2].xPt, 216.1)
    const stored = await layoutDocument(
      buildDocx({
        body: tabParagraph,
        settingsXml: settings('<w:defaultTabStop w:val="1440"/>'),
      }),
      fonts,
    )
    const storedLine = pageLines(stored.pages[0]).find((candidate) =>
      candidate.text.startsWith('Default:'),
    )!
    expect(stored.notices).toEqual([])
    expectNear(storedLine.fragments[1].xPt, 144)
  })

  it('applies .docx default tab stops in table cells and headers or footers', () => {
    const cell = line('Cell:')
    expect(cell.fragments.map((fragment) => fragment.text)).toEqual(['Cell:', 'Value'])
    expectNear(cell.fragments[1].xPt, 149.25)
    const header = line('Header:')
    expect(header.fragments.map((fragment) => fragment.text)).toEqual(['Header:', 'Top'])
    expectNear(header.fragments[1].xPt, 144.1)
    const footer = line('Footer:')
    expect(footer.fragments.map((fragment) => fragment.text)).toEqual(['Footer:', 'Bottom'])
    expectNear(footer.fragments[1].xPt, 144.1)
  })

  it('falls back to the default .docx tab interval when settings omit a valid value', async () => {
    const documents = [
      buildDocx({ body: tabParagraph }),
      buildDocx({
        body: tabParagraph,
        settingsXml: settings('<w:evenAndOddHeaders/>'),
      }),
      ...['0', '-720', 'abc', ''].map((value) =>
        buildDocx({
          body: tabParagraph,
          settingsXml: settings(`<w:defaultTabStop w:val="${value}"/>`),
        }),
      ),
    ]
    for (const bytes of documents) {
      const result = await layoutDocument(bytes, fonts)
      expect(result.notices).toEqual([])
      const fallback = pageLines(result.pages[0]).find((candidate) =>
        candidate.text.startsWith('Default:'),
      )!
      expect(fallback.fragments).toHaveLength(2)
      expectNear(fallback.fragments[1].xPt, 142.87)
    }
  })

  it('keeps .docx layout unchanged around default tab stops', () => {
    expect(defaultTabStops.pages).toHaveLength(1)
    expect(defaultTabStops.notices).toEqual([])
    expect(comparePages(defaultTabStops.pages, defaultTabStopsRef)).toEqual([])
    expect(lines().map((candidate) => candidate.text)).toEqual(
      defaultTabStopsRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
  })
})

describe('docx bar tab stops layout against the reference', () => {
  const lines = () => pageLines(barTabStops.pages[0])
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('advances .docx text to a stored bar tab stop position', async () => {
    expect(barTabStops.notices).toEqual([])
    const bar = lines()[1]
    expect(bar.text).toBe('Bar: value at the bar stop.')
    expect(bar.fragments.map((fragment) => fragment.text)).toEqual([
      'Bar:',
      'value at the bar stop.',
    ])
    expectNear(bar.fragments[0].xPt, 72.1)
    expectNear(bar.fragments[1].xPt, 216.1)
    const body =
      '<w:p><w:pPr><w:tabs><w:tab w:val="bar" w:pos="2880"/></w:tabs></w:pPr>' +
      '<w:r><w:t>Bar:</w:t><w:tab/><w:t>value</w:t></w:r></w:p>'
    const result = await layoutDocument(
      buildDocx({
        body,
        widthTwips: 12240,
        heightTwips: 15840,
        margins: { left: 1440, right: 1440, top: 1440, bottom: 1440 },
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const built = pageLines(result.pages[0])[0]
    expect(built.fragments.map((fragment) => fragment.text)).toEqual(['Bar:', 'value'])
    expectNear(built.fragments[1].xPt, 216.1)
  })

  it('orders .docx bar tab stops with other custom stops', async () => {
    const ordered = lines()[2]
    expect(ordered.text).toBe('Bar then left: middle end')
    expect(ordered.fragments.map((fragment) => fragment.text)).toEqual([
      'Bar then left:',
      'middle',
      'end',
    ])
    expectNear(ordered.fragments[0].xPt, 72.1)
    expectNear(ordered.fragments[1].xPt, 216.1)
    expectNear(ordered.fragments[2].xPt, 288.1)
    const body =
      '<w:p><w:pPr><w:tabs>' +
      '<w:tab w:val="bar" w:pos="2880"/><w:tab w:val="left" w:pos="4320"/>' +
      '</w:tabs></w:pPr>' +
      '<w:r><w:t>Bar then left:</w:t><w:tab/><w:t>middle</w:t><w:tab/><w:t>end</w:t></w:r></w:p>'
    const result = await layoutDocument(
      buildDocx({
        body,
        widthTwips: 12240,
        heightTwips: 15840,
        margins: { left: 1440, right: 1440, top: 1440, bottom: 1440 },
      }),
      fonts,
    )
    const built = pageLines(result.pages[0])[0]
    expect(built.fragments.map((fragment) => fragment.text)).toEqual([
      'Bar then left:',
      'middle',
      'end',
    ])
    expectNear(built.fragments[1].xPt, 216.1)
    expectNear(built.fragments[2].xPt, 288.1)
  })

  it('keeps .docx layout unchanged around bar tab stops', () => {
    expect(barTabStops.pages).toHaveLength(1)
    expect(barTabStops.notices).toEqual([])
    expect(comparePages(barTabStops.pages, barTabStopsRef)).toEqual([])
    expect(lines().map((line) => line.text)).toEqual(
      barTabStopsRef.pages[0].lines.map((line) => line.text),
    )
    expect(lines()[0].text).toBe('Before bar tabs.')
    expect(lines()[3].text).toBe('After bar tabs.')
  })
})

describe('docx inherited tab stops layout against the reference', () => {
  const lines = () => pageLines(inheritedTabStops.pages[0])
  const line = (text: string) => lines().find((candidate) => candidate.text === text)!
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('combines inherited and direct .docx tab stops', () => {
    expect(inheritedTabStops.pages).toHaveLength(1)
    expect(inheritedTabStops.notices).toEqual([])
    const combined = line('A B C')
    expect(combined.fragments.map((fragment) => fragment.text)).toEqual(['A', 'B', 'C'])
    expectNear(combined.fragments[0].xPt, 72.1)
    expectNear(combined.fragments[1].xPt, 216.1)
    expectNear(combined.fragments[2].xPt, 288.1)
  })

  it('clears inherited .docx tab stops', () => {
    const cleared = line('D E F')
    expect(cleared.fragments.map((fragment) => fragment.text)).toEqual(['D', 'E', 'F'])
    expectNear(cleared.fragments[0].xPt, 72.1)
    expectNear(cleared.fragments[1].xPt, 288.1)
    expectNear(cleared.fragments[2].xPt, 320.25)
  })

  it('uses style-only .docx tab stops', () => {
    const inherited = line('G H I')
    expect(inherited.fragments.map((fragment) => fragment.text)).toEqual(['G', 'H', 'I'])
    expectNear(inherited.fragments[0].xPt, 72.1)
    expectNear(inherited.fragments[1].xPt, 216.1)
    expectNear(inherited.fragments[2].xPt, 249.35)
  })

  it('keeps .docx layout unchanged around inherited tab stops', () => {
    expect(inheritedTabStops.pages).toHaveLength(1)
    expect(inheritedTabStops.notices).toEqual([])
    expect(comparePages(inheritedTabStops.pages, inheritedTabStopsRef)).toEqual([])
    expect(lines().map((candidate) => candidate.text)).toEqual(
      inheritedTabStopsRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
    expect(lines()[0].text).toBe('Before inherited tabs.')
    expect(lines()[4].text).toBe('After inherited tabs.')
  })

  it('draws builder .docx inherited and cleared tab stops', async () => {
    const styles = DEFAULT_STYLES.replace(
      '</w:styles>',
      '<w:style w:type="paragraph" w:styleId="TabStyle"><w:name w:val="TabStyle"/>' +
        '<w:basedOn w:val="Normal"/><w:pPr><w:tabs>' +
        '<w:tab w:val="left" w:pos="2880"/></w:tabs></w:pPr></w:style></w:styles>',
    )
    const body =
      '<w:p><w:pPr><w:pStyle w:val="TabStyle"/><w:tabs>' +
      '<w:tab w:val="left" w:pos="4320"/></w:tabs></w:pPr>' +
      '<w:r><w:t>A</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>B</w:t></w:r>' +
      '<w:r><w:tab/></w:r><w:r><w:t>C</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pStyle w:val="TabStyle"/><w:tabs>' +
      '<w:tab w:val="clear" w:pos="2880"/><w:tab w:val="left" w:pos="4320"/>' +
      '</w:tabs></w:pPr>' +
      '<w:r><w:t>D</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>E</w:t></w:r>' +
      '<w:r><w:tab/></w:r><w:r><w:t>F</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pStyle w:val="TabStyle"/></w:pPr>' +
      '<w:r><w:t>G</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>H</w:t></w:r>' +
      '<w:r><w:tab/></w:r><w:r><w:t>I</w:t></w:r></w:p>'
    const result = await layoutDocument(
      buildDocx({
        body,
        styles,
        widthTwips: 12240,
        heightTwips: 15840,
        margins: { left: 1440, right: 1440, top: 1440, bottom: 1440 },
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const built = pageLines(result.pages[0])
    expect(built.map((candidate) => candidate.text)).toEqual(['A B C', 'D E F', 'G H I'])
    expectNear(built[0].fragments[1].xPt, 216.1)
    expectNear(built[0].fragments[2].xPt, 288.1)
    expectNear(built[1].fragments[1].xPt, 288.1)
    expectNear(built[1].fragments[2].xPt, 320.25)
    expectNear(built[2].fragments[1].xPt, 216.1)
    expectNear(built[2].fragments[2].xPt, 249.35)
  })
})

describe('docx table row splitting layout against the reference', () => {
  const linesOfPage = (pageIndex: number) =>
    pageLines(tableRowSplitting.pages[pageIndex]).map((line) => line.text)

  it('splits .docx table rows across pages at line boundaries', () => {
    expect(tableRowSplitting.pages).toHaveLength(3)
    expect(tableRowSplitting.notices).toEqual([])
    expect(linesOfPage(0)).toContain('Split cell line 1. Split B')
    expect(linesOfPage(0)).toContain('Split cell line 24.')
    expect(linesOfPage(0)).not.toContain('Split cell line 25.')
    expect(linesOfPage(1)).toContain('Split cell line 25.')
    expect(linesOfPage(1)).toContain('Split cell line 51.')
    expect(linesOfPage(1)).not.toContain('Split cell line 52.')
    expect(linesOfPage(2)).toContain('Split cell line 52.')
    expect(linesOfPage(2)).toContain('Split cell line 56.')
  })

  it('repeats .docx header rows above split row continuations', () => {
    for (const pageIndex of [1, 2]) {
      expect(linesOfPage(pageIndex)[0]).toBe('Split header A Split header B')
      expect(linesOfPage(pageIndex)[1]).toMatch(/^Split cell line (25|52)\.$/)
    }
  })

  it('keeps cantSplit and exact-height .docx table rows whole', () => {
    const page1 = pageLines(tableRowSplitting.pages[0])
    const exact = page1.find((line) => line.text === 'Exact short A Exact B')!
    const split = page1.find((line) => line.text === 'Split cell line 1. Split B')!
    expect(exact.baselinePt).toBeCloseTo(128.65, 1)
    expect(split.baselinePt - exact.baselinePt).toBeCloseTo(60, 1)
    expect(
      tableRowSplitting.pages.some(
        (page, index) =>
          index !== 2 && pageLines(page).some((line) => line.text.startsWith('Whole cell line')),
      ),
    ).toBe(false)
    expect(linesOfPage(2)).toContain('Whole cell line 1. Whole B')
    expect(linesOfPage(2)).toContain('Whole cell line 6.')
  })

  it('keeps .docx layout unchanged around split table rows', () => {
    expect(tableRowSplitting.notices).toEqual([])
    expect(comparePages(tableRowSplitting.pages, tableRowSplittingRef)).toEqual([])
    expect(tableRowSplitting.pages.map((page) => pageLines(page).map((line) => line.text))).toEqual(
      tableRowSplittingRef.pages.map((page) => page.lines.map((line) => line.text)),
    )
    expect(rectsOf(tableRowSplitting, 0, '#fff2cc').length).toBeGreaterThan(0)
    expect(rectsOf(tableRowSplitting, 1, '#fff2cc').length).toBeGreaterThan(0)
    expect(rectsOf(tableRowSplitting, 2, '#fff2cc').length).toBeGreaterThan(0)
  })
})

describe('docx vertically merged split-row layout against the reference', () => {
  it('splits .docx rows with vertically merged cells across pages', () => {
    expect(verticalMergeRowSplitting.pages).toHaveLength(3)
    expect(verticalMergeRowSplitting.notices).toEqual([])
    const page1 = pageLines(verticalMergeRowSplitting.pages[0])
    const page2 = pageLines(verticalMergeRowSplitting.pages[1])
    const page3 = pageLines(verticalMergeRowSplitting.pages[2])
    expect(page1).toHaveLength(28)
    expect(page1[0].text).toBe('Before merge table.')
    expect(page1[1].text).toBe('Merged top Split line 1.')
    expect(page1[1].fragments[0].xPt).toBeCloseTo(95.15, 1)
    expect(page1[1].fragments[1].xPt).toBeCloseTo(255.15, 1)
    expect(page1[27].text).toBe('Split line 27.')
    expect(page2).toHaveLength(28)
    expect(page2[0].text).toBe('Split line 28.')
    expect(page2[0].baselinePt).toBeCloseTo(83.2, 1)
    expect(page2[27].text).toBe('Split line 55.')
    expect(page3).toHaveLength(4)
    expect(page3[0].text).toBe('Split line 56.')
    expect(page3[0].baselinePt).toBeCloseTo(83.2, 1)
    expect(page3[1].text).toBe('Second right')
    expect(page3[1].baselinePt).toBeCloseTo(106.15, 1)
    expect(page3[2].text).toBe('After merge left After merge right')
    expect(page3[2].fragments[0].xPt).toBeCloseTo(95.15, 1)
    expect(page3[2].fragments[1].xPt).toBeCloseTo(255.15, 1)
    expect(page3[3].text).toBe('After merge table.')
    expect(page3[3].baselinePt).toBeCloseTo(152.05, 1)
  })

  it('continues .docx vertically merged cell borders and shading across split pages', () => {
    for (const pageIndex of [0, 1, 2]) {
      const mergedShading = rectsOf(verticalMergeRowSplitting, pageIndex, '#d9e2f3')
      expect(mergedShading.length).toBeGreaterThan(0)
      expect(mergedShading[0].xPt).toBeCloseTo(89.75, 1)
      expect(mergedShading[0].widthPt).toBeCloseTo(160, 1)
      expect(
        linesOf(verticalMergeRowSplitting, pageIndex).some(
          (line) =>
            line.color === '#000000' &&
            Math.abs(line.x1Pt - 89.75) < 0.1 &&
            Math.abs(line.x2Pt - 89.75) < 0.1 &&
            Math.abs(line.y1Pt - (pageIndex === 0 ? 94.5 : 72)) < 0.1,
        ),
      ).toBe(true)
      const splitShading = rectsOf(verticalMergeRowSplitting, pageIndex, '#fff2cc')
      expect(splitShading).toHaveLength(1)
      expect(splitShading[0].xPt).toBeCloseTo(249.75, 1)
      expect(splitShading[0].widthPt).toBeCloseTo(240, 1)
    }
    const lastMerged = rectsOf(verticalMergeRowSplitting, 2, '#d9e2f3')
    const continuation = lastMerged[lastMerged.length - 1]
    expect(continuation.yPt).toBeCloseTo(94.95, 1)
    expect(continuation.yPt + continuation.heightPt).toBeCloseTo(117.9, 1)
  })

  it('keeps .docx layout unchanged around vertically merged split rows', () => {
    expect(verticalMergeRowSplitting.pages).toHaveLength(3)
    expect(verticalMergeRowSplitting.notices).toEqual([])
    expect(comparePages(verticalMergeRowSplitting.pages, verticalMergeRowSplittingRef)).toEqual([])
    expect(
      verticalMergeRowSplitting.pages.map((page) => pageLines(page).map((line) => line.text)),
    ).toEqual(verticalMergeRowSplittingRef.pages.map((page) => page.lines.map((line) => line.text)))
  })

  it('splits a builder .docx row with vertically merged cells across pages', async () => {
    const splitLines = Array.from({ length: 56 }, (_, index) =>
      textParagraph(`Builder split line ${index + 1}.`),
    ).join('')
    const table = tableXml(
      [
        tableRow([
          tableCell(
            textParagraph('Builder merged'),
            '<w:tcW w:w="3200" w:type="dxa"/><w:vMerge w:val="restart"/><w:shd w:val="clear" w:color="auto" w:fill="D9E2F3"/>',
          ),
          tableCell(
            splitLines,
            '<w:tcW w:w="4800" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="FFF2CC"/>',
          ),
        ]),
        tableRow([
          tableCell(textParagraph(''), '<w:tcW w:w="3200" w:type="dxa"/><w:vMerge/>'),
          tableCell(textParagraph('Builder second'), '<w:tcW w:w="4800" w:type="dxa"/>'),
        ]),
      ],
      {
        grid: [3200, 4800],
        tblPr: '<w:tblW w:w="8000" w:type="dxa"/><w:tblLayout w:type="fixed"/>',
      },
    )
    const body = textParagraph('Builder before.') + table + textParagraph('Builder after.')
    const result = await layoutDocument(
      buildDocx({
        body,
        widthTwips: 12240,
        heightTwips: 15840,
        margins: { left: 1800, right: 1440, top: 1440, bottom: 1440 },
      }),
      fonts,
    )
    expect(result.pages).toHaveLength(3)
    expect(result.notices).toEqual([])
    const pages = result.pages.map((page) => pageLines(page))
    expect(pages[0][1].text).toBe('Builder merged Builder split line 1.')
    expect(pages[0][pages[0].length - 1].text).toBe('Builder split line 27.')
    expect(pages[1][0].text).toBe('Builder split line 28.')
    expect(pages[1][pages[1].length - 1].text).toBe('Builder split line 55.')
    expect(pages[2].map((line) => line.text)).toEqual([
      'Builder split line 56.',
      'Builder second',
      'Builder after.',
    ])
    for (const pageIndex of [0, 1, 2]) {
      expect(rectsOf(result, pageIndex, '#d9e2f3').length).toBeGreaterThan(0)
      expect(rectsOf(result, pageIndex, '#fff2cc').length).toBeGreaterThan(0)
    }
  })
})

describe('docx tracked changes layout against the reference', () => {
  const lines = () => pageLines(trackedChanges.pages[0])
  const revisedLine = () => lines()[1]
  const fragment = (text: string) => revisedLine().fragments.find((entry) => entry.text === text)!

  it('draws .docx inserted text with author colour and underline', () => {
    expect(trackedChanges.pages).toHaveLength(1)
    expect(trackedChanges.notices).toEqual([])
    expect(fragment('AliceInsert')).toMatchObject({
      color: '#c69200',
      underline: true,
      strike: false,
      bold: true,
      italic: false,
    })
  })

  it('draws .docx deleted text with author colour and strike-through', () => {
    expect(fragment('AliceDelete')).toMatchObject({
      color: '#c69200',
      underline: false,
      strike: true,
      bold: false,
      italic: true,
    })
  })

  it('uses distinct .docx revision colours for different authors', () => {
    const alice = fragment('AliceInsert')
    const bob = fragment('BobInsert')
    expect(alice.color).toBe('#c69200')
    expect(bob.color).toBe('#0646a2')
    expect(alice.color).not.toBe(bob.color)
    expect(fragment('BobDelete')).toMatchObject({
      color: '#0646a2',
      underline: false,
      strike: true,
    })
  })

  it('keeps .docx layout unchanged around tracked insertions and deletions', () => {
    expect(trackedChanges.pages).toHaveLength(1)
    expect(trackedChanges.notices).toEqual([])
    expect(comparePages(trackedChanges.pages, trackedChangesRef)).toEqual([])
    expect(lines().map((line) => line.text)).toEqual(
      trackedChangesRef.pages[0].lines.map((line) => line.text),
    )
    expect(revisedLine().fragments.map((entry) => entry.text)).toEqual([
      'Start ',
      'AliceInsert',
      ' mid ',
      'AliceDelete',
      ' then ',
      'BobInsert',
      ' end ',
      'BobDelete',
      '.',
    ])
    expect(fragment('Start ').color).toBeUndefined()
    expect(fragment('Start ')).toMatchObject({ underline: false, strike: false })
  })

  it('draws builder .docx insertions and deletions with revision marks', async () => {
    const body =
      '<w:p>' +
      '<w:ins w:id="1" w:author="First" w:date="2026-12-21T00:00:00Z">' +
      '<w:r><w:rPr><w:b/></w:rPr><w:t>Added</w:t></w:r></w:ins>' +
      '<w:r><w:t xml:space="preserve"> plain </w:t></w:r>' +
      '<w:del w:id="2" w:author="Second" w:date="2026-12-21T00:00:00Z">' +
      '<w:r><w:rPr><w:i/></w:rPr><w:delText>Removed</w:delText></w:r></w:del>' +
      '</w:p>'
    const result = await layoutDocument(buildDocx({ body }), fonts)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments.find((entry) => entry.text === 'Added')).toMatchObject({
      color: '#c69200',
      underline: true,
      strike: false,
      bold: true,
    })
    expect(fragments.find((entry) => entry.text === 'Removed')).toMatchObject({
      color: '#0646a2',
      underline: false,
      strike: true,
      italic: true,
    })
    expect(fragments.find((entry) => entry.text === ' plain ')).toMatchObject({
      underline: false,
      strike: false,
    })
    expect(fragments.find((entry) => entry.text === ' plain ')?.color).toBeUndefined()
  })
})

describe('docx table and story tracked changes layout against the reference', () => {
  const lines = () => pageLines(trackedChangesStories.pages[0])
  const line = (text: string) => lines().find((candidate) => candidate.text === text)!
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('draws .docx tracked insertions and deletions in table cells', () => {
    expect(trackedChangesStories.pages).toHaveLength(1)
    expect(trackedChangesStories.notices).toEqual([])
    const cell = line('Cell: Cell insert / Cell delete.')
    expect(cell.fragments.find((fragment) => fragment.text === 'Cell insert')).toMatchObject({
      color: '#c69200',
      underline: true,
      strike: false,
    })
    expect(cell.fragments.find((fragment) => fragment.text === 'Cell delete')).toMatchObject({
      color: '#0646a2',
      underline: false,
      strike: true,
    })
    expectNear(cell.xPt, 77.25)
    expectNear(cell.fragments.find((fragment) => fragment.text === 'Cell insert')!.xPt, 99.05)
    expectNear(cell.fragments.find((fragment) => fragment.text === 'Cell delete')!.xPt, 152.7)
  })

  it('draws .docx tracked insertions and deletions in headers and footers', () => {
    const header = lines()[0]
    expect(header.text).toBe('Header: Header insert / Header delete.')
    expect(header.fragments.find((fragment) => fragment.text === 'Header insert')).toMatchObject({
      color: '#c69200',
      underline: true,
      strike: false,
    })
    expect(header.fragments.find((fragment) => fragment.text === 'Header delete')).toMatchObject({
      color: '#0646a2',
      underline: false,
      strike: true,
    })
    const footer = lines()[lines().length - 1]
    expect(footer.text).toBe('Footer: Footer insert / Footer delete.')
    expect(footer.fragments.find((fragment) => fragment.text === 'Footer insert')).toMatchObject({
      color: '#0646a2',
      underline: true,
      strike: false,
    })
    expect(footer.fragments.find((fragment) => fragment.text === 'Footer delete')).toMatchObject({
      color: '#c69200',
      underline: false,
      strike: true,
    })
    expectNear(header.xPt, 72.1)
    expectNear(footer.xPt, 72.1)
  })

  it('keeps .docx layout unchanged around table and story tracked changes', () => {
    expect(trackedChangesStories.pages).toHaveLength(1)
    expect(trackedChangesStories.notices).toEqual([])
    expect(comparePages(trackedChangesStories.pages, trackedChangesStoriesRef)).toEqual([])
    expect(lines().map((candidate) => candidate.text)).toEqual(
      trackedChangesStoriesRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
  })

  it('draws builder .docx table and story tracked revisions', async () => {
    const body = tableXml([
      tableRow([
        tableCell(
          '<w:p><w:ins w:id="1" w:author="First" w:date="2026-12-21T00:00:00Z">' +
            '<w:r><w:t>Cell add</w:t></w:r></w:ins>' +
            '<w:r><w:t xml:space="preserve"> / </w:t></w:r>' +
            '<w:del w:id="2" w:author="Second" w:date="2026-12-21T00:00:00Z">' +
            '<w:r><w:delText>Cell drop</w:delText></w:r></w:del></w:p>',
        ),
      ]),
    ])
    const headerXml = headerFooterXml(
      'header',
      '<w:p><w:ins w:id="3" w:author="First" w:date="2026-12-21T00:00:00Z">' +
        '<w:r><w:t>Head add</w:t></w:r></w:ins></w:p>',
    )
    const footerXml = headerFooterXml(
      'footer',
      '<w:p><w:del w:id="4" w:author="Second" w:date="2026-12-21T00:00:00Z">' +
        '<w:r><w:delText>Foot drop</w:delText></w:r></w:del></w:p>',
    )
    const result = await layoutDocument(buildDocx({ body, headerXml, footerXml }), fonts)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments.find((fragment) => fragment.text === 'Cell add')).toMatchObject({
      color: '#c69200',
      underline: true,
    })
    expect(fragments.find((fragment) => fragment.text === 'Cell drop')).toMatchObject({
      color: '#0646a2',
      strike: true,
    })
    expect(fragments.find((fragment) => fragment.text === 'Head add')).toMatchObject({
      color: '#c69200',
      underline: true,
    })
    expect(fragments.find((fragment) => fragment.text === 'Foot drop')).toMatchObject({
      color: '#0646a2',
      strike: true,
    })
  })
})

describe('docx tracked moves layout against the reference', () => {
  const moveLine = 'Moves: Alice from / Alice to / Bob from / Bob to.'
  const moves = () =>
    pageLines(trackedMoves.pages[0]).find((candidate) => candidate.text === moveLine)!
  const fragment = (text: string) => moves().fragments.find((candidate) => candidate.text === text)!
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('draws .docx moved-from text with green double strike-through', () => {
    expect(trackedMoves.pages).toHaveLength(1)
    expect(trackedMoves.notices).toEqual([])
    expect(fragment('Alice from')).toMatchObject({
      color: '#008000',
      strike: true,
      strikeStyle: 'double',
      underline: false,
    })
    expect(fragment('Bob from')).toMatchObject({
      color: '#008000',
      strike: true,
      strikeStyle: 'double',
      underline: false,
    })
    expectNear(fragment('Alice from').xPt, 125.45)
    expectNear(fragment('Bob from').xPt, 223.15)
  })

  it('draws .docx moved-to text with green double underline', () => {
    expect(fragment('Alice to')).toMatchObject({
      color: '#008000',
      underline: true,
      underlineStyle: 'double',
      strike: false,
    })
    expect(fragment('Bob to')).toMatchObject({
      color: '#008000',
      underline: true,
      underlineStyle: 'double',
      strike: false,
    })
    expectNear(fragment('Alice to').xPt, 180.45)
    expectNear(fragment('Bob to').xPt, 274.15)
  })

  it('uses green move markup for different authors', () => {
    const moveFragments = ['Alice from', 'Alice to', 'Bob from', 'Bob to'].map(fragment)
    expect(new Set(moveFragments.map((entry) => entry.color))).toEqual(new Set(['#008000']))
    expect(moveFragments.map((entry) => entry.color)).not.toContain('#c69200')
    expect(moveFragments.map((entry) => entry.color)).not.toContain('#0646a2')
  })

  it('keeps .docx layout unchanged around tracked moves', () => {
    expect(trackedMoves.pages).toHaveLength(1)
    expect(trackedMoves.notices).toEqual([])
    expect(comparePages(trackedMoves.pages, trackedMovesRef)).toEqual([])
    expect(pageLines(trackedMoves.pages[0]).map((candidate) => candidate.text)).toEqual(
      trackedMovesRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
    expect(moves().fragments.map((entry) => entry.text)).toEqual([
      'Moves: ',
      'Alice from',
      ' / ',
      'Alice to',
      ' / ',
      'Bob from',
      ' / ',
      'Bob to',
      '.',
    ])
  })
})

describe('docx superscript and subscript layout against the reference', () => {
  const lines = () => pageLines(superscriptSubscript.pages[0])
  const line = (text: string) => lines().find((candidate) => candidate.text === text)!
  const refLine = (text: string) =>
    superscriptSubscriptRef.pages[0].lines.find((candidate) => candidate.text === text)!
  const fragment = (lineText: string, text: string) =>
    line(lineText).fragments.find((candidate) => candidate.text.trim() === text)!
  const expectClose = (value: number | undefined, expected: number) => {
    expect(Math.abs((value ?? 0) - expected)).toBeLessThanOrEqual(0.1)
  }

  it('draws .docx superscript runs raised at reduced size', () => {
    expect(superscriptSubscript.pages).toHaveLength(1)
    expect(superscriptSubscript.notices).toEqual([])
    const sizes = line('Sizes: x2 and H2O at 11.')
    const sup = sizes.fragments.find((candidate) => candidate.text === '2')!
    expect(sup).toMatchObject({
      fontSizePt: 6.4,
      verticalAlign: 'superscript',
    })
    expectClose(sup.baselineShiftPt, -4.55)
    expect(sup.verticalOffsetPt).toBeLessThan(0)
    expect(sup.xPt).toBeCloseTo(103.95, 0)
  })

  it('draws .docx subscript runs lowered at reduced size', () => {
    const sizes = line('Sizes: x2 and H2O at 11.')
    const subscripts = sizes.fragments.filter(
      (candidate) => candidate.verticalAlign === 'subscript',
    )
    expect(subscripts).toHaveLength(1)
    expect(subscripts[0]).toMatchObject({
      text: '2',
      fontSizePt: 6.4,
      verticalAlign: 'subscript',
    })
    expectClose(subscripts[0].baselineShiftPt, 1.2)
    expect(subscripts[0].verticalOffsetPt).toBeGreaterThan(0)
    expect(subscripts[0].xPt).toBeCloseTo(135.8, 0)
  })

  it('scales .docx superscript and subscript runs across sizes in body, cells and stories', () => {
    const larger = line('Larger: X2 plus xn end.')
    expect(fragment('Larger: X2 plus xn end.', '2')).toMatchObject({
      fontSizePt: 9.3,
      verticalAlign: 'superscript',
    })
    expect(fragment('Larger: X2 plus xn end.', 'n')).toMatchObject({
      fontSizePt: 9.3,
      verticalAlign: 'subscript',
    })
    expectClose(fragment('Larger: X2 plus xn end.', '2').baselineShiftPt, -6.5)
    expectClose(fragment('Larger: X2 plus xn end.', 'n').baselineShiftPt, 1.7)
    expect(fragment('Larger: X2 plus xn end.', '2').xPt).toBeCloseTo(111.45, 0)
    expect(fragment('Larger: X2 plus xn end.', 'n').xPt).toBeCloseTo(144.2, 0)
    for (const [lineText, expected] of [
      ['Cell: m2 / an.', '2'],
      ['Header: e = mc2 and H2O.', '2'],
      ['Footer: f(x) / xi.', '(x)'],
    ] as const) {
      expect(fragment(lineText, expected)).toMatchObject({
        fontSizePt: 6.4,
        verticalAlign: 'superscript',
      })
    }
    expect(fragment('Cell: m2 / an.', 'n')).toMatchObject({
      fontSizePt: 6.4,
      verticalAlign: 'subscript',
    })
    expect(fragment('Footer: f(x) / xi.', 'i')).toMatchObject({
      fontSizePt: 6.4,
      verticalAlign: 'subscript',
    })
    expect(
      line('Cell: m2 / an.').fragments.find((candidate) => candidate.text === 'm2'),
    ).toBeUndefined()
    expect(larger.fragments.filter((candidate) => candidate.verticalAlign)).toHaveLength(2)
  })

  it('keeps .docx layout and wrapping unchanged around superscript and subscript runs', () => {
    expect(comparePages(superscriptSubscript.pages, superscriptSubscriptRef)).toEqual([])
    expect(lines().map((candidate) => candidate.text)).toEqual(
      superscriptSubscriptRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
    for (const referenceLine of superscriptSubscriptRef.pages[0].lines) {
      const ourLine = line(referenceLine.text)
      const ourFragments = ourLine.fragments.filter((candidate) => candidate.text.trim())
      expect(ourFragments.map((candidate) => candidate.text.trim())).toEqual(
        referenceLine.spans.map((span) => span.text),
      )
      for (const [index, referenceSpan] of referenceLine.spans.entries()) {
        const ourFragment = ourFragments[index]
        expect(Math.abs(ourFragment.xPt - referenceSpan.xPt)).toBeLessThanOrEqual(0.5)
        expect(ourFragment.fontSizePt).toBeCloseTo(referenceSpan.sizePt, 1)
        if (referenceSpan.baselineShiftPt !== undefined) {
          expectClose(ourFragment.baselineShiftPt, referenceSpan.baselineShiftPt)
          expect(ourFragment.verticalAlign).toBe(
            referenceSpan.baselineShiftPt < 0 ? 'superscript' : 'subscript',
          )
        } else {
          expect(ourFragment.verticalAlign).toBeUndefined()
          expect(ourFragment.baselineShiftPt).toBeUndefined()
          expect(ourFragment.fontSizePt).toBe(referenceSpan.sizePt)
        }
      }
    }
    expect(fragment('Format: Bold red and Italic hi.', 'Bold red')).toMatchObject({
      bold: true,
      color: '#c00000',
      verticalAlign: 'superscript',
    })
    expect(fragment('Format: Bold red and Italic hi.', 'Italic hi')).toMatchObject({
      italic: true,
      highlight: '#ffff00',
      verticalAlign: 'subscript',
    })
    expect(refLine('Format: Bold red and Italic hi.').spans[1].sizePt).toBe(6.4)
  })
})

describe('docx styled page borders layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const borderLines = (index: number, color: string) =>
    linesOf(pageBorderStyles, index).filter((line) => line.color === color)

  it('draws .docx dashed page borders', () => {
    expect(pageBorderStyles.pages).toHaveLength(3)
    expect(pageBorderStyles.notices).toEqual([])
    const lines = borderLines(0, '#ff0000')
    expect(lines).toHaveLength(4)
    expect(lines.every((line) => line.dash === 'dashed')).toBe(true)
    expectNear(Math.min(...lines.map((line) => line.x1Pt)), 24.5)
    expectNear(Math.max(...lines.map((line) => line.x2Pt)), 587.5)
    expectNear(Math.min(...lines.map((line) => line.y1Pt)), 24.5)
    expectNear(Math.max(...lines.map((line) => line.y2Pt)), 767.5)
  })

  it('draws .docx dotted page borders', () => {
    const lines = borderLines(1, '#00b050')
    expect(lines).toHaveLength(4)
    expect(lines.every((line) => line.dash === 'dotted')).toBe(true)
    expectNear(Math.min(...lines.map((line) => line.x1Pt)), 24.5)
    expectNear(Math.max(...lines.map((line) => line.y2Pt)), 767.5)
  })

  it('draws .docx double page borders', () => {
    const lines = borderLines(2, '#0000ff')
    expect(lines).toHaveLength(8)
    expect(lines.every((line) => line.dash === undefined)).toBe(true)
    expectNear(Math.min(...lines.map((line) => line.x1Pt)), 24.5)
    expectNear(
      Math.min(...lines.filter((line) => line.x1Pt === line.x2Pt).map((line) => line.x1Pt)),
      24.5,
    )
    expectNear(Math.max(...lines.map((line) => line.x2Pt)), 587.5)
    expectNear(Math.max(...lines.map((line) => line.y2Pt)), 767.5)
    const verticalXs = lines
      .filter((line) => line.x1Pt === line.x2Pt)
      .map((line) => line.x1Pt)
      .sort((a, b) => a - b)
    expect(verticalXs).toHaveLength(4)
    expectNear(verticalXs[0], 24.5)
    expectNear(verticalXs[1], 26.5)
    expectNear(verticalXs[2], 585.5)
    expectNear(verticalXs[3], 587.5)
  })

  it('keeps .docx page layout unchanged around styled page borders', () => {
    expect(comparePages(pageBorderStyles.pages, pageBorderStylesRef)).toEqual([])
    expect(pageLines(pageBorderStyles.pages[0])[0].text).toBe('Dashed page border.')
    expect(pageLines(pageBorderStyles.pages[1])[0].text).toBe('Dotted page border.')
    expect(pageLines(pageBorderStyles.pages[2])[0].text).toBe('Double page border.')
  })
})

describe('docx page borders layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('draws .docx solid page borders around pages', () => {
    expect(pageBorders.pages).toHaveLength(2)
    expect(pageBorders.notices).toEqual([])
    const lines = linesOf(pageBorders, 0).filter((line) => line.color === '#ff0000')
    expect(lines).toHaveLength(4)
    expect(lines.every((line) => line.widthPt === 1)).toBe(true)
    const top = lines.find((line) => line.y1Pt === line.y2Pt && line.y1Pt < 100)!
    const bottom = lines.find((line) => line.y1Pt === line.y2Pt && line.y1Pt > 700)!
    const left = lines.find((line) => line.x1Pt === line.x2Pt && line.x1Pt < 100)!
    const right = lines.find((line) => line.x1Pt === line.x2Pt && line.x1Pt > 500)!
    expectNear(top.y1Pt, 24.5)
    expectNear(top.x1Pt, 24.5)
    expectNear(top.x2Pt, 587.5)
    expectNear(bottom.y1Pt, 767.5)
    expectNear(left.x1Pt, 24.5)
    expectNear(right.x1Pt, 587.5)
  })

  it('repeats .docx page borders on every section page', () => {
    for (let index = 0; index < pageBorders.pages.length; index += 1) {
      const lines = linesOf(pageBorders, index).filter((line) => line.color === '#ff0000')
      expect(lines).toHaveLength(4)
      expectNear(Math.min(...lines.map((line) => line.x1Pt)), 24.5)
      expectNear(Math.max(...lines.map((line) => line.x2Pt)), 587.5)
      expectNear(Math.min(...lines.map((line) => line.y1Pt)), 24.5)
      expectNear(Math.max(...lines.map((line) => line.y2Pt)), 767.5)
    }
  })

  it('keeps .docx page layout unchanged around page borders', () => {
    expect(comparePages(pageBorders.pages, pageBordersRef)).toEqual([])
    expect(pageLines(pageBorders.pages[0])[0].text).toBe('First page body text.')
    expect(pageLines(pageBorders.pages[1])[0].text).toBe('Second page bordered text.')
    for (const page of pageBorders.pages) {
      expectNear(pageLines(page)[0].xPt, 72.1)
      expectNear(pageLines(page)[0].baselinePt, 82.7)
    }
  })
})

describe('docx table indent layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const lines = () => pageLines(tableIndent.pages[0])
  const line = (text: string) => lines().find((candidate) => candidate.text === text)!

  it('draws .docx indented left-aligned tables', () => {
    expect(tableIndent.pages).toHaveLength(1)
    expect(tableIndent.notices).toEqual([])
    expectNear(line('Left indent.').xPt, 108.1)
    const borders = linesOf(tableIndent, 0).filter((shape) => shape.color === '#000000')
    expect(
      borders.some((shape) => shape.x1Pt === shape.x2Pt && Math.abs(shape.x1Pt - 102.6) <= 0.5),
    ).toBe(true)
  })

  it('keeps center and right aligned .docx tables positioned by alignment', () => {
    expectNear(line('Center indent.').xPt, 236.5)
    expectNear(line('Right indent.').xPt, 395.5)
    const borders = linesOf(tableIndent, 0).filter((shape) => shape.color === '#000000')
    expect(
      borders.some((shape) => shape.x1Pt === shape.x2Pt && Math.abs(shape.x1Pt - 231) <= 0.5),
    ).toBe(true)
    expect(
      borders.some((shape) => shape.x1Pt === shape.x2Pt && Math.abs(shape.x1Pt - 390) <= 0.5),
    ).toBe(true)
  })

  it('preserves .docx table layout and wrapping with table indent', () => {
    expect(comparePages(tableIndent.pages, tableIndentRef)).toEqual([])
    expect(lines().map((candidate) => candidate.text)).toEqual(
      tableIndentRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
    expectNear(line('Before indented tables.').baselinePt, 82.7)
    expectNear(line('After indented tables.').baselinePt, 220.55)
  })
})

describe('docx cell border clearing layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const allLines = () => linesOf(cellBorderClearing, 0)
  const horizontalAt = (lines: ReturnType<typeof allLines>, y: number) =>
    lines.filter(
      (line) => Math.abs(line.y1Pt - line.y2Pt) <= 0.01 && Math.abs(line.y1Pt - y) <= 0.5,
    )
  const verticalAt = (lines: ReturnType<typeof allLines>, x: number) =>
    lines.filter(
      (line) => Math.abs(line.x1Pt - line.x2Pt) <= 0.01 && Math.abs(line.x1Pt - x) <= 0.5,
    )

  it('clears .docx table cell border edges with nil and none values', () => {
    expect(cellBorderClearing.pages).toHaveLength(1)
    expect(cellBorderClearing.notices).toEqual([])
    const lines = allLines()
    expect(lines.every((line) => line.color === '#ff0000' && line.widthPt === 1.5)).toBe(true)
    const firstTable = lines.filter((line) => Math.max(line.y1Pt, line.y2Pt) < 120)
    const top = horizontalAt(firstTable, 85.45)
    expect(top).toHaveLength(1)
    expectNear(top[0].x1Pt, 222)
    expectNear(top[0].x2Pt, 372)
    const bottom = horizontalAt(firstTable, 115.25)
    expect(bottom).toHaveLength(1)
    expectNear(bottom[0].x1Pt, 72)
    expectNear(bottom[0].x2Pt, 222)
    const left = verticalAt(firstTable, 72)
    expect(left).toHaveLength(1)
    expectNear(left[0].y1Pt, 100.35)
    expectNear(left[0].y2Pt, 115.25)
    const right = verticalAt(firstTable, 372)
    expect(right).toHaveLength(1)
    expectNear(right[0].y1Pt, 85.45)
    expectNear(right[0].y2Pt, 100.35)
    const control = lines.filter((line) => Math.min(line.y1Pt, line.y2Pt) >= 120)
    const controlTop = horizontalAt(control, 130.3)
    expect(controlTop).toHaveLength(2)
    expectNear(Math.min(...controlTop.map((line) => line.x1Pt)), 71.25)
    expectNear(Math.max(...controlTop.map((line) => line.x2Pt)), 371.25)
    const controlLeft = verticalAt(control, 71.25)
    expect(controlLeft).toHaveLength(2)
    const controlRight = verticalAt(control, 371.25)
    expect(controlRight).toHaveLength(2)
  })

  it('keeps .docx table layout unchanged around cleared cell borders', () => {
    expect(comparePages(cellBorderClearing.pages, cellBorderClearingRef)).toEqual([])
    const page = pageLines(cellBorderClearing.pages[0])
    expect(page).toHaveLength(7)
    expect(page.map((line) => line.text)).toEqual(
      cellBorderClearingRef.pages[0].lines.map((line) => line.text),
    )
    expectNear(page[0].xPt, 72.1)
    expectNear(page[0].baselinePt, 82.7)
    expectNear(page[1].xPt, 77.5)
    expectNear(page[1].baselinePt, 97.65)
    expectNear(page[4].xPt, 76.75)
    expectNear(page[4].baselinePt, 142.5)
    expectNear(page[6].baselinePt, 172.4)
  })
})

describe('docx row table property exceptions layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const allLines = () => linesOf(rowTableExceptions, 0)
  const borderLines = (color: string) => allLines().filter((line) => line.color === color)
  const horizontal = (color: string, y: number) =>
    borderLines(color).filter(
      (line) => Math.abs(line.y1Pt - line.y2Pt) <= 0.01 && Math.abs(line.y1Pt - y) <= 0.5,
    )
  const vertical = (color: string, x: number) =>
    borderLines(color).filter(
      (line) => Math.abs(line.x1Pt - line.x2Pt) <= 0.01 && Math.abs(line.x1Pt - x) <= 0.5,
    )

  it('applies .docx row table border exceptions to row cells', () => {
    expect(rowTableExceptions.pages).toHaveLength(1)
    expect(rowTableExceptions.notices).toEqual([])
    expect(allLines().every((line) => line.widthPt === 1)).toBe(true)
    const topRed = horizontal('#ff0000', 85.45)
    expect(topRed).toHaveLength(2)
    expectNear(Math.min(...topRed.map((line) => line.x1Pt)), 71.5)
    expectNear(Math.max(...topRed.map((line) => line.x2Pt)), 371.5)
    const blue = borderLines('#0000ff')
    expect(blue).toHaveLength(4)
    expect(blue.every((line) => Math.abs(line.y1Pt - line.y2Pt) <= 0.01)).toBe(true)
    expect(blue.every((line) => Math.abs(line.y1Pt - 99.85) <= 0.5)).toBe(true)
    expectNear(Math.min(...blue.map((line) => line.x1Pt)), 71.5)
    expectNear(Math.max(...blue.map((line) => line.x2Pt)), 371.5)
    const green = borderLines('#00b050')
    expect(green.every((line) => Math.abs(line.x1Pt - line.x2Pt) <= 0.01)).toBe(true)
    expect(green.every((line) => Math.abs(line.y1Pt - 99.85) <= 0.5)).toBe(true)
    expect(green.every((line) => Math.abs(line.y2Pt - 114.25) <= 0.5)).toBe(true)
    expectNear(Math.min(...green.map((line) => line.x1Pt)), 71.5)
    expectNear(Math.max(...green.map((line) => line.x1Pt)), 221.5)
    const purple = borderLines('#7030a0')
    expect(purple).toHaveLength(1)
    expect(purple[0].x1Pt).toBeCloseTo(371.5, 1)
    expectNear(Math.min(purple[0].y1Pt, purple[0].y2Pt), 99.85)
    expectNear(Math.max(purple[0].y1Pt, purple[0].y2Pt), 114.25)
    const interiorRed = horizontal('#ff0000', 114.25)
    expect(interiorRed).toHaveLength(4)
    expect(horizontal('#ed7d31', 114.25)).toHaveLength(0)
    const bottomOrange = horizontal('#ed7d31', 128.65)
    expect(bottomOrange).toHaveLength(2)
    expectNear(Math.min(...bottomOrange.map((line) => line.x1Pt)), 71.5)
    expectNear(Math.max(...bottomOrange.map((line) => line.x2Pt)), 371.5)
    expect(vertical('#ff0000', 71.5)).toHaveLength(2)
    expect(vertical('#ff0000', 221.5)).toHaveLength(4)
    expect(vertical('#ff0000', 371.5)).toHaveLength(2)
  })

  it('applies .docx row table cell margin exceptions to row cells', () => {
    const lines = pageLines(rowTableExceptions.pages[0])
    expect(lines).toHaveLength(5)
    expectNear(lines[1].xPt, 76.6)
    expectNear(lines[1].baselinePt, 97.15)
    expectNear(lines[2].xPt, 107.6)
    expectNear(lines[2].baselinePt, 111.65)
    expectNear(lines[3].xPt, 89.6)
    expectNear(lines[3].baselinePt, 126.1)
    expectNear(lines[4].xPt, 72.1)
    expectNear(lines[4].baselinePt, 140.5)
    expectNear(Math.min(...allLines().map((line) => Math.min(line.x1Pt, line.x2Pt))), 71.5)
    expectNear(Math.max(...allLines().map((line) => Math.max(line.x1Pt, line.x2Pt))), 371.5)
  })

  it('keeps .docx table layout unchanged around row table property exceptions', () => {
    expect(comparePages(rowTableExceptions.pages, rowTableExceptionsRef)).toEqual([])
    expect(pageLines(rowTableExceptions.pages[0]).map((line) => line.text)).toEqual(
      rowTableExceptionsRef.pages[0].lines.map((line) => line.text),
    )
    expectNear(pageLines(rowTableExceptions.pages[0])[0].baselinePt, 82.7)
    expectNear(pageLines(rowTableExceptions.pages[0])[3].baselinePt, 126.05)
  })
})

describe('docx line numbering layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const linesOfPage = (result: LayoutResult, index: number) => pageLines(result.pages[index])

  it('draws .docx line numbers beside body paragraphs', () => {
    expect(lineNumbering.pages).toHaveLength(2)
    expect(lineNumbering.notices).toEqual([])
    const one = linesOfPage(lineNumbering, 0)
    const two = linesOfPage(lineNumbering, 1)
    expect(one.map((line) => line.text)).toEqual([
      '2 First numbered line.',
      '4 Third numbered line.',
      'Cell one. Cell two.',
      'After table line.',
    ])
    expectNear(one[0].xPt, 30.55)
    expectNear(one[0].baselinePt, 82.7)
    expectNear(one[1].xPt, 30.55)
    expectNear(one[1].baselinePt, 109.6)
    expectNear(one[2].xPt, 76.6)
    expectNear(one[2].baselinePt, 124.05)
    expectNear(one[3].xPt, 72.1)
    expectNear(one[3].baselinePt, 138.5)
    expect(two.map((line) => line.text)).toEqual(['6 Page two first.', 'Page two second.'])
    expectNear(two[0].xPt, 30.55)
    expectNear(two[0].baselinePt, 82.7)
    expectNear(two[1].xPt, 72.1)
    expectNear(two[1].baselinePt, 96.15)
  })

  it('applies .docx line numbering restarts and intervals', () => {
    const continuousOne = linesOfPage(lineNumbering, 0)
    const continuousTwo = linesOfPage(lineNumbering, 1)
    expect(continuousOne[0].text.startsWith('2 ')).toBe(true)
    expect(continuousOne[1].text.startsWith('4 ')).toBe(true)
    expect(continuousOne[2].text.startsWith('Cell')).toBe(true)
    expect(continuousOne[3].text.startsWith('After')).toBe(true)
    expect(continuousTwo[0].text.startsWith('6 ')).toBe(true)
    expect(continuousTwo[1].text.startsWith('Page')).toBe(true)
    expect(lineNumberingNewPage.pages).toHaveLength(2)
    expect(lineNumberingNewPage.notices).toEqual([])
    const restartedOne = linesOfPage(lineNumberingNewPage, 0)
    const restartedTwo = linesOfPage(lineNumberingNewPage, 1)
    expect(restartedOne.map((line) => line.text)).toEqual(['2 Page one first.', 'Page one second.'])
    expect(restartedTwo.map((line) => line.text)).toEqual(['Page two first.', '2 Page two second.'])
    expectNear(restartedOne[0].xPt, 30.55)
    expectNear(restartedTwo[1].xPt, 30.55)
    expectNear(restartedTwo[1].baselinePt, 96.15)
  })

  it('keeps .docx layout unchanged around line numbering', () => {
    expect(comparePages(lineNumbering.pages, lineNumberingRef)).toEqual([])
    expect(comparePages(lineNumberingNewPage.pages, lineNumberingNewPageRef)).toEqual([])
    expect(linesOfPage(lineNumbering, 0).map((line) => line.text)).toEqual(
      lineNumberingRef.pages[0].lines.map((line) => line.text),
    )
    expect(linesOfPage(lineNumbering, 1).map((line) => line.text)).toEqual(
      lineNumberingRef.pages[1].lines.map((line) => line.text),
    )
    expect(linesOfPage(lineNumberingNewPage, 0).map((line) => line.text)).toEqual(
      lineNumberingNewPageRef.pages[0].lines.map((line) => line.text),
    )
    expect(linesOfPage(lineNumberingNewPage, 1).map((line) => line.text)).toEqual(
      lineNumberingNewPageRef.pages[1].lines.map((line) => line.text),
    )
  })
})

describe('docx suppressed line numbers layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const linesOfPage = (index: number) => pageLines(suppressLineNumbers.pages[index])

  it('hides .docx line numbers on suppressed paragraphs', () => {
    expect(suppressLineNumbers.pages).toHaveLength(2)
    expect(suppressLineNumbers.notices).toEqual([])
    const one = linesOfPage(0)
    const two = linesOfPage(1)
    expect(one.map((line) => line.text)).toEqual([
      '1 One.',
      'Direct suppressed.',
      'Style suppressed.',
      '2 Four.',
    ])
    expect(two.map((line) => line.text)).toEqual(['Five.', '3 Six.'])
    expectNear(one[0].xPt, 48.55)
    expectNear(one[1].xPt, 72.1)
    expectNear(one[2].xPt, 72.1)
    expectNear(one[3].xPt, 48.55)
    expectNear(two[0].xPt, 72.1)
    expectNear(two[1].xPt, 48.55)
  })

  it('keeps .docx line numbering sequence unchanged after suppressed paragraphs', () => {
    const one = linesOfPage(0)
    const two = linesOfPage(1)
    expect(one[0].text.startsWith('1 ')).toBe(true)
    expect(one[1].text.startsWith('Direct')).toBe(true)
    expect(one[2].text.startsWith('Style')).toBe(true)
    expect(one[3].text.startsWith('2 ')).toBe(true)
    expect(two[0].text.startsWith('Five')).toBe(true)
    expect(two[1].text.startsWith('3 ')).toBe(true)
    expectNear(two[0].baselinePt, 82.7)
    expectNear(two[1].baselinePt, 96.15)
  })

  it('keeps .docx layout unchanged around suppressed line numbers', () => {
    expect(comparePages(suppressLineNumbers.pages, suppressLineNumbersRef)).toEqual([])
    expect(linesOfPage(0).map((line) => line.text)).toEqual(
      suppressLineNumbersRef.pages[0].lines.map((line) => line.text),
    )
    expect(linesOfPage(1).map((line) => line.text)).toEqual(
      suppressLineNumbersRef.pages[1].lines.map((line) => line.text),
    )
    expectNear(linesOfPage(0)[0].baselinePt, 82.7)
    expectNear(linesOfPage(0)[3].baselinePt, 123.05)
    expectNear(linesOfPage(1)[1].baselinePt, 96.15)
  })
})

describe('docx theme fonts layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const lines = () => pageLines(themeFonts.pages[0])
  const family = (index: number) => lines()[index].fragments[0]?.fontFamily

  it('resolves .docx theme fonts for styled and direct runs', () => {
    expect(themeFonts.pages).toHaveLength(1)
    expect(themeFonts.notices).toEqual([])
    expect(lines()).toHaveLength(4)
    expect(family(0)).toBe('Carlito')
    expect(family(1)).toBe('Calibri')
    expect(family(2)).toBe('Calibri')
    expect(family(3)).toBe('Carlito')
    expectNear(lines()[0].xPt, 72.1)
    expectNear(lines()[0].baselinePt, 82.7)
    expectNear(lines()[1].xPt, 72.1)
    expectNear(lines()[1].baselinePt, 96.15)
    expectNear(lines()[2].baselinePt, 109.6)
    expectNear(lines()[3].baselinePt, 123.05)
  })

  it('prefers explicit fonts over .docx theme font tokens', () => {
    expect(lines()[1].fragments[0]?.fontFamily).toBe('Calibri')
    expect(lines()[2].fragments[0]?.fontFamily).toBe('Calibri')
    expect(lines()[3].fragments[0]?.fontFamily).toBe('Carlito')
    expect(lines()[3].text).toBe('Explicit major font.')
  })

  it('keeps .docx layout unchanged around theme fonts', () => {
    expect(comparePages(themeFonts.pages, themeFontsRef)).toEqual([])
    expect(lines().map((line) => line.text)).toEqual(
      themeFontsRef.pages[0].lines.map((line) => line.text),
    )
    expectNear(lines()[0].baselinePt, 82.7)
    expectNear(lines()[1].baselinePt, 96.15)
    expectNear(lines()[2].baselinePt, 109.6)
    expectNear(lines()[3].baselinePt, 123.05)
  })
})

describe('docx automatic run color clearing layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const lines = () => pageLines(autoColorClearing.pages[0])
  const colorAt = (index: number) => lines()[index].fragments[0]?.color

  it('clears .docx automatic run color over inherited colors', () => {
    expect(autoColorClearing.pages).toHaveLength(1)
    expect(autoColorClearing.notices).toEqual([])
    expect(colorAt(0)).toBe('#ff0000')
    expect(colorAt(1)).toBeUndefined()
    expect(colorAt(2)).toBe('#000000')
    expectNear(lines()[0].xPt, 72.1)
    expectNear(lines()[0].baselinePt, 82.7)
    expectNear(lines()[1].baselinePt, 96.15)
  })

  it('keeps .docx explicit run colors around automatic clears', () => {
    expect(lines().map((line) => line.text)).toEqual([
      'Inherited red.',
      'Auto black.',
      'Explicit black.',
    ])
    expect(colorAt(0)).toBe('#ff0000')
    expect(colorAt(1)).toBeUndefined()
    expect(colorAt(2)).toBe('#000000')
    expectNear(lines()[2].baselinePt, 109.6)
  })

  it('keeps .docx layout unchanged around automatic run color clears', () => {
    expect(comparePages(autoColorClearing.pages, autoColorClearingRef)).toEqual([])
    expect(lines().map((line) => line.text)).toEqual(
      autoColorClearingRef.pages[0].lines.map((line) => line.text),
    )
    expectNear(lines()[0].baselinePt, 82.7)
    expectNear(lines()[1].baselinePt, 96.15)
    expectNear(lines()[2].baselinePt, 109.6)
  })
})

describe('docx table border aliases layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const allLines = () => linesOf(tableBorderAliases, 0)
  const borderLines = (color: string) => allLines().filter((line) => line.color === color)

  it('draws .docx table and cell border start and end aliases', () => {
    expect(tableBorderAliases.pages).toHaveLength(1)
    expect(tableBorderAliases.notices).toEqual([])
    const blue = borderLines('#0000ff')
    expect(blue).toHaveLength(4)
    expect(blue.every((line) => line.widthPt === 1.5 && line.dash === undefined)).toBe(true)
    const aliasBlue = blue.filter((line) => line.y1Pt < 120)
    expect(aliasBlue).toHaveLength(2)
    const aliasBlueX = aliasBlue.map((line) => line.x1Pt).sort((a, b) => a - b)
    expectNear(aliasBlueX[0], 71.25)
    expectNear(aliasBlueX[1], 371.25)
    const orange = borderLines('#ff8800')
    expect(orange).toHaveLength(4)
    expect(orange.every((line) => line.widthPt === 1.5)).toBe(true)
    const aliasOrange = orange.filter((line) => line.y1Pt < 260)
    expect(aliasOrange).toHaveLength(2)
    const aliasOrangeX = aliasOrange.map((line) => line.x1Pt).sort((a, b) => a - b)
    expectNear(aliasOrangeX[0], 71.25)
    expectNear(aliasOrangeX[1], 221.25)
    const green = borderLines('#00aa00')
    expect(green).toHaveLength(2)
    const greenX = green.map((line) => line.x1Pt).sort((a, b) => a - b)
    expectNear(greenX[0], 71.25)
    expectNear(greenX[1], 371.25)
    expect(borderLines('#ff0000')).toHaveLength(0)
  })

  it('prefers .docx start and end border aliases over left and right entries', () => {
    const combinedTableBlue = allLines().filter(
      (line) => line.color === '#0000ff' && line.y1Pt >= 180 && line.y1Pt < 220,
    )
    expect(combinedTableBlue).toHaveLength(2)
    const tableX = combinedTableBlue.map((line) => line.x1Pt).sort((a, b) => a - b)
    expectNear(tableX[0], 71.25)
    expectNear(tableX[1], 371.25)
    expect(
      allLines().filter((line) => line.color === '#ff0000' && line.y1Pt >= 180 && line.y1Pt < 220),
    ).toHaveLength(0)
    const combinedCellOrange = allLines().filter(
      (line) => line.color === '#ff8800' && line.y1Pt >= 270,
    )
    expect(combinedCellOrange).toHaveLength(2)
    const cellX = combinedCellOrange.map((line) => line.x1Pt).sort((a, b) => a - b)
    expectNear(cellX[0], 71.25)
    expectNear(cellX[1], 221.25)
    expect(allLines().filter((line) => line.color === '#00aa00' && line.y1Pt >= 270)).toHaveLength(
      0,
    )
  })

  it('keeps .docx table layout unchanged around border aliases', () => {
    expect(tableBorderAliases.pages).toHaveLength(1)
    expect(tableBorderAliases.notices).toEqual([])
    expect(comparePages(tableBorderAliases.pages, tableBorderAliasesRef)).toEqual([])
    const lines = pageLines(tableBorderAliases.pages[0])
    expect(lines).toHaveLength(11)
    expect(lines.map((line) => line.text)).toEqual(
      tableBorderAliasesRef.pages[0].lines.map((line) => line.text),
    )
    expectNear(lines[0].xPt, 72.1)
    expectNear(lines[0].baselinePt, 82.7)
    expectNear(lines[1].xPt, 76.75)
    expectNear(lines[1].baselinePt, 105.2)
    expectNear(lines[10].baselinePt, 307.45)
  })
})

describe('docx styled table borders layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const borderLines = (color: string) =>
    linesOf(tableBorderStyles, 0).filter((line) => line.color === color)

  it('draws .docx dashed table borders', () => {
    expect(tableBorderStyles.pages).toHaveLength(1)
    expect(tableBorderStyles.notices).toEqual([])
    const lines = borderLines('#0000ff')
    expect(lines).toHaveLength(4)
    expect(lines.every((line) => line.dash === 'dashed')).toBe(true)
    expect(lines.every((line) => line.widthPt === 2)).toBe(true)
    const horizontal = lines.filter((line) => line.y1Pt === line.y2Pt)
    expectNear(Math.min(...horizontal.map((line) => line.y1Pt)), 95.5)
    expectNear(Math.max(...horizontal.map((line) => line.y1Pt)), 120)
  })

  it('draws .docx dotted table cell borders', () => {
    const lines = borderLines('#00b050')
    expect(lines).toHaveLength(4)
    expect(lines.every((line) => line.dash === 'dotted')).toBe(true)
    const horizontal = lines.filter((line) => line.y1Pt === line.y2Pt)
    expectNear(Math.min(...horizontal.map((line) => line.y1Pt)), 144.5)
    expectNear(Math.max(...horizontal.map((line) => line.y1Pt)), 168.9)
  })

  it('draws .docx double table borders', () => {
    const lines = borderLines('#ff8000')
    expect(lines).toHaveLength(8)
    expect(lines.every((line) => line.dash === undefined)).toBe(true)
    const horizontal = lines.filter((line) => line.y1Pt === line.y2Pt)
    expect(horizontal).toHaveLength(4)
    expectNear(Math.min(...horizontal.map((line) => line.y1Pt)), 193.4)
    expectNear(Math.max(...horizontal.map((line) => line.y1Pt)), 225.9)
    const vertical = lines.filter((line) => line.x1Pt === line.x2Pt)
    expect(vertical).toHaveLength(4)
    expectNear(Math.min(...vertical.map((line) => line.x1Pt)), 67)
    expectNear(Math.max(...vertical.map((line) => line.x1Pt)), 271)
  })

  it('keeps .docx table layout unchanged around styled borders', () => {
    expect(comparePages(tableBorderStyles.pages, tableBorderStylesRef)).toEqual([])
    expect(pageLines(tableBorderStyles.pages[0]).map((line) => line.text)).toEqual(
      tableBorderStylesRef.pages[0].lines.map((line) => line.text),
    )
    const lines = pageLines(tableBorderStyles.pages[0])
    expectNear(lines[1].baselinePt, 107.2)
    expectNear(lines[5].baselinePt, 209.1)
    expectNear(lines[5].xPt, 74.5)
  })
})

describe('docx table cell content controls layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const lineOf = (text: string) =>
    pageLines(tableCellContentControls.pages[0]).find((line) => line.text === text)!
  const fragmentOf = (text: string) =>
    tableCellContentControls.pages[0].fragments.find((fragment) => fragment.text === text)!

  it('draws .docx table cells wrapped in content controls', () => {
    expect(tableCellContentControls.pages).toHaveLength(1)
    expect(tableCellContentControls.notices).toEqual([])
    const second = lineOf('Controlled cell A. Cell B.')
    expectNear(second.xPt, 77.5)
    expectNear(second.baselinePt, 127.65)
    expectNear(fragmentOf('Controlled cell A.').xPt, 77.5)
    expectNear(fragmentOf('Cell B.').xPt, 227.5)
    const third = lineOf('Row three A. Controlled cell B.')
    expectNear(third.xPt, 77.5)
    expectNear(third.baselinePt, 150.1)
    expectNear(fragmentOf('Row three A.').xPt, 77.5)
    expectNear(fragmentOf('Controlled cell B.').xPt, 227.5)
    const nested = lineOf('Nested controlled A. Cell D.')
    expectNear(nested.baselinePt, 172.55)
    expectNear(fragmentOf('Nested controlled A.').xPt, 77.5)
    expectNear(fragmentOf('Cell D.').xPt, 227.5)
  })

  it('keeps .docx table layout unchanged around cell content controls', () => {
    expect(comparePages(tableCellContentControls.pages, tableCellContentControlsRef)).toEqual([])
    const lines = pageLines(tableCellContentControls.pages[0])
    expect(lines).toHaveLength(6)
    expect(lines.map((line) => line.text)).toEqual(
      tableCellContentControlsRef.pages[0].lines.map((line) => line.text),
    )
    expectNear(lineOf('Before cell controls.').baselinePt, 82.7)
    expectNear(lineOf('Row one A. Row one B.').baselinePt, 105.2)
    expectNear(lineOf('After cell controls.').baselinePt, 195.0)
  })
})

describe('docx block customXml wrappers layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const lineOf = (text: string) =>
    pageLines(blockCustomXmlWrappers.pages[0]).find((line) => line.text === text)!
  const fragmentOf = (text: string) =>
    blockCustomXmlWrappers.pages[0].fragments.find((fragment) => fragment.text === text)!

  it('draws .docx customXml wrapped body paragraphs and tables', () => {
    expect(blockCustomXmlWrappers.pages).toHaveLength(1)
    expect(blockCustomXmlWrappers.notices).toEqual([])
    const body = lineOf('Body wrapped paragraph.')
    expectNear(body.xPt, 72.1)
    expectNear(body.baselinePt, 113.55)
    const nested = lineOf('Nested wrapped paragraph.')
    expectNear(nested.xPt, 72.1)
    expectNear(nested.baselinePt, 136.05)
    const table = lineOf('Table wrapped in custom xml.')
    expectNear(table.xPt, 77.5)
    expectNear(table.baselinePt, 270.85)
  })

  it('draws .docx customXml wrapped table rows and cells', () => {
    const row = lineOf('Wrapped row A. Wrapped row B.')
    expectNear(row.xPt, 77.5)
    expectNear(row.baselinePt, 203.5)
    expectNear(fragmentOf('Wrapped row A.').xPt, 77.5)
    expectNear(fragmentOf('Wrapped row B.').xPt, 227.5)
    const cells = lineOf('Wrapped cell A. Cell B.')
    expectNear(cells.baselinePt, 225.95)
    expectNear(fragmentOf('Wrapped cell A.').xPt, 77.5)
    expectNear(fragmentOf('Cell B.').xPt, 227.5)
    const paragraph = lineOf('Wrapped cell text. Cell D.')
    expectNear(paragraph.baselinePt, 248.4)
    expectNear(fragmentOf('Wrapped cell text.').xPt, 77.5)
    expectNear(fragmentOf('Cell D.').xPt, 227.5)
  })

  it('keeps .docx layout unchanged around customXml wrappers', () => {
    expect(comparePages(blockCustomXmlWrappers.pages, blockCustomXmlWrappersRef)).toEqual([])
    const lines = pageLines(blockCustomXmlWrappers.pages[0])
    expect(lines).toHaveLength(14)
    expect(lines.map((line) => line.text)).toEqual(
      blockCustomXmlWrappersRef.pages[0].lines.map((line) => line.text),
    )
    expectNear(lineOf('Head: wrapped header.').baselinePt, 46.1)
    expectNear(lineOf('Foot: wrapped footer.').baselinePt, 744.85)
    expectNear(lineOf('Before custom xml blocks.').baselinePt, 91.05)
    expectNear(lineOf('After custom xml wrappers.').baselinePt, 293.3)
  })
})

describe('docx cell margin aliases layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const lineOf = (text: string) =>
    pageLines(cellMarginAliases.pages[0]).find((line) => line.text === text)!

  it('draws .docx table and cell margin start and end aliases', () => {
    expect(cellMarginAliases.pages).toHaveLength(1)
    expect(cellMarginAliases.notices).toEqual([])
    const startEnd = lineOf('Start end margins.')
    expectNear(startEnd.xPt, 97.1)
    expectNear(startEnd.baselinePt, 105.2)
    const tableStart = lineOf('Table start end.')
    expectNear(tableStart.xPt, 102.1)
    expectNear(tableStart.baselinePt, 150.1)
  })

  it('prefers .docx explicit left and right margin entries over aliases', async () => {
    const body =
      '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/>' +
      '<w:tblLayout w:type="fixed"/></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
      '<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>' +
      '<w:tcMar><w:left w:w="200"/><w:right w:w="200"/>' +
      '<w:start w:w="500"/><w:end w:w="500"/></w:tcMar>' +
      '</w:tcPr><w:p><w:r><w:t>Explicit wins.</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    const result = await layoutDocument(buildDocx({ body }), fonts)
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const line = result.pages[0].fragments.find((fragment) => fragment.text === 'Explicit wins.')!
    expectNear(line.xPt, 82.1)
    expectNear(line.baselinePt, 82.7)
  })

  it('keeps .docx table layout unchanged around cell margin aliases', () => {
    expect(comparePages(cellMarginAliases.pages, cellMarginAliasesRef)).toEqual([])
    const lines = pageLines(cellMarginAliases.pages[0])
    expect(lines).toHaveLength(5)
    expect(lines.map((line) => line.text)).toEqual(
      cellMarginAliasesRef.pages[0].lines.map((line) => line.text),
    )
    expectNear(lineOf('Left right margins.').xPt, 97.1)
    expectNear(lineOf('Left right margins.').baselinePt, 127.65)
    expectNear(lines[0].baselinePt, 82.7)
    expectNear(lines[4].baselinePt, 172.55)
  })
})

describe('docx inline wrapper elements layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const lineOf = (text: string) =>
    pageLines(inlineWrappers.pages[0]).find((line) => line.text === text)!

  it('draws .docx smartTag wrapped runs', () => {
    expect(inlineWrappers.pages).toHaveLength(1)
    expect(inlineWrappers.notices).toEqual([])
    const header = lineOf('Head: head smart')
    expectNear(header.xPt, 72.1)
    expectNear(header.baselinePt, 46.1)
    const inline = lineOf('Inline: smart text and custom text after.')
    expectNear(inline.xPt, 72.1)
    expectNear(inline.baselinePt, 105.2)
    expect(inline.text).toContain('smart text')
  })

  it('draws .docx customXml wrapped runs', () => {
    const inline = lineOf('Inline: smart text and custom text after.')
    expect(inline.text).toContain('custom text')
    const cell = lineOf('Cell: cell smart cell custom')
    expectNear(cell.xPt, 77.5)
    expectNear(cell.baselinePt, 150.2)
    const footer = lineOf('Foot: foot custom')
    expectNear(footer.xPt, 72.1)
    expectNear(footer.baselinePt, 744.85)
  })

  it('keeps .docx page layout unchanged around inline wrappers', () => {
    expect(comparePages(inlineWrappers.pages, inlineWrappersRef)).toEqual([])
    const lines = pageLines(inlineWrappers.pages[0])
    expect(lines).toHaveLength(6)
    expect(lines.map((line) => line.text)).toEqual(
      inlineWrappersRef.pages[0].lines.map((line) => line.text),
    )
    expectNear(lineOf('Before inline wrappers.').baselinePt, 82.7)
    expectNear(lineOf('After inline wrappers.').baselinePt, 127.7)
  })
})

describe('docx table row content controls layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const lineOf = (text: string) =>
    pageLines(tableRowContentControls.pages[0]).find((line) => line.text === text)!

  it('draws .docx table rows inside content controls', () => {
    expect(tableRowContentControls.pages).toHaveLength(1)
    expect(tableRowContentControls.notices).toEqual([])
    const row = lineOf('Row two A Row two B')
    expectNear(row.xPt, 77.5)
    expectNear(row.baselinePt, 127.65)
    expectNear(row.fragments.find((fragment) => fragment.text === 'Row two A')!.xPt, 77.5)
    expectNear(row.fragments.find((fragment) => fragment.text === 'Row two B')!.xPt, 177.5)
  })

  it('keeps .docx table layout unchanged around row content controls', () => {
    expect(comparePages(tableRowContentControls.pages, tableRowContentControlsRef)).toEqual([])
    const lines = pageLines(tableRowContentControls.pages[0])
    expect(lines).toHaveLength(5)
    expect(lines.map((line) => line.text)).toEqual(
      tableRowContentControlsRef.pages[0].lines.map((line) => line.text),
    )
    expectNear(lineOf('Row one A Row one B').baselinePt, 105.2)
    expectNear(lineOf('Row three A Row three B').baselinePt, 150.1)
    expectNear(lines[0].baselinePt, 82.7)
    expectNear(lines[4].baselinePt, 172.55)
  })
})

describe('docx content controls layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const lineOf = (text: string) =>
    pageLines(contentControls.pages[0]).find((line) => line.text === text)!

  it('draws .docx body and inline content controls', () => {
    expect(contentControls.pages).toHaveLength(1)
    expect(contentControls.notices).toEqual([])
    const body = lineOf('Body controlled paragraph.')
    expectNear(body.xPt, 72.1)
    expectNear(body.baselinePt, 105.2)
    const inline = lineOf('Inline: inside control after.')
    expectNear(inline.xPt, 72.1)
    expectNear(inline.baselinePt, 127.7)
    expectNear(lineOf('Before content controls.').baselinePt, 82.7)
    expectNear(lineOf('After content controls.').baselinePt, 172.65)
  })

  it('draws .docx content controls in table cells and stories', () => {
    const header = lineOf('Header controlled paragraph.')
    expectNear(header.baselinePt, 46.1)
    const cell = lineOf('Cell controlled paragraph.')
    expectNear(cell.xPt, 77.5)
    expectNear(cell.baselinePt, 150.2)
    const footer = lineOf('Footer controlled paragraph.')
    expectNear(footer.baselinePt, 744.85)
  })

  it('keeps .docx page layout unchanged around content controls', () => {
    expect(comparePages(contentControls.pages, contentControlsRef)).toEqual([])
    const lines = pageLines(contentControls.pages[0])
    expect(lines).toHaveLength(7)
    expect(lines.map((line) => line.text)).toEqual(
      contentControlsRef.pages[0].lines.map((line) => line.text),
    )
  })
})

describe('docx character right indents layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const lines = () => pageLines(characterRightIndents.pages[0])
  const maxRight = (slice: ReturnType<typeof pageLines>) =>
    Math.max(
      ...slice.flatMap((line) => line.fragments.map((fragment) => fragment.xPt + fragment.widthPt)),
    )

  it('indents .docx right edges by character units', () => {
    expect(characterRightIndents.pages).toHaveLength(1)
    expect(characterRightIndents.notices).toEqual([])
    const all = lines()
    expect(all).toHaveLength(14)
    expect(all[1].text.startsWith('RightChars:')).toBe(true)
    expect(maxRight(all.slice(1, 4))).toBeGreaterThan(490)
    expect(maxRight(all.slice(1, 4))).toBeLessThanOrEqual(518.5)
    expect(all[4].text.startsWith('RightTwips:')).toBe(true)
    expect(maxRight(all.slice(4, 7))).toBeGreaterThan(460)
    expect(maxRight(all.slice(4, 7))).toBeLessThanOrEqual(490.5)
    expect(all[10].text.startsWith('StyledRight:')).toBe(true)
    expect(maxRight(all.slice(10, 13))).toBeGreaterThan(490)
    expect(maxRight(all.slice(10, 13))).toBeLessThanOrEqual(518.5)
  })

  it('overrides .docx twip right indents with character units', () => {
    const all = lines()
    expect(all[7].text.startsWith('RightBoth:')).toBe(true)
    expect(maxRight(all.slice(7, 10))).toBeGreaterThan(490)
    expect(maxRight(all.slice(7, 10))).toBeLessThanOrEqual(518.5)
    expect(all[9].text).toBe('word word word end.')
  })

  it('keeps .docx paragraph layout unchanged around character right indents', () => {
    expect(comparePages(characterRightIndents.pages, characterRightIndentsRef)).toEqual([])
    const all = lines()
    expect(all.map((line) => line.text)).toEqual(
      characterRightIndentsRef.pages[0].lines.map((line) => line.text),
    )
    expectNear(all[0].xPt, 72.1)
    expectNear(all[0].baselinePt, 82.7)
    expectNear(all[1].baselinePt, 105.2)
    expectNear(all[13].xPt, 72.1)
    expectNear(all[13].baselinePt, 311.2)
  })
})

describe('docx list label suffix justification layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const lineOf = (text: string) =>
    pageLines(listLabelSuffix.pages[0]).find((line) => line.text === text)!

  it('centers .docx list labels with space and no suffixes', () => {
    expect(listLabelSuffix.pages).toHaveLength(1)
    expect(listLabelSuffix.notices).toEqual([])
    const space = lineOf('1. Center space marker.')
    expectNear(space.xPt, 102.7)
    expectNear(space.baselinePt, 105.2)
    const nothing = lineOf('1.Center nothing marker.')
    expectNear(nothing.xPt, 103.95)
    expectNear(nothing.baselinePt, 172.7)
  })

  it('right-aligns .docx list labels with space and no suffixes', () => {
    const space = lineOf('1. Right space marker.')
    expectNear(space.xPt, 97.3)
    expectNear(space.baselinePt, 127.7)
    const nothing = lineOf('1.Right nothing marker.')
    expectNear(nothing.xPt, 99.75)
    expectNear(nothing.baselinePt, 195.2)
  })

  it('keeps .docx list layout unchanged around suffix justification', () => {
    expect(comparePages(listLabelSuffix.pages, listLabelSuffixRef)).toEqual([])
    const lines = pageLines(listLabelSuffix.pages[0])
    expect(lines).toHaveLength(6)
    expect(lines.map((line) => line.text)).toEqual(
      listLabelSuffixRef.pages[0].lines.map((line) => line.text),
    )
    const leftSpace = lineOf('1. Left space marker.')
    expectNear(leftSpace.xPt, 108.1)
    expectNear(leftSpace.baselinePt, 82.7)
    const leftNothing = lineOf('1.Left nothing marker.')
    expectNear(leftNothing.xPt, 108.1)
    expectNear(leftNothing.baselinePt, 150.2)
  })
})

describe('docx character indent units layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const lines = () => pageLines(characterIndents.pages[0])

  it('indents .docx first lines by character units', () => {
    expect(characterIndents.pages).toHaveLength(1)
    expect(characterIndents.notices).toEqual([])
    const first = lines().find((line) => line.text === 'First line chars text.')!
    expectNear(first.xPt, 94.1)
    expectNear(first.baselinePt, 105.2)
    const override = lines().find((line) => line.text === 'Chars override twips.')!
    expectNear(override.xPt, 94.1)
    expectNear(override.baselinePt, 127.7)
    const big = lines().find((line) => line.text === 'Big run firstLineChars.')!
    expectNear(big.xPt, 94.1)
    expectNear(big.baselinePt, 222.55)
    const wrapped = lines().filter((line) => line.text.startsWith('Wrapped chars'))
    expect(wrapped).toHaveLength(1)
    expectNear(wrapped[0].xPt, 94.1)
    expectNear(wrapped[0].baselinePt, 246.8)
    const continuation = lines()[8]
    expect(continuation.text.startsWith('wrap')).toBe(true)
    expectNear(continuation.xPt, 72.1)
    expectNear(continuation.baselinePt, 261.3)
  })

  it('indents .docx left edges by character units', () => {
    const left = lines().find((line) => line.text === 'Left chars text.')!
    expectNear(left.xPt, 94.1)
    expectNear(left.baselinePt, 150.2)
    const styled = lines().find((line) => line.text === 'Styled chars indent.')!
    expectNear(styled.xPt, 94.1)
    expectNear(styled.baselinePt, 172.7)
  })

  it('keeps .docx paragraph layout unchanged around character indents', () => {
    expect(comparePages(characterIndents.pages, characterIndentsRef)).toEqual([])
    const all = lines()
    expect(all).toHaveLength(10)
    expect(all.map((line) => line.text)).toEqual(
      characterIndentsRef.pages[0].lines.map((line) => line.text),
    )
    const twip = all.find((line) => line.text === 'Twip first line text.')!
    expectNear(twip.xPt, 94.1)
    expectNear(twip.baselinePt, 195.2)
    expectNear(all[0].xPt, 72.1)
    expectNear(all[0].baselinePt, 82.7)
    expectNear(all[9].xPt, 72.1)
    expectNear(all[9].baselinePt, 283.8)
  })
})

describe('docx table grid offsets layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const lineOf = (text: string) =>
    pageLines(tableGridOffsets.pages[0]).find((line) => line.text === text)!
  const fragmentOf = (line: ReturnType<typeof pageLines>[number], text: string) =>
    line.fragments.find((fragment) => fragment.text === text)!

  it('offsets .docx table rows with gridBefore', () => {
    expect(tableGridOffsets.pages).toHaveLength(1)
    expect(tableGridOffsets.notices).toEqual([])
    const rowTwo = lineOf('Row two C')
    expectNear(rowTwo.xPt, 177.5)
    expectNear(rowTwo.baselinePt, 127.65)
    const rowOne = lineOf('Row one A Row one B')
    expectNear(fragmentOf(rowOne, 'Row one A').xPt, 77.5)
    expectNear(fragmentOf(rowOne, 'Row one B').xPt, 177.5)
  })

  it('offsets .docx table rows with gridAfter', () => {
    const rowThree = lineOf('Row three D')
    expectNear(rowThree.xPt, 77.5)
    expectNear(rowThree.baselinePt, 150.1)
    expectNear(fragmentOf(rowThree, 'Row three D').xPt, 77.5)
  })

  it('keeps .docx table layout unchanged around grid offsets', () => {
    expect(comparePages(tableGridOffsets.pages, tableGridOffsetsRef)).toEqual([])
    const lines = pageLines(tableGridOffsets.pages[0])
    expect(lines).toHaveLength(5)
    expect(lines.map((line) => line.text)).toEqual(
      tableGridOffsetsRef.pages[0].lines.map((line) => line.text),
    )
    expectNear(lines[0].baselinePt, 82.7)
    expectNear(lines[4].baselinePt, 172.55)
  })
})

describe('docx list label justification layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const lineOf = (text: string) =>
    pageLines(listLabelJustification.pages[0]).find((line) => line.text.includes(text))!
  const fragmentOf = (line: ReturnType<typeof pageLines>[number], text: string) =>
    line.fragments.find((fragment) => fragment.text === text)!

  it('centers .docx list labels on the first-line indent', () => {
    expect(listLabelJustification.pages).toHaveLength(1)
    expect(listLabelJustification.notices).toEqual([])
    const line = lineOf('Center marker text.')
    expectNear(line.baselinePt, 127.7)
    const marker = fragmentOf(line, '1.')
    expectNear(marker.xPt, 103.95)
    expectNear(fragmentOf(line, 'Center marker text.').xPt, 144.1)
  })

  it('right-aligns .docx list labels at the first-line indent', () => {
    const line = lineOf('Right marker text.')
    expectNear(line.baselinePt, 150.2)
    const marker = fragmentOf(line, '1.')
    expectNear(marker.xPt, 99.75)
    expectNear(fragmentOf(line, 'Right marker text.').xPt, 144.1)
    expectNear(marker.xPt + marker.widthPt, 108.1)
  })

  it('keeps .docx list layout unchanged around justified labels', () => {
    expect(comparePages(listLabelJustification.pages, listLabelJustificationRef)).toEqual([])
    const lines = pageLines(listLabelJustification.pages[0])
    expect(lines).toHaveLength(5)
    expect(lines.map((line) => line.text)).toEqual(
      listLabelJustificationRef.pages[0].lines.map((line) => line.text),
    )
    const left = lineOf('Left marker text.')
    expectNear(fragmentOf(left, '1.').xPt, 108.1)
    expectNear(fragmentOf(left, 'Left marker text.').xPt, 144.1)
    expectNear(left.baselinePt, 105.2)
    expectNear(lines[0].baselinePt, 82.7)
    expectNear(lines[4].baselinePt, 172.7)
  })
})

describe('docx heavy underlines layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const lineOf = (text: string) =>
    pageLines(heavyUnderlines.pages[0]).find((line) => line.text === text)!
  const fragmentOf = (line: ReturnType<typeof pageLines>[number], text: string) =>
    line.fragments.find((fragment) => fragment.text === text)!

  it('draws .docx thick underlines with heavier decoration', () => {
    expect(heavyUnderlines.pages).toHaveLength(1)
    expect(heavyUnderlines.notices).toEqual([])
    const line = lineOf('Thick: thick wording')
    expectNear(line.xPt, 72.1)
    expectNear(line.baselinePt, 105.2)
    const thick = fragmentOf(line, 'thick wording')
    expect(thick).toMatchObject({ underline: true, underlineThickness: 'heavy' })
    expect(thick.underlineStyle).toBeUndefined()
  })

  it('draws .docx heavy patterned underlines with heavier decoration', () => {
    const line = lineOf('Patterns: heavy dotted heavy dashed heavy long heavy wavy')
    expectNear(line.baselinePt, 127.7)
    expect(fragmentOf(line, 'heavy dotted')).toMatchObject({
      underline: true,
      underlineStyle: 'dotted',
      underlineThickness: 'heavy',
    })
    expect(fragmentOf(line, 'heavy dashed')).toMatchObject({
      underline: true,
      underlineStyle: 'dashed',
      underlineThickness: 'heavy',
    })
    expect(fragmentOf(line, 'heavy long')).toMatchObject({
      underline: true,
      underlineStyle: 'dashed',
      underlineThickness: 'heavy',
    })
    expect(fragmentOf(line, 'heavy wavy')).toMatchObject({
      underline: true,
      underlineStyle: 'wavy',
      underlineThickness: 'heavy',
    })
  })

  it('keeps .docx heavy underlines in table cells and stories', () => {
    const header = lineOf('Head: header dashed')
    expectNear(header.baselinePt, 46.1)
    expect(fragmentOf(header, 'header dashed')).toMatchObject({
      underlineStyle: 'dashed',
      underlineThickness: 'heavy',
      underlineColor: '#0000ff',
    })
    const cell = lineOf('Cell: cell thick')
    expectNear(cell.xPt, 77.5)
    expectNear(cell.baselinePt, 195.2)
    expect(fragmentOf(cell, 'cell thick')).toMatchObject({
      underline: true,
      underlineThickness: 'heavy',
      underlineColor: '#ff0000',
    })
    const footer = lineOf('Foot: footer wavy')
    expectNear(footer.baselinePt, 744.85)
    expect(fragmentOf(footer, 'footer wavy')).toMatchObject({
      underlineStyle: 'wavy',
      underlineThickness: 'heavy',
      underlineColor: '#00b050',
    })
  })

  it('keeps .docx page layout unchanged around heavy underlines', () => {
    expect(comparePages(heavyUnderlines.pages, heavyUnderlinesRef)).toEqual([])
    const lines = pageLines(heavyUnderlines.pages[0])
    expect(lines).toHaveLength(8)
    expect(lines.map((line) => line.text)).toEqual(
      heavyUnderlinesRef.pages[0].lines.map((line) => line.text),
    )
    const regular = lineOf('Regular: dotted dashed wavy')
    for (const [text, style] of [
      ['dotted', 'dotted'],
      ['dashed', 'dashed'],
      ['wavy', 'wavy'],
    ] as const) {
      expect(fragmentOf(regular, text)).toMatchObject({ underline: true, underlineStyle: style })
      expect(fragmentOf(regular, text).underlineThickness).toBeUndefined()
    }
  })
})

describe('docx words underline layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const lineOf = (text: string) =>
    pageLines(wordsUnderline.pages[0]).find((line) => line.text === text)!
  const fragmentOf = (line: ReturnType<typeof pageLines>[number], text: string) =>
    line.fragments.find((fragment) => fragment.text === text)!

  it('draws .docx words underline only under words', () => {
    expect(wordsUnderline.pages).toHaveLength(1)
    expect(wordsUnderline.notices).toEqual([])
    const body = lineOf('Body: one two three after.')
    expectNear(body.xPt, 72.1)
    expectNear(body.baselinePt, 105.2)
    const words = fragmentOf(body, 'one two three')
    expect(words).toMatchObject({
      underline: true,
      underlineWords: true,
      underlineColor: '#ff0000',
    })
    expect(fragmentOf(body, 'Body: ').underline).toBe(false)
    expect(fragmentOf(body, 'Body: ').underlineWords).toBeUndefined()
  })

  it('keeps .docx words underline in table cells and stories', () => {
    const header = lineOf('Head: two words')
    expectNear(header.xPt, 72.1)
    expectNear(header.baselinePt, 46.1)
    expect(fragmentOf(header, 'two words')).toMatchObject({
      underline: true,
      underlineWords: true,
      underlineColor: '#0000ff',
    })
    const cell = lineOf('Cell: two words')
    expectNear(cell.xPt, 77.5)
    expectNear(cell.baselinePt, 172.7)
    expect(fragmentOf(cell, 'two words')).toMatchObject({
      underline: true,
      underlineWords: true,
      underlineColor: '#00b050',
    })
    const footer = lineOf('Foot: two words')
    expectNear(footer.xPt, 72.1)
    expectNear(footer.baselinePt, 744.85)
    expect(fragmentOf(footer, 'two words').underlineWords).toBe(true)
  })

  it('keeps .docx page layout unchanged around words underlines', () => {
    expect(comparePages(wordsUnderline.pages, wordsUnderlineRef)).toEqual([])
    const lines = pageLines(wordsUnderline.pages[0])
    expect(lines).toHaveLength(7)
    expect(lines.map((line) => line.text)).toEqual(
      wordsUnderlineRef.pages[0].lines.map((line) => line.text),
    )
    const single = fragmentOf(lineOf('Single: plain underlined.'), 'plain underlined')
    expect(single.underline).toBe(true)
    expect(single.underlineWords).toBeUndefined()
  })
})

describe('docx distributed alignment layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const lineWidth = (line: ReturnType<typeof pageLines>[number]) => {
    const left = Math.min(...line.fragments.map((fragment) => fragment.xPt))
    const right = Math.max(...line.fragments.map((fragment) => fragment.xPt + fragment.widthPt))
    return right - left
  }

  it('stretches .docx distributed paragraph final lines', () => {
    expect(distributedAlignment.pages).toHaveLength(1)
    expect(distributedAlignment.notices).toEqual([])
    const lines = pageLines(distributedAlignment.pages[0])
    expect(lines).toHaveLength(5)
    expectNear(lineWidth(lines[2]), 468)
    expectNear(lineWidth(lines[3]), 468)
    expectNear(lines[3].xPt, 72.1)
    expectNear(lines[3].baselinePt, 134.2)
  })

  it('keeps .docx justified paragraph final lines unchanged', () => {
    const lines = pageLines(distributedAlignment.pages[0])
    expectNear(lineWidth(lines[0]), 468)
    expect(lineWidth(lines[1])).toBeLessThan(400)
    expectNear(lines[1].baselinePt, 97.2)
    expectNear(lines[4].baselinePt, 156.7)
  })

  it('keeps .docx page layout unchanged around distributed paragraphs', () => {
    expect(comparePages(distributedAlignment.pages, distributedAlignmentRef)).toEqual([])
    const lines = pageLines(distributedAlignment.pages[0])
    expect(lines.map((line) => line.text)).toEqual(
      distributedAlignmentRef.pages[0].lines.map((line) => line.text),
    )
  })
})

describe('docx keep-with-next table layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('keeps .docx keep-with-next paragraphs with the following table', () => {
    expect(keepNextTable.pages).toHaveLength(2)
    expect(keepNextTable.notices).toEqual([])
    const page1 = pageLines(keepNextTable.pages[0]).map((line) => line.text)
    expect(page1).toHaveLength(28)
    expect(page1[page1.length - 1]).toBe('N28 filler paragraph.')
    const page2 = pageLines(keepNextTable.pages[1])
    expect(page2.map((line) => line.text)).toEqual([
      'Heading final keeps next.',
      'Table cell.',
      'After table.',
    ])
    expectNear(page2[0].baselinePt, 82.7)
    expectNear(page2[1].baselinePt, 105.2)
    expectNear(page2[2].baselinePt, 127.65)
  })

  it('keeps .docx chained keep-with-next paragraphs with the following table', () => {
    expect(keepNextTableChain.pages).toHaveLength(2)
    expect(keepNextTableChain.notices).toEqual([])
    const page1 = pageLines(keepNextTableChain.pages[0]).map((line) => line.text)
    expect(page1).toHaveLength(27)
    expect(page1[page1.length - 1]).toBe('N27 filler paragraph.')
    const page2 = pageLines(keepNextTableChain.pages[1])
    expect(page2.map((line) => line.text)).toEqual([
      'Heading 1 keeps next.',
      'Heading final keeps next.',
      'Table cell.',
      'After table.',
    ])
    expectNear(page2[0].baselinePt, 82.7)
    expectNear(page2[1].baselinePt, 105.2)
    expectNear(page2[2].baselinePt, 127.7)
    expectNear(page2[3].baselinePt, 150.15)
  })

  it('keeps .docx page layout unchanged around keep-next table groups', () => {
    expect(comparePages(keepNextTable.pages, keepNextTableRef)).toEqual([])
    expect(comparePages(keepNextTableChain.pages, keepNextTableChainRef)).toEqual([])
    expect(pageLines(keepNextTable.pages[1]).map((line) => line.text)).toEqual(
      keepNextTableRef.pages[1].lines.map((line) => line.text),
    )
    expect(pageLines(keepNextTableChain.pages[1]).map((line) => line.text)).toEqual(
      keepNextTableChainRef.pages[1].lines.map((line) => line.text),
    )
  })
})

describe('docx page gutter layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const lineOf = (result: LayoutResult, text: string) =>
    pageLines(result.pages[0]).find((line) => line.text === text)!

  it('shifts .docx content right with a left page gutter', () => {
    expect(gutterLeft.pages).toHaveLength(1)
    expect(gutterLeft.notices).toEqual([])
    const positions: Array<[string, number, number]> = [
      ['Header text.', 108.1, 46.1],
      ['Body before table.', 108.1, 82.7],
      ['Cell text.', 113.5, 105.2],
      ['Body after table.', 108.1, 127.65],
      ['Footer text.', 108.1, 744.85],
    ]
    for (const [text, x, baseline] of positions) {
      const line = lineOf(gutterLeft, text)
      expectNear(line.xPt, x)
      expectNear(line.baselinePt, baseline)
    }
  })

  it('shifts .docx content down with a top page gutter', () => {
    expect(gutterTop.pages).toHaveLength(1)
    expect(gutterTop.notices).toEqual([])
    const positions: Array<[string, number, number]> = [
      ['Header text.', 72.1, 82.1],
      ['Body before table.', 72.1, 118.7],
      ['Cell text.', 77.5, 141.2],
      ['Body after table.', 72.1, 163.65],
      ['Footer text.', 72.1, 744.85],
    ]
    for (const [text, x, baseline] of positions) {
      const line = lineOf(gutterTop, text)
      expectNear(line.xPt, x)
      expectNear(line.baselinePt, baseline)
    }
  })

  it('keeps .docx page layout unchanged around page gutters', () => {
    expect(comparePages(gutterLeft.pages, gutterLeftRef)).toEqual([])
    expect(comparePages(gutterTop.pages, gutterTopRef)).toEqual([])
    expect(pageLines(gutterLeft.pages[0]).map((line) => line.text)).toEqual(
      gutterLeftRef.pages[0].lines.map((line) => line.text),
    )
    expect(pageLines(gutterTop.pages[0]).map((line) => line.text)).toEqual(
      gutterTopRef.pages[0].lines.map((line) => line.text),
    )
  })
})

describe('docx text-offset page borders layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const borderLines = (pageIndex: number, color: string) =>
    linesOf(pageBorderTextOffset, pageIndex).filter((line) => line.color === color)
  const expectBounds = (pageIndex: number, color: string) => {
    const lines = borderLines(pageIndex, color)
    expect(lines).toHaveLength(4)
    expect(lines.every((line) => line.widthPt === 1)).toBe(true)
    expectNear(Math.min(...lines.map((line) => line.x1Pt)), 47.5)
    expectNear(Math.max(...lines.map((line) => line.x2Pt)), 564.5)
    expectNear(Math.min(...lines.map((line) => line.y1Pt)), 47.5)
    expectNear(Math.max(...lines.map((line) => line.y2Pt)), 744.5)
  }

  it('draws .docx text-offset page borders', () => {
    expect(pageBorderTextOffset.pages).toHaveLength(2)
    expect(pageBorderTextOffset.notices).toEqual([])
    expectBounds(0, '#ff0000')
  })

  it('supports .docx margin-offset page border alias', () => {
    expectBounds(1, '#0000ff')
  })

  it('keeps .docx page layout unchanged around text-offset page borders', () => {
    expect(comparePages(pageBorderTextOffset.pages, pageBorderTextOffsetRef)).toEqual([])
    expect(pageLines(pageBorderTextOffset.pages[0])[0]).toMatchObject({
      text: 'First text border page.',
    })
    expect(pageLines(pageBorderTextOffset.pages[1])[0]).toMatchObject({
      text: 'Second margin border page.',
    })
    for (const page of pageBorderTextOffset.pages) {
      expectNear(pageLines(page)[0].xPt, 72.1)
      expectNear(pageLines(page)[0].baselinePt, 82.7)
    }
  })
})

describe('docx extended tab leaders layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const line = (prefix: string) =>
    pageLines(extendedLeaders.pages[0]).find((candidate) => candidate.text.startsWith(prefix))!

  it('draws .docx heavy tab leaders', () => {
    expect(extendedLeaders.pages).toHaveLength(1)
    expect(extendedLeaders.notices).toEqual([])
    const body = line('Body heavy')
    expect(body.text).toMatch(/^Body heavy_+value$/)
    expectNear(body.baselinePt, 91.05)
    const value = body.fragments[body.fragments.length - 1]
    expectNear(value.xPt, 216)
    for (const prefix of ['Header heavy', 'Cell heavy', 'Footer heavy']) {
      expect(line(prefix).text).toMatch(new RegExp(`^${prefix}_+value$`))
    }
  })

  it('draws .docx middle-dot tab leaders', () => {
    const body = line('Body middle')
    expect(body.text).toMatch(new RegExp(`^Body middle\\u00b7+value$`))
    expectNear(body.baselinePt, 113.55)
    const value = body.fragments[body.fragments.length - 1]
    expectNear(value.xPt, 254)
    for (const prefix of ['Header middle', 'Cell middle', 'Footer middle']) {
      expect(line(prefix).text).toMatch(new RegExp(`^${prefix}\\u00b7+value$`))
    }
  })

  it('keeps .docx tab layout unchanged around extended leaders', () => {
    expect(comparePages(extendedLeaders.pages, extendedLeadersRef)).toEqual([])
    const lines = pageLines(extendedLeaders.pages[0])
    expect(lines.map((candidate) => candidate.text)).toEqual(
      extendedLeadersRef.pages[0].lines.map((candidate) => candidate.text),
    )
    expect(line('Body dots').text).toMatch(/^Body dots\.+value$/)
    expect(line('Body hyphens').text).toMatch(/^Body hyphens-+value$/)
    expect(line('Body underscores').text).toMatch(/^Body underscores_+value$/)
    expectNear(line('Cell middle').baselinePt, 226.05)
    expectNear(line('Footer middle').baselinePt, 744.85)
  })
})

describe('docx contextual spacing layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const baselineOf = (text: string) =>
    pageLines(contextualSpacing.pages[0]).find((line) => line.text === text)?.baselinePt ??
    Number.NaN

  it('suppresses .docx contextual spacing between same-style paragraphs', () => {
    expect(contextualSpacing.pages).toHaveLength(1)
    expect(contextualSpacing.notices).toEqual([])
    expectNear(baselineOf('Body normal one.'), 85.05)
    expectNear(baselineOf('Body normal two.'), 115.55)
    expectNear(baselineOf('Context after only.'), 146.05)
    expectNear(baselineOf('Context before and after.'), 160.55)
    expectNear(baselineOf('Context before and after.') - baselineOf('Context after only.'), 14.5)
    expectNear(baselineOf('Tight style one.'), 205.55)
    expectNear(baselineOf('Tight style two.'), 220.05)
    expectNear(baselineOf('Tight style two.') - baselineOf('Tight style one.'), 14.5)
  })

  it('keeps .docx contextual spacing in table cells and stories', () => {
    const headerOne = baselineOf('Header contextual one.')
    const headerTwo = baselineOf('Header contextual two.')
    expectNear(headerOne, 46.1)
    expectNear(headerTwo, 60.6)
    expectNear(headerTwo - headerOne, 14.5)
    const cellOne = baselineOf('Cell contextual one.')
    const cellTwo = baselineOf('Cell contextual two.')
    expectNear(cellOne, 291.55)
    expectNear(cellTwo, 306.05)
    expectNear(cellTwo - cellOne, 14.5)
    const footerOne = baselineOf('Footer contextual one.')
    const footerTwo = baselineOf('Footer contextual two.')
    expectNear(footerOne, 728.35)
    expectNear(footerTwo, 742.85)
    expectNear(footerTwo - footerOne, 14.5)
  })

  it('keeps .docx paragraph spacing unchanged around non-contextual pairs', () => {
    expectNear(baselineOf('Body normal two.') - baselineOf('Body normal one.'), 30.5)
    expectNear(
      baselineOf('Context ends before normal.') - baselineOf('Context before and after.'),
      30.5,
    )
    expectNear(baselineOf('Tight style cleared.'), 246.55)
    expectNear(baselineOf('Normal after tight.'), 277.05)
    expectNear(baselineOf('Normal after tight.') - baselineOf('Tight style cleared.'), 30.5)
    expectNear(baselineOf('After table.'), 330.5)
  })

  it('keeps .docx page layout unchanged around contextual spacing', () => {
    expect(comparePages(contextualSpacing.pages, contextualSpacingRef)).toEqual([])
    const lines = pageLines(contextualSpacing.pages[0])
    expect(lines).toHaveLength(16)
    expect(lines.map((line) => line.text)).toEqual(
      contextualSpacingRef.pages[0].lines.map((line) => line.text),
    )
  })
})

describe('docx keep-with-next and keep-lines layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('keeps .docx keep-with-next paragraphs with the following paragraph', () => {
    expect(keepParagraphs.pages).toHaveLength(4)
    expect(keepParagraphs.notices).toEqual([])
    const page1 = pageLines(keepParagraphs.pages[0]).map((line) => line.text)
    expect(page1).toHaveLength(28)
    expect(page1).not.toContain('Keep next heading.')
    const page2 = pageLines(keepParagraphs.pages[1])
    expect(page2.slice(0, 2).map((line) => line.text)).toEqual([
      'Keep next heading.',
      'After keep next.',
    ])
    expectNear(page2[0].baselinePt, 82.7)
    expectNear(page2[1].baselinePt, 105.2)
  })

  it('keeps .docx chained keep-with-next paragraphs together', () => {
    const page2 = pageLines(keepParagraphs.pages[1]).map((line) => line.text)
    expect(page2).not.toContain('Chain one keeps next.')
    const page3 = pageLines(keepParagraphs.pages[2])
    expect(page3.slice(0, 3).map((line) => line.text)).toEqual([
      'Chain one keeps next.',
      'Chain two keeps next.',
      'Chain three ends chain.',
    ])
    expectNear(page3[0].baselinePt, 82.7)
    expectNear(page3[1].baselinePt, 105.2)
    expectNear(page3[2].baselinePt, 127.7)
  })

  it('keeps .docx keep-lines paragraphs together across pages', () => {
    const page3 = pageLines(keepParagraphs.pages[2]).map((line) => line.text)
    expect(page3[page3.length - 1]).toBe('H24 third page filler.')
    const page4 = pageLines(keepParagraphs.pages[3])
    expect(page4).toHaveLength(8)
    expect(page4[0].text.startsWith('Keep lines paragraph ')).toBe(true)
    for (const line of page4.slice(1, 5)) expect(line.text.startsWith('word')).toBe(true)
    expect(page4[5].text).toBe('After keep lines.')
    expectNear(page4[0].baselinePt, 82.7)
    expectNear(page4[5].baselinePt, 163.2)
  })

  it('keeps .docx paragraph layout unchanged around keep flags', () => {
    expect(comparePages(keepParagraphs.pages, keepParagraphsRef)).toEqual([])
    expect(keepParagraphs.pages.map((page) => pageLines(page).length)).toEqual([28, 27, 27, 8])
    expectNear(pageLines(keepParagraphs.pages[0])[0].baselinePt, 82.7)
    expectNear(pageLines(keepParagraphs.pages[0])[27].baselinePt, 690.2)
    expect(pageLines(keepParagraphs.pages[3])[6].text).toBe('Cleared keep lines.')
    expect(pageLines(keepParagraphs.pages[3])[7].text).toBe('End of fixture.')
  })
})

describe('docx paragraph borders in cells and stories layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const borderLines = (color: string) =>
    linesOf(paragraphBordersStories, 0).filter((line) => line.color === color)

  it('draws .docx paragraph borders in table cells', () => {
    expect(paragraphBordersStories.pages).toHaveLength(1)
    expect(paragraphBordersStories.notices).toEqual([])
    const lines = borderLines('#0000ff')
    expect(lines).toHaveLength(4)
    expect(lines.every((line) => line.dash === 'dotted')).toBe(true)
    expect(lines.every((line) => line.widthPt === 1)).toBe(true)
    const horizontal = lines.filter((line) => line.y1Pt === line.y2Pt)
    const vertical = lines.filter((line) => line.x1Pt === line.x2Pt)
    expect(horizontal).toHaveLength(2)
    expect(vertical).toHaveLength(2)
    expectNear(Math.min(...horizontal.map((line) => line.y1Pt)), 95)
    expectNear(Math.max(...horizontal.map((line) => line.y1Pt)), 117.45)
    expectNear(Math.min(...vertical.map((line) => line.x1Pt)), 72.9)
    expectNear(Math.max(...vertical.map((line) => line.x1Pt)), 271.05)
  })

  it('draws .docx paragraph borders in headers and footers', () => {
    const header = borderLines('#ff0000')
    expect(header).toHaveLength(4)
    expect(header.every((line) => line.dash === undefined)).toBe(true)
    const headerHorizontal = header.filter((line) => line.y1Pt === line.y2Pt)
    const headerVertical = header.filter((line) => line.x1Pt === line.x2Pt)
    expectNear(Math.min(...headerHorizontal.map((line) => line.y1Pt)), 35.9)
    expectNear(Math.max(...headerHorizontal.map((line) => line.y1Pt)), 58.35)
    expectNear(Math.min(...headerVertical.map((line) => line.x1Pt)), 67.5)
    expectNear(Math.max(...headerVertical.map((line) => line.x1Pt)), 544.45)
    const footer = borderLines('#00b050')
    expect(footer).toHaveLength(4)
    expect(footer.every((line) => line.dash === 'dashed')).toBe(true)
    const footerHorizontal = footer.filter((line) => line.y1Pt === line.y2Pt)
    const footerVertical = footer.filter((line) => line.x1Pt === line.x2Pt)
    expectNear(Math.min(...footerHorizontal.map((line) => line.y1Pt)), 724.7)
    expectNear(Math.max(...footerHorizontal.map((line) => line.y1Pt)), 747.05)
    expectNear(Math.min(...footerVertical.map((line) => line.x1Pt)), 67.5)
    expectNear(Math.max(...footerVertical.map((line) => line.x1Pt)), 544.45)
  })

  it('keeps .docx cell and story layout unchanged around paragraph borders', () => {
    expect(comparePages(paragraphBordersStories.pages, paragraphBordersStoriesRef)).toEqual([])
    expect(pageLines(paragraphBordersStories.pages[0]).map((line) => line.text)).toEqual([
      'Header: bordered head.',
      'Before story borders.',
      'Cell: bordered cell.',
      'After story borders.',
      'Footer: bordered foot.',
    ])
  })
})

describe('docx styled paragraph borders layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const borderLines = (color: string) =>
    linesOf(paragraphBorderStyles, 0).filter((line) => line.color === color)

  it('draws .docx dashed paragraph borders', () => {
    expect(paragraphBorderStyles.pages).toHaveLength(1)
    expect(paragraphBorderStyles.notices).toEqual([])
    const lines = borderLines('#0000ff')
    expect(lines).toHaveLength(4)
    expect(lines.every((line) => line.dash === 'dashed')).toBe(true)
    expect(lines.every((line) => line.widthPt === 2)).toBe(true)
    const horizontal = lines.filter((line) => line.y1Pt === line.y2Pt)
    expectNear(Math.min(...horizontal.map((line) => line.y1Pt)), 95.5)
    expectNear(Math.max(...horizontal.map((line) => line.y1Pt)), 118.95)
  })

  it('draws .docx dotted paragraph borders', () => {
    const lines = borderLines('#00b050')
    expect(lines).toHaveLength(4)
    expect(lines.every((line) => line.dash === 'dotted')).toBe(true)
    const horizontal = lines.filter((line) => line.y1Pt === line.y2Pt)
    expectNear(Math.min(...horizontal.map((line) => line.y1Pt)), 130)
    expectNear(Math.max(...horizontal.map((line) => line.y1Pt)), 153.45)
  })

  it('draws .docx double paragraph borders', () => {
    const lines = borderLines('#ff8000')
    expect(lines).toHaveLength(8)
    expect(lines.every((line) => line.dash === undefined)).toBe(true)
    const horizontal = lines.filter((line) => line.y1Pt === line.y2Pt)
    expect(horizontal).toHaveLength(4)
    expectNear(Math.min(...horizontal.map((line) => line.x1Pt)), 63)
    expectNear(Math.max(...horizontal.map((line) => line.x1Pt)), 67)
    expectNear(Math.min(...horizontal.map((line) => line.x2Pt)), 545)
    expectNear(Math.max(...horizontal.map((line) => line.x2Pt)), 549)
    expectNear(Math.min(...horizontal.map((line) => line.y1Pt)), 164.5)
    expectNear(Math.max(...horizontal.map((line) => line.y1Pt)), 195.95)
    const vertical = lines.filter((line) => line.x1Pt === line.x2Pt)
    expect(vertical).toHaveLength(4)
    expectNear(Math.min(...vertical.map((line) => line.x1Pt)), 63)
    expectNear(Math.max(...vertical.map((line) => line.x1Pt)), 549)
  })

  it('keeps .docx layout and wrapping unchanged around styled paragraph borders', () => {
    expect(comparePages(paragraphBorderStyles.pages, paragraphBorderStylesRef)).toEqual([])
    expect(pageLines(paragraphBorderStyles.pages[0]).map((line) => line.text)).toEqual(
      paragraphBorderStylesRef.pages[0].lines.map((line) => line.text),
    )
    expectNear(pageLines(paragraphBorderStyles.pages[0])[1].baselinePt, 111.2)
    expectNear(pageLines(paragraphBorderStyles.pages[0])[2].baselinePt, 145.7)
    expectNear(pageLines(paragraphBorderStyles.pages[0])[3].baselinePt, 184.2)
  })
})

describe('docx paragraph borders layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const borderLines = (color: string) =>
    linesOf(paragraphBorders, 0).filter((line) => line.color === color)

  it('draws .docx paragraph borders around body paragraphs', () => {
    expect(paragraphBorders.pages).toHaveLength(1)
    expect(paragraphBorders.notices).toEqual([])
    const red = borderLines('#ff0000')
    expect(red).toHaveLength(4)
    expect(red.every((line) => line.widthPt === 1)).toBe(true)
    const top = red.find((line) => line.y1Pt === line.y2Pt && line.y1Pt < 100)!
    const bottom = red.find((line) => line.y1Pt === line.y2Pt && line.y1Pt > 100)!
    expectNear(top.y1Pt, 95)
    expectNear(top.x1Pt, 67.5)
    expectNear(top.x2Pt, 544.5)
    expectNear(bottom.y1Pt, 117.45)
  })

  it('draws .docx paragraph borders with indents and spacing', () => {
    const blue = borderLines('#0000ff')
    expect(blue).toHaveLength(4)
    const left = blue.find((line) => line.x1Pt === line.x2Pt && line.x1Pt < 150)!
    const right = blue.find((line) => line.x1Pt === line.x2Pt && line.x1Pt > 400)!
    expectNear(left.x1Pt, 103.5)
    expectNear(right.x1Pt, 508.5)
    expectNear(Math.min(left.y1Pt, left.y2Pt), 127.5)
    expectNear(Math.max(left.y1Pt, left.y2Pt), 150)
  })

  it('merges adjacent matching .docx paragraph borders', () => {
    const green = borderLines('#00b050')
    expect(green).toHaveLength(4)
    const horizontal = green.filter((line) => line.y1Pt === line.y2Pt)
    expect(horizontal).toHaveLength(2)
    expectNear(Math.min(...horizontal.map((line) => line.y1Pt)), 160)
    expectNear(Math.max(...horizontal.map((line) => line.y1Pt)), 204.95)
    expect(horizontal.some((line) => line.y1Pt > 180 && line.y1Pt < 198)).toBe(false)
    const vertical = green.filter((line) => line.x1Pt === line.x2Pt)
    expect(vertical).toHaveLength(2)
    for (const line of vertical) {
      expectNear(Math.min(line.y1Pt, line.y2Pt), 160)
      expectNear(Math.max(line.y1Pt, line.y2Pt), 204.95)
    }
  })

  it('keeps .docx layout and wrapping unchanged around paragraph borders', () => {
    expect(comparePages(paragraphBorders.pages, paragraphBordersRef)).toEqual([])
    expect(pageLines(paragraphBorders.pages[0]).map((line) => line.text)).toEqual(
      paragraphBordersRef.pages[0].lines.map((line) => line.text),
    )
    expectNear(pageLines(paragraphBorders.pages[0])[1].baselinePt, 110.2)
    expectNear(pageLines(paragraphBorders.pages[0])[2].baselinePt, 142.7)
    expectNear(pageLines(paragraphBorders.pages[0])[4].baselinePt, 197.7)
  })
})

describe('docx paragraph border between layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const borderLines = (color: string) =>
    linesOf(paragraphBorderBetween, 0).filter((line) => line.color === color)

  it('draws .docx paragraph between borders between grouped paragraphs', () => {
    expect(paragraphBorderBetween.pages).toHaveLength(1)
    expect(paragraphBorderBetween.notices).toEqual([])
    const red = borderLines('#ff0000')
    expect(red).toHaveLength(4)
    expect(red.every((line) => line.widthPt === 1)).toBe(true)
    expect(red.every((line) => line.y1Pt === line.y2Pt)).toBe(true)
    expect(red.every((line) => Math.abs(line.x1Pt - 72) <= 0.5)).toBe(true)
    expect(red.every((line) => Math.abs(line.x2Pt - 540) <= 0.5)).toBe(true)
    const singles = red.filter((line) => line.y1Pt < 200)
    expect(singles).toHaveLength(2)
    expectNear(singles[0].y1Pt, 126.5)
    expectNear(singles[1].y1Pt, 158)
    const doubles = red.filter((line) => line.y1Pt > 250)
    expect(doubles).toHaveLength(2)
    expectNear(Math.min(...doubles.map((line) => line.y1Pt)), 277)
    expectNear(Math.max(...doubles.map((line) => line.y1Pt)), 279)
    const blue = borderLines('#0000ff')
    expect(blue).toHaveLength(3)
    expectNear(blue[0].y1Pt, 95)
    expectNear(blue[1].y1Pt, 190.5)
    expectNear(blue[2].y1Pt, 245.5)
    const green = borderLines('#00b050')
    expect(green).toHaveLength(3)
    expectNear(green[0].y1Pt, 180.45)
    expectNear(green[1].y1Pt, 235.45)
    expectNear(green[2].y1Pt, 301.45)
  })

  it('adds .docx between-border spacing between grouped paragraphs', () => {
    const lines = pageLines(paragraphBorderBetween.pages[0])
    expect(lines).toHaveLength(9)
    expectNear(lines[0].baselinePt, 82.7)
    expectNear(lines[1].baselinePt, 110.2)
    expectNear(lines[2].baselinePt, 141.7)
    expectNear(lines[3].baselinePt, 173.2)
    expectNear(lines[4].baselinePt, 205.7)
    expectNear(lines[5].baselinePt, 228.2)
    expectNear(lines[6].baselinePt, 260.7)
    expectNear(lines[7].baselinePt, 294.2)
    expectNear(lines[8].baselinePt, 321.7)
  })

  it('keeps .docx layout unchanged around paragraph between borders', () => {
    expect(comparePages(paragraphBorderBetween.pages, paragraphBorderBetweenRef)).toEqual([])
    expect(pageLines(paragraphBorderBetween.pages[0]).map((line) => line.text)).toEqual(
      paragraphBorderBetweenRef.pages[0].lines.map((line) => line.text),
    )
    expectNear(pageLines(paragraphBorderBetween.pages[0])[1].xPt, 72.1)
    expect(borderLines('#ff0000').some((line) => line.y1Pt > 180 && line.y1Pt < 235)).toBe(false)
  })
})

describe('docx paragraph shading layout against the reference', () => {
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const one = (color: string) => {
    const found = rectsOf(paragraphShading, 0, color)
    expect(found).toHaveLength(1)
    return found[0]
  }

  it('draws .docx paragraph shading behind body paragraphs', () => {
    expect(paragraphShading.pages).toHaveLength(1)
    expect(paragraphShading.notices).toEqual([])
    const cream = one('#fff2cc')
    expectNear(cream.xPt, 71.95)
    expectNear(cream.yPt, 94.45)
    expectNear(cream.widthPt, 468)
    expectNear(cream.heightPt, 13.5)
  })

  it('draws .docx paragraph shading with indents and spacing', () => {
    const blue = rectsOf(paragraphShading, 0, '#d9e2f3').find((rect) => rect.yPt > 100)!
    expectNear(blue.xPt, 107.95)
    expectNear(blue.yPt, 116.95)
    expectNear(blue.widthPt, 396)
    expectNear(blue.heightPt, 28)
    const green = one('#e2efda')
    expectNear(green.xPt, 71.95)
    expectNear(green.yPt, 165.95)
    expectNear(green.widthPt, 468)
    expectNear(green.heightPt, 13.5)
  })

  it('draws .docx paragraph shading in table cells and stories', () => {
    const cell = one('#fce4d6')
    expectNear(cell.xPt, 77.15)
    expectNear(cell.yPt, 192.95)
    expectNear(cell.widthPt, 289.2)
    expectNear(cell.heightPt, 13.5)
    const header = rectsOf(paragraphShading, 0, '#d9e2f3').find((rect) => rect.yPt < 60)!
    expectNear(header.xPt, 71.95)
    expectNear(header.yPt, 35.35)
    expectNear(header.widthPt, 468)
    expectNear(header.heightPt, 13.5)
    const footer = one('#ede7f6')
    expectNear(footer.xPt, 71.95)
    expectNear(footer.yPt, 734.15)
    expectNear(footer.widthPt, 468)
    expectNear(footer.heightPt, 13.4)
  })

  it('keeps .docx layout and wrapping unchanged around paragraph shading', () => {
    expect(comparePages(paragraphShading.pages, paragraphShadingRef)).toEqual([])
    expect(pageLines(paragraphShading.pages[0]).map((line) => line.text)).toEqual(
      paragraphShadingRef.pages[0].lines.map((line) => line.text),
    )
    expect(rectsOf(paragraphShading, 0).map((rect) => rect.color)).toEqual([
      '#fff2cc',
      '#d9e2f3',
      '#e2efda',
      '#fce4d6',
      '#d9e2f3',
      '#ede7f6',
    ])
  })
})

describe('docx pattern paragraph shading layout', () => {
  const pattern = (val: string, color: string, fill: string) =>
    `<w:shd w:val="${val}" w:color="${color}" w:fill="${fill}"/>`
  const rects = (result: LayoutResult) =>
    result.pages.flatMap((page) =>
      page.shapes.filter((shape): shape is RectShape => shape.kind === 'rect'),
    )

  it('draws .docx pattern paragraph shading as a blended solid fill', async () => {
    const bytes = buildDocx({
      body:
        textParagraph('Red pattern', pattern('pct25', 'FF0000', 'FFFFFF')) +
        textParagraph('Grey pattern', pattern('pct50', '000000', 'FFFFFF')),
    })
    const result = await layoutDocument(bytes, fonts)
    expect(rects(result).map((rect) => rect.color)).toEqual(['#ffbfbf', '#808080'])
  })

  it('draws .docx pattern paragraph shading in table cells and stories', async () => {
    const bytes = buildDocx({
      body:
        textParagraph('Before pattern stories.') +
        tableXml(
          [
            tableRow([
              tableCell(textParagraph('Cell pattern', pattern('pct25', '0000FF', 'FFFFFF'))),
            ]),
          ],
          { grid: [6000] },
        ),
      headerXml: headerFooterXml(
        'header',
        textParagraph('Header pattern', pattern('pct50', 'FF0000', 'FFFFFF')),
      ),
      footerXml: headerFooterXml(
        'footer',
        textParagraph('Footer pattern', pattern('pct25', '000000', 'FFFFFF')),
      ),
    })
    const result = await layoutDocument(bytes, fonts)
    expect(rects(result).map((rect) => rect.color)).toEqual(['#bfbfff', '#ff8080', '#bfbfbf'])
  })

  it('draws supported .docx pattern paragraph shading without a skipped-content notice', async () => {
    const bytes = buildDocx({
      body: textParagraph('Pattern notice', pattern('pct25', 'FF0000', 'FFFFFF')),
    })
    const result = await layoutDocument(bytes, fonts)
    expect(result.notices).toEqual([])
    expect(rects(result).map((rect) => rect.color)).toEqual(['#ffbfbf'])
  })

  it('keeps .docx layout unchanged around pattern paragraph shading', async () => {
    const plain = await layoutDocument(
      buildDocx({ body: textParagraph('Pattern layout shares text.') }),
      fonts,
    )
    const patterned = await layoutDocument(
      buildDocx({
        body: textParagraph('Pattern layout shares text.', pattern('pct25', 'FF0000', 'FFFFFF')),
      }),
      fonts,
    )
    expect(patterned.notices).toEqual([])
    const plainLines = pageLines(plain.pages[0])
    const patternLines = pageLines(patterned.pages[0])
    expect(patternLines.map((line) => line.text)).toEqual(plainLines.map((line) => line.text))
    for (const [index, line] of patternLines.entries()) {
      expect(line.baselinePt).toBeCloseTo(plainLines[index].baselinePt, 5)
      expect(line.xPt).toBeCloseTo(plainLines[index].xPt, 5)
      expect(
        line.fragments.map((fragment) => ({
          text: fragment.text,
          xPt: fragment.xPt,
          widthPt: fragment.widthPt,
        })),
      ).toEqual(
        plainLines[index].fragments.map((fragment) => ({
          text: fragment.text,
          xPt: fragment.xPt,
          widthPt: fragment.widthPt,
        })),
      )
    }
  })
})

describe('docx font-feature glyph fallbacks', () => {
  const featureFont = '<w:rFonts w:ascii="Carlito" w:hAnsi="Carlito"/>'

  it('draws .docx superscript and subscript runs with synthetic glyph fallbacks for feature fonts', async () => {
    const result = await layoutDocument(
      buildDocx({
        body:
          `<w:p>${textRun('Base', featureFont)}` +
          `${textRun('2', `${featureFont}<w:vertAlign w:val="superscript"/>`)}` +
          `${textRun(' and ', featureFont)}` +
          `${textRun('n', `${featureFont}<w:vertAlign w:val="subscript"/>`)}</w:p>`,
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    const superscript = fragments.find((fragment) => fragment.text === '2')!
    expect(superscript).toMatchObject({
      fontSizePt: 6.4,
      verticalAlign: 'superscript',
      fontFamily: 'Carlito',
    })
    const subscript = fragments.find((fragment) => fragment.text === 'n')!
    expect(subscript).toMatchObject({
      fontSizePt: 6.4,
      verticalAlign: 'subscript',
      fontFamily: 'Carlito',
    })
  })

  it('draws .docx small-caps runs with synthetic scaled uppercase fallback for feature fonts', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: `<w:p>${textRun('Small Caps', `${featureFont}<w:smallCaps/>`)}</w:p>`,
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const line = pageLines(result.pages[0])[0]
    expect(line.text).toBe('SMALL CAPS')
    expect(line.fragments.find((fragment) => fragment.text === 'MALL')).toMatchObject({
      fontSizePt: 8.8,
      smallCaps: true,
      fontFamily: 'Carlito',
    })
  })
})

describe('docx drawing effects fallback', () => {
  const effectXml =
    '<a:effectLst>' +
    '<a:outerShdw blurRad="63500" dist="38100" dir="2700000" algn="tl"><a:srgbClr val="000000"/></a:outerShdw>' +
    '<a:reflection blurRad="6350" stA="50000" endA="0"/><a:glow rad="63500"><a:srgbClr val="FF0000"/></a:glow>' +
    '<a:softEdge rad="12700"/></a:effectLst><a:sp3d/>'

  it('draws .docx inline pictures with drawing effects as plain pictures at stored extents', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: `<w:p>${inlinePictureXml('rId5', { cx: 914400, cy: 457200, effectXml })}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.pages[0].images).toHaveLength(1)
    expect(result.pages[0].images[0]).toMatchObject({ widthPt: 72, heightPt: 36 })
  })

  it('draws .docx anchored pictures with drawing effects as plain pictures at stored positions', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: `<w:p>${anchoredPictureXml('rId5', {
          cx: 914400,
          cy: 457200,
          hOffset: 914400,
          vOffset: 914400,
          effectXml,
        })}${textRun('Effect anchor')}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.pages[0].images).toHaveLength(1)
    expect(result.pages[0].images[0]).toMatchObject({
      xPt: 72,
      topPt: 72,
      widthPt: 72,
      heightPt: 36,
    })
  })
})

describe('docx ICO and AVIF pictures', () => {
  const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
  const icoStub = () => {
    const bytes = new Uint8Array(22)
    bytes[2] = 1
    bytes[4] = 1
    return bytes
  }
  const avifStub = () =>
    new Uint8Array([0, 0, 0, 24, 0x66, 0x74, 0x79, 0x70, 0x61, 0x76, 0x69, 0x66, 0, 0, 0, 0])
  const images = () => [
    { id: 'rId5', bytes: icoStub(), extension: 'ico' as const },
    { id: 'rId6', bytes: avifStub(), extension: 'avif' as const },
  ]
  const imageRels = () =>
    new TextEncoder().encode(
      XML +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/rId5.ico"/>' +
        '<Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/rId6.avif"/>' +
        '</Relationships>',
    )

  it('draws .docx ICO and AVIF pictures at their stored extents', async () => {
    const result = await layoutDocument(
      buildDocx({
        body:
          `<w:p>${inlinePictureXml('rId5', { cx: 914400, cy: 457200 })}</w:p>` +
          `<w:p>${inlinePictureXml('rId6', { cx: 457200, cy: 228600 })}</w:p>`,
        images: images(),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.assets.map((asset) => asset.mediaType)).toEqual(['image/x-icon', 'image/avif'])
    expect(result.pages[0].images[0]).toMatchObject({ widthPt: 72, heightPt: 36 })
    expect(result.pages[0].images[1]).toMatchObject({ widthPt: 36, heightPt: 18 })
  })

  it('draws .docx ICO and AVIF pictures in inline, anchored, table-cell and header or footer positions', async () => {
    const result = await layoutDocument(
      buildDocx({
        body:
          `<w:p>${textRun('Inline ')}${inlinePictureXml('rId5', { id: 1 })}</w:p>` +
          `<w:p>${anchoredPictureXml('rId6', { id: 2, hOffset: 914400, vOffset: 914400 })}${textRun('Anchored')}</w:p>` +
          tableXml([tableRow([tableCell(`<w:p>${inlinePictureXml('rId5', { id: 3 })}</w:p>`)])], {
            grid: [3000],
          }),
        headerXml: headerFooterXml('header', `<w:p>${inlinePictureXml('rId6', { id: 4 })}</w:p>`),
        footerXml: headerFooterXml('footer', `<w:p>${inlinePictureXml('rId5', { id: 5 })}</w:p>`),
        images: images(),
        extraEntries: [
          { name: 'word/_rels/header1.xml.rels', data: imageRels() },
          { name: 'word/_rels/footer1.xml.rels', data: imageRels() },
        ],
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.assets.map((asset) => asset.mediaType)).toEqual(['image/x-icon', 'image/avif'])
    expect(result.pages[0].images.length).toBeGreaterThanOrEqual(5)
  })

  it('preserves .docx ICO and AVIF picture crops, rotations and flips', async () => {
    const transform = {
      cx: 914400,
      cy: 457200,
      crop: { left: 10000, right: 0, top: 0, bottom: 0 },
      rotation: 90,
      flipH: true,
      flipV: true,
    }
    const result = await layoutDocument(
      buildDocx({
        body:
          `<w:p>${inlinePictureXml('rId5', { id: 1, ...transform })}</w:p>` +
          `<w:p>${inlinePictureXml('rId6', { id: 2, ...transform })}</w:p>`,
        images: images(),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.pages[0].images[0]).toMatchObject({
      rotation: 90,
      flipH: true,
      flipV: true,
      crop: { left: 0, right: 0, top: 0.1, bottom: 0 },
    })
    expect(result.pages[0].images[1]).toMatchObject({
      rotation: 90,
      flipH: true,
      flipV: true,
      crop: { left: 0, right: 0, top: 0.1, bottom: 0 },
    })
  })

  it('reports malformed .docx ICO or AVIF media in a skipped-content notice', async () => {
    const malformed = [
      { id: 'rId5', bytes: new Uint8Array([0, 0, 1, 0, 0, 0]), extension: 'ico' as const },
      { id: 'rId5', bytes: new Uint8Array([0, 0]), extension: 'ico' as const },
      {
        id: 'rId5',
        bytes: new Uint8Array([0, 0, 0, 12, ...new TextEncoder().encode('ftypmif1')]),
        extension: 'avif' as const,
      },
      { id: 'rId5', bytes: new Uint8Array([0, 0, 0]), extension: 'avif' as const },
    ]
    for (const image of malformed) {
      const result = await layoutDocument(
        buildDocx({ body: `<w:p>${inlinePictureXml('rId5')}</w:p>`, images: [image] }),
        fonts,
      )
      expect(result.notices).toMatchObject([{ kind: 'drawing', count: 1 }])
      expect(result.assets).toEqual([])
    }
  })

  it('draws supported .docx ICO and AVIF pictures without a skipped-content notice', async () => {
    const result = await layoutDocument(
      buildDocx({
        body:
          `<w:p>${inlinePictureXml('rId5', { id: 1 })}</w:p>` +
          `<w:p>${inlinePictureXml('rId6', { id: 2 })}</w:p>`,
        images: images(),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.pages[0].images).toHaveLength(2)
  })
})

describe('docx gradient and patterned underline fill fallbacks', () => {
  const gradientFill =
    '<w14:uFill xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">' +
    '<w14:gradFill><w14:gsLst>' +
    '<w14:gs w14:pos="0"><w14:srgbClr w14:val="FF0000"/></w14:gs>' +
    '<w14:gs w14:pos="100000"><w14:srgbClr w14:val="0000FF"/></w14:gs>' +
    '</w14:gsLst></w14:gradFill></w14:uFill>'
  const patternFill =
    '<w14:uFill xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" ' +
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
    '<w14:pattFill><a:fgClr><a:srgbClr val="FF0000"/></a:fgClr>' +
    '<a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></w14:pattFill></w14:uFill>'

  it('draws .docx gradient underline fill as a blended solid colour', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: textParagraph('Gradient underline', '', `<w:u w:val="single"/>${gradientFill}`),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const fragment = result.pages[0].fragments.find(
      (candidate) => candidate.text === 'Gradient underline',
    )!
    expect(fragment.underlineColor).toBe('#800080')
  })

  it('draws .docx patterned underline fill as a blended solid colour', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: textParagraph('Pattern underline', '', `<w:u w:val="single"/>${patternFill}`),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const fragment = result.pages[0].fragments.find(
      (candidate) => candidate.text === 'Pattern underline',
    )!
    expect(fragment.underlineColor).toBe('#ff8080')
  })

  it('preserves .docx underline style around gradient and patterned fills', async () => {
    const result = await layoutDocument(
      buildDocx({
        body:
          textParagraph('Double gradient', '', `<w:u w:val="double"/>${gradientFill}`) +
          textParagraph('Words pattern', '', `<w:u w:val="words"/>${patternFill}`),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const double = result.pages[0].fragments.find(
      (candidate) => candidate.text === 'Double gradient',
    )!
    expect(double).toMatchObject({ underlineStyle: 'double', underlineColor: '#800080' })
    const words = result.pages[0].fragments.find((candidate) => candidate.text === 'Words pattern')!
    expect(words).toMatchObject({ underlineWords: true, underlineColor: '#ff8080' })
  })

  it('draws supported .docx gradient and patterned underline fills in body, table cells and stories without a skipped-content notice', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: tableXml(
          [
            tableRow([
              tableCell(
                textParagraph('Cell underline', '', `<w:u w:val="single"/>${gradientFill}`),
              ),
            ]),
          ],
          { grid: [6000] },
        ),
        headerXml: headerFooterXml(
          'header',
          textParagraph('Header underline', '', `<w:u w:val="single"/>${patternFill}`),
        ),
        footerXml: headerFooterXml(
          'footer',
          textParagraph('Footer underline', '', `<w:u w:val="single"/>${gradientFill}`),
        ),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments.find((fragment) => fragment.text === 'Cell underline')?.underlineColor).toBe(
      '#800080',
    )
    expect(fragments.find((fragment) => fragment.text === 'Header underline')?.underlineColor).toBe(
      '#ff8080',
    )
    expect(fragments.find((fragment) => fragment.text === 'Footer underline')?.underlineColor).toBe(
      '#800080',
    )
  })
})

describe('docx gradient paragraph shading fallback', () => {
  const gradient = (stops: string[], fill?: string) =>
    `<w:shd w:val="gradient" w:color="auto"${fill ? ` w:fill="${fill}"` : ''}>` +
    '<w14:gradFill xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w14:gsLst>' +
    stops
      .map(
        (color, index) =>
          `<w14:gs w14:pos="${index === 0 ? 0 : 100000}"><w14:srgbClr w14:val="${color}"/></w14:gs>`,
      )
      .join('') +
    '</w14:gsLst></w14:gradFill></w:shd>'
  const rects = (result: LayoutResult) =>
    result.pages.flatMap((page) =>
      page.shapes.filter((shape): shape is RectShape => shape.kind === 'rect'),
    )

  it('draws .docx gradient paragraph shading as a blended solid fill', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: textParagraph('Gradient blend', gradient(['FF0000', '00FF00', '0000FF'])),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(rects(result).map((rect) => rect.color)).toEqual(['#555555'])
  })

  it('draws .docx gradient paragraph shading in table cells and stories', async () => {
    const result = await layoutDocument(
      buildDocx({
        body:
          textParagraph('Before gradient stories.') +
          tableXml(
            [tableRow([tableCell(textParagraph('Cell gradient', gradient(['FF0000', 'FFFF00'])))])],
            { grid: [6000] },
          ),
        headerXml: headerFooterXml(
          'header',
          textParagraph('Header gradient', gradient(['000000', 'FFFFFF'])),
        ),
        footerXml: headerFooterXml(
          'footer',
          textParagraph('Footer gradient', gradient(['FF0000', '0000FF'])),
        ),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(rects(result).map((rect) => rect.color)).toEqual(['#ff8000', '#808080', '#800080'])
  })

  it('falls back to stored hex fill when .docx gradient stop colours are absent or unreadable', async () => {
    const result = await layoutDocument(
      buildDocx({
        body:
          textParagraph('Fill only', '<w:shd w:val="gradient" w:color="auto" w:fill="4472C4"/>') +
          textParagraph('Unreadable stops', gradient(['nothex'], '00B0F0')),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(rects(result).map((rect) => rect.color)).toEqual(['#4472c4', '#00b0f0'])
  })

  it('preserves paragraph text, borders and spacing around .docx gradient paragraph shading', async () => {
    const formatting =
      '<w:spacing w:before="120" w:after="120"/>' +
      '<w:pBdr><w:top w:val="single" w:sz="8" w:space="4" w:color="000000"/></w:pBdr>'
    const plain = await layoutDocument(
      buildDocx({ body: textParagraph('Gradient layout shares text.', formatting) }),
      fonts,
    )
    const shaded = await layoutDocument(
      buildDocx({
        body: textParagraph(
          'Gradient layout shares text.',
          formatting + gradient(['FF0000', 'FFFF00']),
        ),
      }),
      fonts,
    )
    expect(shaded.notices).toEqual([])
    const plainLines = pageLines(plain.pages[0])
    const shadedLines = pageLines(shaded.pages[0])
    expect(shadedLines.map((line) => line.text)).toEqual(plainLines.map((line) => line.text))
    for (const [index, line] of shadedLines.entries()) {
      expect(line.baselinePt).toBeCloseTo(plainLines[index].baselinePt, 5)
      expect(line.xPt).toBeCloseTo(plainLines[index].xPt, 5)
    }
    expect(plain.pages[0].shapes.length).toBeGreaterThan(0)
    expect(
      shaded.pages[0].shapes.filter(
        (shape) => !(shape.kind === 'rect' && shape.color === '#ff8000'),
      ),
    ).toEqual(plain.pages[0].shapes)
    expect(rects(shaded).some((rect) => rect.color === '#ff8000')).toBe(true)
  })

  it('draws supported .docx gradient paragraph shading without a skipped-content notice', async () => {
    const result = await layoutDocument(
      buildDocx({ body: textParagraph('Gradient notice', gradient(['FF0000', '0000FF'])) }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(rects(result).map((rect) => rect.color)).toEqual(['#800080'])
  })
})

describe('docx language-specific casing layout', () => {
  const texts = (result: LayoutResult, pageIndex = 0) =>
    pageLines(result.pages[pageIndex]).map((line) => line.text)
  const fragment = (result: LayoutResult, text: string, pageIndex = 0) =>
    pageLines(result.pages[pageIndex])
      .flatMap((line) => line.fragments)
      .find((candidate) => candidate.text.trim() === text)!

  it('draws .docx language-specific uppercase casing for all-caps and small-caps runs', async () => {
    const bytes = buildDocx({
      body:
        `<w:p>${textRun('istanbul city', '<w:caps/><w:lang w:val="tr-TR"/>')}</w:p>` +
        `<w:p>${textRun('izmir', '<w:smallCaps/><w:lang w:val="tr-TR"/>')}</w:p>`,
    })
    const result = await layoutDocument(bytes, fonts)
    expect(texts(result)).toEqual(['\u0130STANBUL C\u0130TY', '\u0130ZM\u0130R'])
    expect(fragment(result, '\u0130ZM\u0130R')).toMatchObject({ smallCaps: true, fontSizePt: 8.8 })
  })

  it('draws .docx language-specific casing in table cells and stories', async () => {
    const bytes = buildDocx({
      body:
        textParagraph('Before language casing.') +
        tableXml(
          [
            tableRow([
              tableCell(`<w:p>${textRun('istanbul', '<w:caps/><w:lang w:val="tr-TR"/>')}</w:p>`),
            ]),
          ],
          { grid: [6000] },
        ),
      headerXml: headerFooterXml(
        'header',
        `<w:p>${textRun('izmir', '<w:smallCaps/><w:lang w:val="tr-TR"/>')}</w:p>`,
      ),
      footerXml: headerFooterXml(
        'footer',
        `<w:p>${textRun('istanbul', '<w:caps/><w:lang w:val="tr-TR"/>')}</w:p>`,
      ),
    })
    const result = await layoutDocument(bytes, fonts)
    expect(texts(result)).toEqual([
      '\u0130ZM\u0130R',
      'Before language casing.',
      '\u0130STANBUL',
      '\u0130STANBUL',
    ])
  })

  it('falls back to standard uppercase when the run language is missing or invalid', async () => {
    const bytes = buildDocx({
      body:
        `<w:p>${textRun('istanbul', '<w:caps/>')}</w:p>` +
        `<w:p>${textRun('istanbul', '<w:caps/><w:lang w:val="not a tag"/>')}</w:p>`,
    })
    const result = await layoutDocument(bytes, fonts)
    expect(texts(result)).toEqual(['ISTANBUL', 'ISTANBUL'])
  })

  it('draws supported .docx language-specific casing without a skipped-content notice', async () => {
    const bytes = buildDocx({
      body:
        `<w:p>${textRun('istanbul', '<w:caps/><w:lang w:val="tr-TR"/>')}</w:p>` +
        `<w:p>${textRun('izmir', '<w:smallCaps/><w:lang w:val="tr-TR"/>')}</w:p>`,
    })
    const result = await layoutDocument(bytes, fonts)
    expect(result.notices).toEqual([])
    expect(texts(result)).toEqual(['\u0130STANBUL', '\u0130ZM\u0130R'])
  })

  it('keeps .docx layout unchanged around language-specific casing', async () => {
    const explicit = await layoutDocument(
      buildDocx({
        body: `<w:p>${textRun('Before ')}${textRun('\u0130STANBUL')}${textRun(' after.')}</w:p>`,
      }),
      fonts,
    )
    const cased = await layoutDocument(
      buildDocx({
        body: `<w:p>${textRun('Before ')}${textRun('istanbul', '<w:caps/><w:lang w:val="tr-TR"/>')}${textRun(' after.')}</w:p>`,
      }),
      fonts,
    )
    expect(cased.notices).toEqual([])
    const explicitLines = pageLines(explicit.pages[0])
    const casedLines = pageLines(cased.pages[0])
    expect(casedLines.map((line) => line.text)).toEqual(explicitLines.map((line) => line.text))
    const rightEdge = (line: { fragments: Array<{ xPt: number; widthPt: number }> }) =>
      Math.max(...line.fragments.map((fragment) => fragment.xPt + fragment.widthPt))
    for (const [index, line] of casedLines.entries()) {
      expect(line.baselinePt).toBeCloseTo(explicitLines[index].baselinePt, 5)
      expect(line.xPt).toBeCloseTo(explicitLines[index].xPt, 5)
      expect(rightEdge(line)).toBeCloseTo(rightEdge(explicitLines[index]), 5)
      expect(line.fragments.map((fragment) => fragment.text).join('')).toBe(line.text)
    }
  })
})

describe('docx table styles and conditional banding layout', () => {
  const withStyles = (extra: string) => DEFAULT_STYLES.replace('</w:styles>', `${extra}</w:styles>`)
  const rects = (result: LayoutResult) =>
    result.pages.flatMap((page) =>
      page.shapes.filter((shape): shape is RectShape => shape.kind === 'rect'),
    )
  const lineColors = (result: LayoutResult) =>
    result.pages
      .flatMap((page) => page.shapes.filter((shape): shape is LineShape => shape.kind === 'line'))
      .map((shape) => shape.color)
  const cell = (text: string, tcPr = '') => tableCell(textParagraph(text), tcPr)
  const row = (cells: string[]) => tableRow(cells)
  const table = (tblPr: string, rows: string[], grid = [3000, 3000]) =>
    tableXml(rows, { grid, tblPr })

  it('applies .docx table style borders shading margins and alignment', async () => {
    const styles = withStyles(
      '<w:style w:type="table" w:styleId="ParentTable"><w:name w:val="Parent Table"/>' +
        '<w:tblPr><w:shd w:val="clear" w:fill="FFFF00"/>' +
        '<w:tblCellMar><w:top w:w="100" w:type="dxa"/><w:left w:w="200" w:type="dxa"/>' +
        '<w:bottom w:w="120" w:type="dxa"/><w:right w:w="180" w:type="dxa"/></w:tblCellMar>' +
        '</w:tblPr></w:style>' +
        '<w:style w:type="table" w:styleId="BaseTable"><w:name w:val="Base Table"/>' +
        '<w:basedOn w:val="ParentTable"/>' +
        '<w:tblPr><w:tblBorders>' +
        '<w:top w:val="single" w:sz="8" w:color="FF0000"/>' +
        '<w:left w:val="single" w:sz="8" w:color="FF0000"/>' +
        '<w:bottom w:val="single" w:sz="8" w:color="FF0000"/>' +
        '<w:right w:val="single" w:sz="8" w:color="FF0000"/>' +
        '<w:insideH w:val="single" w:sz="4" w:color="00FF00"/>' +
        '<w:insideV w:val="single" w:sz="4" w:color="0000FF"/>' +
        '</w:tblBorders><w:tblInd w:w="360" w:type="dxa"/></w:tblPr></w:style>' +
        '<w:style w:type="table" w:styleId="CenterTable"><w:name w:val="Center Table"/>' +
        '<w:basedOn w:val="BaseTable"/><w:tblPr><w:jc w:val="center"/></w:tblPr></w:style>',
    )
    const body = table('<w:tblStyle w:val="BaseTable"/>', [
      row([cell('A1'), cell('A2')]),
      row([cell('B1'), cell('B2')]),
    ])
    const result = await layoutDocument(buildDocx({ styles, body }), fonts)
    expect(result.notices).toEqual([])
    expect(rects(result).map((rect) => rect.color)).toEqual([
      '#ffff00',
      '#ffff00',
      '#ffff00',
      '#ffff00',
    ])
    expect(rects(result)[0].xPt).toBeCloseTo(80, 1)
    expect(lineColors(result)).toContain('#ff0000')
    expect(lineColors(result)).toContain('#00ff00')
    expect(lineColors(result)).toContain('#0000ff')
    expect(pageLines(result.pages[0])[0].xPt).toBeCloseTo(90, 1)

    const centered = await layoutDocument(
      buildDocx({
        styles,
        body: table('<w:tblStyle w:val="CenterTable"/>', [
          row([cell('Centered 1'), cell('Centered 2')]),
        ]),
      }),
      fonts,
    )
    expect(rects(centered)[0].xPt).toBeGreaterThan(140)
  })

  it('applies .docx table style conditional first and last row and column formatting', async () => {
    const style =
      '<w:style w:type="table" w:styleId="ConditionalTable"><w:name w:val="Conditional Table"/>' +
      '<w:tblPr><w:shd w:val="clear" w:fill="EEEEEE"/></w:tblPr>' +
      '<w:tblStylePr w:type="firstRow"><w:tcPr><w:shd w:val="clear" w:fill="FF0000"/></w:tcPr></w:tblStylePr>' +
      '<w:tblStylePr w:type="lastRow"><w:tcPr><w:shd w:val="clear" w:fill="00FF00"/></w:tcPr></w:tblStylePr>' +
      '<w:tblStylePr w:type="firstCol"><w:tcPr><w:shd w:val="clear" w:fill="0000FF"/></w:tcPr></w:tblStylePr>' +
      '<w:tblStylePr w:type="lastCol"><w:tcPr><w:shd w:val="clear" w:fill="FFFF00"/></w:tcPr></w:tblStylePr>' +
      '</w:style>'
    const body = table(
      '<w:tblStyle w:val="ConditionalTable"/>' +
        '<w:tblLook w:firstRow="1" w:lastRow="1" w:firstColumn="1" w:lastColumn="1" ' +
        'w:noHBand="1" w:noVBand="1"/>',
      [
        row([cell('A1'), cell('A2'), cell('A3')]),
        row([cell('B1'), cell('B2'), cell('B3')]),
        row([cell('C1'), cell('C2'), cell('C3')]),
      ],
      [2000, 2000, 2000],
    )
    const result = await layoutDocument(buildDocx({ styles: withStyles(style), body }), fonts)
    expect(rects(result).map((rect) => rect.color)).toEqual([
      '#0000ff',
      '#ff0000',
      '#ffff00',
      '#0000ff',
      '#eeeeee',
      '#ffff00',
      '#0000ff',
      '#00ff00',
      '#ffff00',
    ])
  })

  it('applies .docx table style horizontal and vertical banding according to table look', async () => {
    const style =
      '<w:style w:type="table" w:styleId="BandTable"><w:name w:val="Band Table"/>' +
      '<w:tblStylePr w:type="band1Horz"><w:tcPr><w:shd w:val="clear" w:fill="FF0000"/></w:tcPr></w:tblStylePr>' +
      '<w:tblStylePr w:type="band2Horz"><w:tcPr><w:shd w:val="clear" w:fill="00FF00"/></w:tcPr></w:tblStylePr>' +
      '<w:tblStylePr w:type="band1Vert"><w:tcPr><w:shd w:val="clear" w:fill="0000FF"/></w:tcPr></w:tblStylePr>' +
      '<w:tblStylePr w:type="band2Vert"><w:tcPr><w:shd w:val="clear" w:fill="FFFF00"/></w:tcPr></w:tblStylePr>' +
      '</w:style>'
    const styles = withStyles(style)
    const horizontal = await layoutDocument(
      buildDocx({
        styles,
        body: table('<w:tblStyle w:val="BandTable"/><w:tblLook w:noVBand="1"/>', [
          row([cell('H1'), cell('H2')]),
          row([cell('H3'), cell('H4')]),
        ]),
      }),
      fonts,
    )
    expect(rects(horizontal).map((rect) => rect.color)).toEqual([
      '#ff0000',
      '#ff0000',
      '#00ff00',
      '#00ff00',
    ])
    const vertical = await layoutDocument(
      buildDocx({
        styles,
        body: table('<w:tblStyle w:val="BandTable"/><w:tblLook w:noHBand="1"/>', [
          row([cell('V1'), cell('V2')]),
          row([cell('V3'), cell('V4')]),
        ]),
      }),
      fonts,
    )
    expect(rects(vertical).map((rect) => rect.color)).toEqual([
      '#0000ff',
      '#ffff00',
      '#0000ff',
      '#ffff00',
    ])
  })

  it('keeps direct .docx table and cell formatting over table style formatting', async () => {
    const style =
      '<w:style w:type="table" w:styleId="DirectTable"><w:name w:val="Direct Table"/>' +
      '<w:tblPr><w:tblBorders><w:top w:val="single" w:sz="8" w:color="FF0000"/>' +
      '<w:left w:val="single" w:sz="8" w:color="FF0000"/>' +
      '<w:bottom w:val="single" w:sz="8" w:color="FF0000"/>' +
      '<w:right w:val="single" w:sz="8" w:color="FF0000"/></w:tblBorders>' +
      '<w:shd w:val="clear" w:fill="FFFF00"/>' +
      '<w:tblCellMar><w:left w:w="200" w:type="dxa"/></w:tblCellMar></w:tblPr>' +
      '<w:tblStylePr w:type="firstRow"><w:tcPr><w:shd w:val="clear" w:fill="FF0000"/></w:tcPr></w:tblStylePr>' +
      '</w:style>'
    const body = table(
      '<w:tblStyle w:val="DirectTable"/>' +
        '<w:tblBorders><w:top w:val="single" w:sz="8" w:color="00FF00"/>' +
        '<w:left w:val="single" w:sz="8" w:color="00FF00"/>' +
        '<w:bottom w:val="single" w:sz="8" w:color="00FF00"/>' +
        '<w:right w:val="single" w:sz="8" w:color="00FF00"/>' +
        '<w:insideH w:val="single" w:sz="4" w:color="00FF00"/>' +
        '<w:insideV w:val="single" w:sz="4" w:color="00FF00"/></w:tblBorders>' +
        '<w:shd w:val="clear" w:fill="00FFFF"/>' +
        '<w:tblCellMar><w:left w:w="500" w:type="dxa"/></w:tblCellMar>' +
        '<w:tblLook w:firstRow="1"/>',
      [row([cell('Direct cell', '<w:shd w:val="clear" w:fill="FF00FF"/>'), cell('Table cell')])],
    )
    const result = await layoutDocument(buildDocx({ styles: withStyles(style), body }), fonts)
    expect(rects(result).map((rect) => rect.color)).toEqual(['#ff00ff', '#00ffff'])
    expect(lineColors(result)).toContain('#00ff00')
    expect(lineColors(result)).not.toContain('#ff0000')
    expect(pageLines(result.pages[0])[0].xPt).toBeGreaterThan(90)
  })

  it('draws supported .docx table styles without a skipped-content notice', async () => {
    const style =
      '<w:style w:type="table" w:styleId="NoticeTable"><w:name w:val="Notice Table"/>' +
      '<w:tblPr><w:shd w:val="clear" w:fill="D9E2F3"/></w:tblPr></w:style>'
    const result = await layoutDocument(
      buildDocx({
        styles: withStyles(style),
        body: table('<w:tblStyle w:val="NoticeTable"/>', [
          row([cell('Notice 1'), cell('Notice 2')]),
        ]),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(rects(result).map((rect) => rect.color)).toEqual(['#d9e2f3', '#d9e2f3'])
  })

  it('keeps .docx layout unchanged around table style formatting', async () => {
    const borderAndShading =
      '<w:tblBorders><w:top w:val="single" w:sz="8" w:color="4472C4"/>' +
      '<w:left w:val="single" w:sz="8" w:color="4472C4"/>' +
      '<w:bottom w:val="single" w:sz="8" w:color="4472C4"/>' +
      '<w:right w:val="single" w:sz="8" w:color="4472C4"/>' +
      '<w:insideH w:val="single" w:sz="4" w:color="4472C4"/>' +
      '<w:insideV w:val="single" w:sz="4" w:color="4472C4"/></w:tblBorders>' +
      '<w:shd w:val="clear" w:fill="D9E2F3"/>'
    const styles = withStyles(
      '<w:style w:type="table" w:styleId="BorderTable"><w:name w:val="Border Table"/>' +
        `<w:tblPr>${borderAndShading}</w:tblPr></w:style>`,
    )
    const rows = () => [
      row([cell('Same 1'), cell('Same 2')]),
      row([cell('Same 3'), cell('Same 4')]),
    ]
    const styled = await layoutDocument(
      buildDocx({ styles, body: table('<w:tblStyle w:val="BorderTable"/>', rows()) }),
      fonts,
    )
    const direct = await layoutDocument(buildDocx({ body: table(borderAndShading, rows()) }), fonts)
    expect(styled.notices).toEqual([])
    const styledLines = pageLines(styled.pages[0])
    const directLines = pageLines(direct.pages[0])
    expect(styledLines.map((line) => line.text)).toEqual(directLines.map((line) => line.text))
    for (const [index, line] of styledLines.entries()) {
      expect(line.xPt).toBeCloseTo(directLines[index].xPt, 5)
      expect(line.baselinePt).toBeCloseTo(directLines[index].baselinePt, 5)
    }
    expect(
      rects(styled).map((rect) => ({
        x: rect.xPt,
        y: rect.yPt,
        w: rect.widthPt,
        h: rect.heightPt,
      })),
    ).toEqual(
      rects(direct).map((rect) => ({
        x: rect.xPt,
        y: rect.yPt,
        w: rect.widthPt,
        h: rect.heightPt,
      })),
    )
  })
})

describe('docx floating table fallback layout', () => {
  const floatingTable = (cells: string[], tblPr = '<w:tblpPr w:leftFromText="0"/>') =>
    tableXml([tableRow(cells)], { grid: [3000, 2000], tblPr })
  const fragment = (result: LayoutResult, text: string) =>
    result.pages[0].fragments.find((candidate) => candidate.text.trim() === text)!

  it('draws .docx floating tables in document flow at their stored grid widths', async () => {
    const result = await layoutDocument(
      buildDocx({
        body:
          textParagraph('Before float.') +
          floatingTable([
            tableCell(textParagraph('Left cell')),
            tableCell(textParagraph('Right cell')),
          ]) +
          textParagraph('After float.'),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const left = fragment(result, 'Left cell')
    const right = fragment(result, 'Right cell')
    expect(right.xPt - left.xPt).toBeCloseTo(150, 0)
    expect(fragment(result, 'Before float.').baselinePt).toBeLessThan(left.baselinePt)
    expect(fragment(result, 'After float.').baselinePt).toBeGreaterThan(left.baselinePt)
  })

  it('draws .docx floating table cell formatting and content in document flow', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: floatingTable([
          tableCell(textParagraph('Shaded float'), '<w:shd w:val="clear" w:fill="FFFF00"/>'),
          tableCell(textParagraph('Plain float')),
        ]),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(fragment(result, 'Shaded float')).toBeDefined()
    expect(fragment(result, 'Plain float')).toBeDefined()
    const rects = result.pages[0].shapes.filter(
      (shape): shape is RectShape => shape.kind === 'rect' && shape.color === '#ffff00',
    )
    expect(rects).toHaveLength(1)
  })

  it('keeps .docx surrounding text order unchanged around floating tables', async () => {
    const result = await layoutDocument(
      buildDocx({
        body:
          textParagraph('First paragraph.') +
          floatingTable([
            tableCell(textParagraph('Float cell')),
            tableCell(textParagraph('Other cell')),
          ]) +
          textParagraph('Last paragraph.'),
      }),
      fonts,
    )
    const baselines = [
      fragment(result, 'First paragraph.').baselinePt,
      fragment(result, 'Float cell').baselinePt,
      fragment(result, 'Last paragraph.').baselinePt,
    ]
    expect(baselines[0]).toBeLessThan(baselines[1])
    expect(baselines[1]).toBeLessThan(baselines[2])
  })

  it('draws supported .docx floating tables without a skipped-content notice', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: floatingTable([tableCell(textParagraph('Supported float'))]),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(fragment(result, 'Supported float')).toBeDefined()
  })
})

describe('docx header and footer table fallback layout', () => {
  const headerTable = tableXml(
    [
      tableRow([tableCell(textParagraph('Header one')), tableCell(textParagraph('Header two'))]),
      tableRow([tableCell(textParagraph('Header three')), tableCell(textParagraph('Header four'))]),
    ],
    { grid: [2000, 2000] },
  )
  const footerTable = tableXml(
    [tableRow([tableCell(textParagraph('Footer one')), tableCell(textParagraph('Footer two'))])],
    { grid: [2000, 2000] },
  )

  it('draws .docx header and footer table cell text in story order', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: textParagraph('Body text.'),
        headerXml: headerFooterXml('header', headerTable),
        footerXml: headerFooterXml('footer', footerTable),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(pageLines(result.pages[0]).map((line) => line.text)).toEqual([
      'Header one',
      'Header two',
      'Header three',
      'Header four',
      'Body text.',
      'Footer one',
      'Footer two',
    ])
  })

  it('draws .docx header and footer table content beside other story paragraphs', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: textParagraph('Body middle.'),
        headerXml: headerFooterXml(
          'header',
          textParagraph('Header before') + headerTable + textParagraph('Header after'),
        ),
        footerXml: headerFooterXml(
          'footer',
          textParagraph('Footer before') + footerTable + textParagraph('Footer after'),
        ),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(pageLines(result.pages[0]).map((line) => line.text)).toEqual([
      'Header before',
      'Header one',
      'Header two',
      'Header three',
      'Header four',
      'Header after',
      'Body middle.',
      'Footer before',
      'Footer one',
      'Footer two',
      'Footer after',
    ])
  })

  it('draws supported .docx header and footer tables without a skipped-content notice', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: textParagraph('Body notice.'),
        headerXml: headerFooterXml('header', headerTable),
        footerXml: headerFooterXml('footer', footerTable),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.pages[0].fragments.map((fragment) => fragment.text)).toContain('Header one')
    expect(result.pages[0].fragments.map((fragment) => fragment.text)).toContain('Footer two')
  })
})

describe('docx small caps layout against the reference', () => {
  const lines = () => pageLines(smallCaps.pages[0])
  const line = (text: string) => lines().find((candidate) => candidate.text === text)!
  const fragment = (lineText: string, text: string) =>
    line(lineText).fragments.find((candidate) => candidate.text.trim() === text)!
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const bodyLine = 'Body: MIXED CASE WORDS plain.'
  const formatLine = 'Format: BOLD SMALL and ITALIC RED HIGHLIGHT.'

  it('draws .docx small caps in body runs', () => {
    expect(smallCaps.pages).toHaveLength(1)
    expect(smallCaps.notices).toEqual([])
    expect(fragment(bodyLine, 'IXED')).toMatchObject({
      fontSizePt: 8.8,
      smallCaps: true,
    })
    expect(fragment(bodyLine, 'M')).toMatchObject({
      fontSizePt: 11,
      smallCaps: true,
    })
    expect(fragment(bodyLine, 'ORDS')).toMatchObject({
      fontSizePt: 8.8,
      smallCaps: true,
    })
    expectNear(fragment(bodyLine, 'IXED').xPt, 109.45)
    expectNear(fragment(bodyLine, 'ORDS').xPt, 159.9)
    expect(fragment(bodyLine, 'Body:').smallCaps).toBeUndefined()
  })

  it('draws .docx small caps in table cells and headers or footers', () => {
    expect(fragment('Cell: CELL CAPS.', 'ELL')).toMatchObject({
      fontSizePt: 8.8,
      smallCaps: true,
    })
    expect(fragment('Header: SMALL CAPS HEAD.', 'MALL')).toMatchObject({
      fontSizePt: 8.8,
      smallCaps: true,
    })
    expect(fragment('Footer: FOOTER CAPS.', 'OOTER')).toMatchObject({
      fontSizePt: 8.8,
      smallCaps: true,
    })
    expectNear(fragment('Cell: CELL CAPS.', 'ELL').xPt, 104.9)
    expectNear(fragment('Header: SMALL CAPS HEAD.', 'MALL').xPt, 115.25)
    expectNear(fragment('Footer: FOOTER CAPS.', 'OOTER').xPt, 112.2)
  })

  it('preserves .docx run formatting with small caps', () => {
    expect(fragment(formatLine, 'OLD')).toMatchObject({
      bold: true,
      fontSizePt: 8.8,
      smallCaps: true,
    })
    expect(fragment(formatLine, 'TALIC')).toMatchObject({
      italic: true,
      color: '#c00000',
      fontSizePt: 8.8,
      smallCaps: true,
    })
    expect(fragment(formatLine, 'IGHLIGHT')).toMatchObject({
      highlight: '#ffff00',
      fontSizePt: 8.8,
      smallCaps: true,
    })
    expectNear(fragment(formatLine, 'OLD').xPt, 116.1)
    expectNear(fragment(formatLine, 'TALIC').xPt, 183.95)
  })

  it('keeps .docx layout and wrapping unchanged around small-caps runs', () => {
    expect(comparePages(smallCaps.pages, smallCapsRef)).toEqual([])
    expect(lines().map((candidate) => candidate.text)).toEqual(
      smallCapsRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
    for (const referenceLine of smallCapsRef.pages[0].lines) {
      expectNear(line(referenceLine.text).baselinePt, referenceLine.baselinePt)
      expectNear(line(referenceLine.text).xPt, referenceLine.xPt)
    }
    expect(line('Body: MIXED CASE WORDS plain.').baselinePt).toBeCloseTo(105.2, 1)
  })
})

describe('docx text position layout against the reference', () => {
  const lines = () => pageLines(textPosition.pages[0])
  const line = (text: string) => lines().find((candidate) => candidate.text === text)!
  const fragment = (lineText: string, text: string) =>
    line(lineText).fragments.find((candidate) => candidate.text.trim() === text)!
  const expectNear = (value: number | undefined, expected: number, tolerance = 0.25) => {
    expect(Math.abs((value ?? 0) - expected)).toBeLessThanOrEqual(tolerance)
  }
  const offsetsLine = 'Offsets: Raise3 plain Raise6 Lower3.'
  const formatLine = 'Format: Bold raise and Italic low Highlight raise.'

  it('draws .docx raised text runs at their stored offset', () => {
    expect(textPosition.pages).toHaveLength(1)
    expect(textPosition.notices).toEqual([])
    expect(fragment(offsetsLine, 'Raise3').fontSizePt).toBe(11)
    expect(fragment(offsetsLine, 'Raise3').verticalAlign).toBeUndefined()
    expectNear(fragment(offsetsLine, 'Raise3').baselineShiftPt, -3.65)
    expect(fragment(offsetsLine, 'Raise3').verticalOffsetPt).toBe(
      fragment(offsetsLine, 'Raise3').baselineShiftPt,
    )
    expectNear(fragment(offsetsLine, 'Raise6').baselineShiftPt, -7.45, 0.2)
    expectNear(line(offsetsLine).baselinePt, 112.55)
    expectNear(fragment(offsetsLine, 'Raise3').xPt, 108.95, 0.5)
  })

  it('draws .docx lowered text runs at their stored offset', () => {
    expect(fragment(offsetsLine, 'Lower3').fontSizePt).toBe(11)
    expect(fragment(offsetsLine, 'Lower3').verticalAlign).toBeUndefined()
    expectNear(fragment(offsetsLine, 'Lower3').baselineShiftPt, 3.65)
    expect(fragment(offsetsLine, 'Lower3').verticalOffsetPt).toBeGreaterThan(0)
    expectNear(fragment(formatLine, 'Italic low').baselineShiftPt, 2.4)
    expect(fragment(formatLine, 'Italic low')).toMatchObject({
      fontSizePt: 11,
      italic: true,
      color: '#0000ff',
    })
    expectNear(line(formatLine).baselinePt, 144.35)
  })

  it('applies .docx text position in table cells and headers or footers', () => {
    expect(fragment('Cell: Cell raise.', 'Cell raise').fontSizePt).toBe(11)
    expect(fragment('Cell: Cell raise.', 'Cell raise').verticalAlign).toBeUndefined()
    expectNear(fragment('Cell: Cell raise.', 'Cell raise').baselineShiftPt, -3.65)
    expectNear(fragment('Header: Raised head.', 'Raised head').baselineShiftPt, -3.65)
    expectNear(fragment('Footer: Lower foot.', 'Lower foot').baselineShiftPt, 3.65)
    expectNear(fragment('Cell: Cell raise.', 'Cell raise').xPt, 99.05, 0.5)
  })

  it('matches .docx line boxes and wrapping around positioned runs', () => {
    expect(comparePages(textPosition.pages, textPositionRef)).toEqual([])
    expect(lines().map((candidate) => candidate.text)).toEqual(
      textPositionRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
    expectNear(line('Before positioned text.').baselinePt, 82.7, 0.5)
    expectNear(line('After positioned text.').baselinePt, 196.9, 0.5)
    expect(fragment(formatLine, 'Bold raise')).toMatchObject({
      bold: true,
      fontSizePt: 11,
    })
    expect(fragment(formatLine, 'Highlight raise')).toMatchObject({
      highlight: '#ffff00',
      fontSizePt: 11,
    })
  })
})

describe('docx cell and story tracked moves layout against the reference', () => {
  const lines = () => pageLines(trackedMovesStories.pages[0])
  const line = (text: string) => lines().find((candidate) => candidate.text === text)!
  const fragment = (lineText: string, text: string) =>
    line(lineText).fragments.find((candidate) => candidate.text === text)!
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const cellLine = 'Cell: Cell from / Cell to.'
  const headerLine = 'Header: Header from / Header to.'
  const footerLine = 'Footer: Footer from / Footer to.'

  it('draws .docx moved-from text with green double strike-through in table cells', () => {
    expect(trackedMovesStories.pages).toHaveLength(1)
    expect(trackedMovesStories.notices).toEqual([])
    expect(fragment(cellLine, 'Cell from')).toMatchObject({
      color: '#008000',
      strike: true,
      strikeStyle: 'double',
      underline: false,
    })
    expect(fragment(cellLine, 'Cell to')).toMatchObject({
      color: '#008000',
      underline: true,
      underlineStyle: 'double',
      strike: false,
    })
    expectNear(fragment(cellLine, 'Cell from').xPt, 99.05)
    expectNear(fragment(cellLine, 'Cell to').xPt, 148.9)
    expectNear(line(cellLine).xPt, 77.25)
  })

  it('draws .docx moved-to text with green double underline in headers and footers', () => {
    expect(fragment(headerLine, 'Header from')).toMatchObject({
      color: '#008000',
      strike: true,
      strikeStyle: 'double',
      underline: false,
    })
    expect(fragment(headerLine, 'Header to')).toMatchObject({
      color: '#008000',
      underline: true,
      underlineStyle: 'double',
      strike: false,
    })
    expect(fragment(footerLine, 'Footer from')).toMatchObject({
      color: '#008000',
      strike: true,
      strikeStyle: 'double',
      underline: false,
    })
    expect(fragment(footerLine, 'Footer to')).toMatchObject({
      color: '#008000',
      underline: true,
      underlineStyle: 'double',
      strike: false,
    })
    expectNear(fragment(headerLine, 'Header from').xPt, 110.2)
    expectNear(fragment(headerLine, 'Header to').xPt, 176.3)
    expectNear(fragment(footerLine, 'Footer from').xPt, 107.15)
    expectNear(fragment(footerLine, 'Footer to').xPt, 170.25)
    expectNear(line(headerLine).baselinePt, 46.1)
    expectNear(line(footerLine).baselinePt, 744.85)
  })

  it('uses green move markup for different authors in cells and stories', () => {
    const moveFragments = [
      fragment(cellLine, 'Cell from'),
      fragment(cellLine, 'Cell to'),
      fragment(headerLine, 'Header from'),
      fragment(headerLine, 'Header to'),
      fragment(footerLine, 'Footer from'),
      fragment(footerLine, 'Footer to'),
    ]
    expect(new Set(moveFragments.map((entry) => entry.color))).toEqual(new Set(['#008000']))
    expect(moveFragments.map((entry) => entry.color)).not.toContain('#c69200')
    expect(moveFragments.map((entry) => entry.color)).not.toContain('#0646a2')
  })

  it('keeps .docx layout and wrapping unchanged around cell and story moves', () => {
    expect(trackedMovesStories.pages).toHaveLength(1)
    expect(trackedMovesStories.notices).toEqual([])
    expect(comparePages(trackedMovesStories.pages, trackedMovesStoriesRef)).toEqual([])
    expect(lines().map((candidate) => candidate.text)).toEqual(
      trackedMovesStoriesRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
    expect(line('Before story tracked moves.').baselinePt).toBeCloseTo(82.7, 1)
    expect(line('After story tracked moves.').baselinePt).toBeCloseTo(128.65, 1)
  })
})

describe('docx underline colours layout against the reference', () => {
  const lines = () => pageLines(underlineColors.pages[0])
  const line = (text: string) => lines().find((candidate) => candidate.text === text)!
  const fragment = (text: string) =>
    lines()
      .flatMap((candidate) => candidate.fragments)
      .find((candidate) => candidate.text.trim() === text)!

  it('draws .docx coloured underlines in body runs', () => {
    expect(underlineColors.pages).toHaveLength(1)
    expect(underlineColors.notices).toEqual([])
    expect(fragment('Red underline')).toMatchObject({
      underline: true,
      underlineColor: '#ff0000',
    })
    expect(fragment('Green underline')).toMatchObject({
      underline: true,
      underlineColor: '#00b050',
    })
    expect(fragment('Double blue')).toMatchObject({
      underline: true,
      underlineStyle: 'double',
      underlineColor: '#0000ff',
    })
    const sizes = line('Sizes: Red underline plain Green underline Double blue.')
    expect(sizes.baselinePt).toBeCloseTo(105.2, 1)
    expect(fragment('Red underline').xPt).toBeGreaterThanOrEqual(sizes.xPt)
    expect(fragment('Red underline').xPt).toBeGreaterThan(fragment('Sizes:').xPt)
  })

  it('draws .docx coloured underlines in table cells and headers or footers', () => {
    expect(fragment('Cyan cell')).toMatchObject({
      underline: true,
      underlineColor: '#00b0f0',
    })
    expect(fragment('Magenta head')).toMatchObject({
      underline: true,
      underlineColor: '#ff00ff',
    })
    expect(fragment('Orange foot')).toMatchObject({
      underline: true,
      underlineColor: '#ed7d31',
    })
    expect(fragment('Cyan cell').xPt).toBeGreaterThan(77)
    expect(line('Header: Magenta head.').baselinePt).toBeCloseTo(46.1, 1)
    expect(Math.abs(line('Footer: Orange foot.').baselinePt - 744.85)).toBeLessThanOrEqual(0.1)
  })

  it('preserves .docx underline styles and run formatting with stored colours', () => {
    expect(fragment('Dotted teal')).toMatchObject({
      underline: true,
      underlineStyle: 'dotted',
      underlineColor: '#008080',
    })
    expect(fragment('Dashed orange')).toMatchObject({
      underline: true,
      underlineStyle: 'dashed',
      underlineColor: '#ed7d31',
    })
    expect(fragment('Wavy purple')).toMatchObject({
      underline: true,
      underlineStyle: 'wavy',
      underlineColor: '#7030a0',
    })
    expect(fragment('Bold red')).toMatchObject({
      bold: true,
      underline: true,
      underlineColor: '#ff0000',
    })
    expect(fragment('Italic blue')).toMatchObject({
      italic: true,
      color: '#0000ff',
      underline: true,
      underlineColor: '#00b050',
    })
    expect(fragment('Highlight yellow')).toMatchObject({
      highlight: '#ffff00',
      underline: true,
      underlineColor: '#ff0000',
    })
  })

  it('keeps .docx layout and wrapping unchanged around coloured underlines', () => {
    expect(comparePages(underlineColors.pages, underlineColorsRef)).toEqual([])
    expect(lines().map((candidate) => candidate.text)).toEqual(
      underlineColorsRef.pages[0].lines.map((referenceLine) => referenceLine.text),
    )
    for (const referenceLine of underlineColorsRef.pages[0].lines) {
      const ourLine = line(referenceLine.text)
      expect(Math.abs(ourLine.xPt - referenceLine.xPt)).toBeLessThanOrEqual(0.5)
      expect(Math.abs(ourLine.baselinePt - referenceLine.baselinePt)).toBeLessThanOrEqual(0.5)
    }
    expect(fragment('Sizes:').color).toBeUndefined()
    expect(fragment('Sizes:').underline).toBe(false)
    expect(fragment('Sizes:').underlineColor).toBeUndefined()
  })
})

describe('docx distinct underline and strike-through colour layout', () => {
  const markedRun = (text: string, colors: boolean) =>
    textRun(
      text,
      `${
        colors
          ? '<w:color w:val="FF0000"/><w:u w:val="single" w:color="0000FF"/>'
          : '<w:u w:val="single"/>'
      }<w:strike/>`,
    )
  const findFragment = (result: LayoutResult, text: string) =>
    pageLines(result.pages[0])
      .flatMap((line) => line.fragments)
      .find((fragment) => fragment.text.trim() === text)!

  it('draws .docx underline and strike-through with distinct colours on one run', async () => {
    const bytes = buildDocx({
      body: `<w:p>${textRun('Before ')}${markedRun('Marked pair', true)}${textRun(' after.')}</w:p>`,
    })
    const result = await layoutDocument(bytes, fonts)
    expect(result.notices).toEqual([])
    expect(findFragment(result, 'Marked pair')).toMatchObject({
      color: '#ff0000',
      strike: true,
      underline: true,
      underlineColor: '#0000ff',
    })
  })

  it('draws .docx distinct underline and strike-through colours in table cells and stories', async () => {
    const bytes = buildDocx({
      body:
        textParagraph('Before story colours.') +
        tableXml([tableRow([tableCell(`<w:p>${markedRun('Cell pair', true)}</w:p>`)])], {
          grid: [6000],
        }),
      headerXml: headerFooterXml('header', `<w:p>${markedRun('Header pair', true)}</w:p>`),
      footerXml: headerFooterXml('footer', `<w:p>${markedRun('Footer pair', true)}</w:p>`),
    })
    const result = await layoutDocument(bytes, fonts)
    expect(result.notices).toEqual([])
    for (const text of ['Cell pair', 'Header pair', 'Footer pair']) {
      expect(findFragment(result, text)).toMatchObject({
        color: '#ff0000',
        strike: true,
        underline: true,
        underlineColor: '#0000ff',
      })
    }
  })

  it('keeps .docx layout unchanged around distinct underline and strike-through colours', async () => {
    const body = (colors: boolean) =>
      `<w:p>${textRun('Before ')}${markedRun('Marked pair', colors)}${textRun(' after.')}</w:p>`
    const plain = await layoutDocument(buildDocx({ body: body(false) }), fonts)
    const colored = await layoutDocument(buildDocx({ body: body(true) }), fonts)
    expect(colored.notices).toEqual([])
    const plainLines = pageLines(plain.pages[0])
    const coloredLines = pageLines(colored.pages[0])
    expect(coloredLines.map((line) => line.text)).toEqual(plainLines.map((line) => line.text))
    for (const [index, line] of coloredLines.entries()) {
      expect(line.baselinePt).toBeCloseTo(plainLines[index].baselinePt, 5)
      expect(line.xPt).toBeCloseTo(plainLines[index].xPt, 5)
      expect(
        line.fragments.map((fragment) => ({
          text: fragment.text,
          xPt: fragment.xPt,
          widthPt: fragment.widthPt,
        })),
      ).toEqual(
        plainLines[index].fragments.map((fragment) => ({
          text: fragment.text,
          xPt: fragment.xPt,
          widthPt: fragment.widthPt,
        })),
      )
    }
  })
})

describe('docx theme and tint underline colour layout', () => {
  const themeXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements>' +
    '<a:clrScheme name="Test">' +
    '<a:dk1><a:srgbClr val="112233"/></a:dk1>' +
    '<a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>' +
    '<a:dk2><a:srgbClr val="44546A"/></a:dk2>' +
    '<a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>' +
    '<a:accent1><a:srgbClr val="4F81BD"/></a:accent1>' +
    '</a:clrScheme>' +
    '<a:fontScheme name="Fonts"><a:majorFont><a:latin typeface="Carlito"/></a:majorFont>' +
    '<a:minorFont><a:latin typeface="Calibri"/></a:minorFont></a:fontScheme>' +
    '</a:themeElements></a:theme>'
  const underlinedRun = (text: string, underlineAttrs: string) =>
    textRun(text, `<w:u w:val="single" ${underlineAttrs}/>`)
  const findFragment = (result: LayoutResult, text: string) =>
    pageLines(result.pages[0])
      .flatMap((line) => line.fragments)
      .find((fragment) => fragment.text.trim() === text)!

  it('draws .docx theme underline colours from the document theme', async () => {
    const bytes = buildDocx({
      themeXml,
      body: `<w:p>${underlinedRun('Theme underline', 'w:themeColor="accent1"')}</w:p>`,
    })
    const result = await layoutDocument(bytes, fonts)
    expect(findFragment(result, 'Theme underline')).toMatchObject({
      underline: true,
      underlineColor: '#4f81bd',
    })
  })

  it('draws .docx theme tint and shade underline colours from the document theme', async () => {
    const bytes = buildDocx({
      themeXml,
      body:
        `<w:p>${underlinedRun('Tint underline', 'w:themeColor="accent1" w:themeTint="80"')}</w:p>` +
        `<w:p>${underlinedRun('Shade underline', 'w:themeColor="accent1" w:themeShade="80"')}</w:p>`,
    })
    const result = await layoutDocument(bytes, fonts)
    expect(findFragment(result, 'Tint underline').underlineColor).toBe('#a7c0de')
    expect(findFragment(result, 'Shade underline').underlineColor).toBe('#28415f')
  })

  it('draws .docx theme underline colours in table cells and stories', async () => {
    const bytes = buildDocx({
      themeXml,
      body:
        textParagraph('Before theme underlines.') +
        tableXml(
          [
            tableRow([
              tableCell(
                `<w:p>${underlinedRun('Cell theme', 'w:themeColor="accent1" w:themeTint="80"')}</w:p>`,
              ),
            ]),
          ],
          { grid: [6000] },
        ),
      headerXml: headerFooterXml(
        'header',
        `<w:p>${underlinedRun('Header theme', 'w:themeColor="accent1" w:themeShade="80"')}</w:p>`,
      ),
      footerXml: headerFooterXml(
        'footer',
        `<w:p>${underlinedRun('Footer theme', 'w:themeColor="text1"')}</w:p>`,
      ),
    })
    const result = await layoutDocument(bytes, fonts)
    expect(findFragment(result, 'Cell theme').underlineColor).toBe('#a7c0de')
    expect(findFragment(result, 'Header theme').underlineColor).toBe('#28415f')
    expect(findFragment(result, 'Footer theme').underlineColor).toBe('#112233')
  })

  it('falls back to a stored hex underline colour when the theme colour cannot be resolved', async () => {
    const withTheme = buildDocx({
      themeXml,
      body: `<w:p>${textRun(
        'Fallback theme',
        '<w:u w:val="single" w:themeColor="accent99" w:color="FF0000"/>',
      )}</w:p>`,
    })
    const themed = await layoutDocument(withTheme, fonts)
    expect(findFragment(themed, 'Fallback theme').underlineColor).toBe('#ff0000')
    const withoutTheme = buildDocx({
      body: `<w:p>${textRun(
        'Fallback missing theme',
        '<w:u w:val="single" w:themeColor="accent1" w:color="00FF00"/>',
      )}</w:p>`,
    })
    const unthemed = await layoutDocument(withoutTheme, fonts)
    expect(findFragment(unthemed, 'Fallback missing theme').underlineColor).toBe('#00ff00')
  })

  it('draws supported .docx theme and tint underline colours without a skipped-content notice', async () => {
    const bytes = buildDocx({
      themeXml,
      body:
        `<w:p>${underlinedRun('Plain theme', 'w:themeColor="accent1"')}</w:p>` +
        `<w:p>${underlinedRun('Tinted theme', 'w:themeColor="accent1" w:themeTint="80"')}</w:p>`,
    })
    const result = await layoutDocument(bytes, fonts)
    expect(result.notices).toEqual([])
    expect(findFragment(result, 'Plain theme').underlineColor).toBe('#4f81bd')
    expect(findFragment(result, 'Tinted theme').underlineColor).toBe('#a7c0de')
  })

  it('keeps .docx layout unchanged around theme and tint underline colours', async () => {
    const body = (themed: boolean) =>
      `<w:p>${textRun('Before ')}${underlinedRun(
        'Theme marked',
        themed ? 'w:themeColor="accent1" w:themeTint="80"' : '',
      )}${textRun(' after.')}</w:p>`
    const plain = await layoutDocument(buildDocx({ themeXml, body: body(false) }), fonts)
    const themed = await layoutDocument(buildDocx({ themeXml, body: body(true) }), fonts)
    expect(themed.notices).toEqual([])
    const plainLines = pageLines(plain.pages[0])
    const themedLines = pageLines(themed.pages[0])
    expect(themedLines.map((line) => line.text)).toEqual(plainLines.map((line) => line.text))
    for (const [index, line] of themedLines.entries()) {
      expect(line.baselinePt).toBeCloseTo(plainLines[index].baselinePt, 5)
      expect(line.xPt).toBeCloseTo(plainLines[index].xPt, 5)
      expect(
        line.fragments.map((fragment) => ({
          text: fragment.text,
          xPt: fragment.xPt,
          widthPt: fragment.widthPt,
        })),
      ).toEqual(
        plainLines[index].fragments.map((fragment) => ({
          text: fragment.text,
          xPt: fragment.xPt,
          widthPt: fragment.widthPt,
        })),
      )
    }
  })
})

describe('docx tight and through wrapped picture layout against the reference', () => {
  const right = (line: { fragments: Array<{ xPt: number; widthPt: number }> }) =>
    Math.max(...line.fragments.map((fragment) => fragment.xPt + fragment.widthPt))

  it('wraps .docx tight-wrapped pictures beside their stored bounds', () => {
    expect(tightThroughWrap.pages).toHaveLength(3)
    expect(tightThroughWrap.notices).toEqual([])
    const image = tightThroughWrap.pages[0].images[0]
    expect(image).toMatchObject({ alt: 'Right tight picture' })
    expect(Math.abs(image.xPt - 343.3)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(image.topPt - 149.95)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(image.widthPt - 180)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(image.heightPt - 54)).toBeLessThanOrEqual(0.5)
    const lines = pageLines(tightThroughWrap.pages[0])
    const narrow = lines.find((line) => line.text.startsWith('Right62'))!
    const full = lines.find((line) => line.text.startsWith('Right1 '))!
    expect(narrow.text).toBe('Right62 Right63 Right64 Right65 Right66 Right67 Right68')
    expect(narrow.baselinePt).toBeCloseTo(155.2, 1)
    expect(narrow.xPt).toBeCloseTo(72, 1)
    expect(right(narrow)).toBeLessThanOrEqual(330.8)
    expect(right(full)).toBeGreaterThan(right(narrow) + 100)
  })

  it('wraps .docx through-wrapped pictures beside their stored bounds', () => {
    const image = tightThroughWrap.pages[1].images[0]
    expect(image).toMatchObject({ alt: 'Left through picture' })
    expect(Math.abs(image.xPt - 72)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(image.topPt - 149.95)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(image.widthPt - 180)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(image.heightPt - 54)).toBeLessThanOrEqual(0.5)
    const lines = pageLines(tightThroughWrap.pages[1])
    const narrow = lines.find((line) => line.text.startsWith('Left73'))!
    expect(narrow.text).toBe('Left73 Left74 Left75 Left76 Left77 Left78 Left79 Left80')
    expect(narrow.baselinePt).toBeCloseTo(155.2, 1)
    expect(Math.abs(narrow.xPt - 264.55)).toBeLessThanOrEqual(0.5)
  })

  it('keeps .docx layout unchanged around tight and through wrapped pictures', () => {
    expect(tightThroughWrap.notices).toEqual([])
    expect(comparePages(tightThroughWrap.pages, tightThroughWrapRef)).toEqual([])
    expect(compareImages(tightThroughWrap.pages, tightThroughWrapRef)).toEqual([])
    expect(tightThroughWrap.pages.map((page) => pageLines(page).map((line) => line.text))).toEqual(
      tightThroughWrapRef.pages.map((page) => page.lines.map((line) => line.text)),
    )
    expect(tightThroughWrap.pages[2].images).toEqual([])
    expect(
      pageLines(tightThroughWrap.pages[2]).every((line) => Math.abs(line.xPt - 72) < 0.5),
    ).toBe(true)
  })
})

describe('inline image layout against the reference', () => {
  it('matches the images fixture text, image rectangles and positions', () => {
    expect(comparePages(images.pages, imagesRef)).toEqual([])
    expect(compareImages(images.pages, imagesRef)).toEqual([])
  })

  it('draws an inline image in its paragraph', () => {
    expect(images.notices).toEqual([])
    const page = images.pages[0]
    expect(page.images).toHaveLength(2)
    const first = page.images[0]
    expect(first.assetId).toBe('image-1')
    expect(first.alt).toBe('Red rectangle')
    expect(Math.abs(first.xPt - 72)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(first.topPt - 94.5)).toBeLessThanOrEqual(0.5)
    expect(images.assets.map((asset) => asset.id)).toContain(first.assetId)
  })

  it('uses the stored width and height of an inline image', () => {
    const page = images.pages[0]
    const [large, small] = page.images
    expect(large.widthPt).toBeCloseTo(108, 1)
    expect(large.heightPt).toBeCloseTo(54, 1)
    expect(small.widthPt).toBeCloseTo(36, 1)
    expect(small.heightPt).toBeCloseTo(18, 1)
    expect(small.alt).toBe('Blue rectangle')
    expect(imagesRef.pages[0].images?.map((image) => image.widthPt)).toEqual([108, 36])
  })

  it('places text around an inline image', () => {
    const page = images.pages[0]
    const line = pageLines(page).find((item) => item.text === 'Left right of the picture.')!
    expect(line).toBeDefined()
    const before = line.fragments.find((fragment) => fragment.text.trim() === 'Left')!
    const after = line.fragments.find(
      (fragment) => fragment.text.trim() === 'right of the picture.',
    )!
    const image = page.images[1]
    expect(before.xPt + before.widthPt).toBeLessThanOrEqual(image.xPt + 0.5)
    expect(Math.abs(after.xPt - (image.xPt + image.widthPt))).toBeLessThanOrEqual(0.5)
    expect(line.baselinePt).toBeGreaterThanOrEqual(image.topPt + image.heightPt - 0.5)
  })

  it('wraps an inline image that does not fit onto the next line', async () => {
    const bytes = buildDocx({
      body: `<w:p>${textRun('W'.repeat(200))}${inlinePictureXml('rId5', { cx: 914400, cy: 457200 })}</w:p>`,
      images: [{ id: 'rId5', bytes: pngStub() }],
    })
    const result = await layoutDocument(bytes, fonts)
    expect(result.notices).toEqual([])
    const page = result.pages[0]
    expect(page.images).toHaveLength(1)
    const image = page.images[0]
    const firstLine = pageLines(page)[0]
    expect(image.xPt).toBeCloseTo(72, 1)
    expect(image.topPt).toBeGreaterThan(72)
    expect(image.topPt).toBeGreaterThan(firstLine.baselinePt)
  })

  it('moves an inline image to the next page with its line', async () => {
    const imageParagraph = `<w:p><w:pPr><w:spacing w:after="0"/></w:pPr>${inlinePictureXml('rId5', { cx: 914400, cy: 457200 })}</w:p>`
    const bytes = buildDocx({
      body: textParagraph('Before') + imageParagraph + textParagraph('After image'),
      images: [{ id: 'rId5', bytes: pngStub() }],
      heightTwips: 3980,
    })
    const result = await layoutDocument(bytes, fonts)
    expect(result.pages).toHaveLength(2)
    expect(result.pages[0].images).toEqual([])
    expect(result.pages[1].images).toHaveLength(1)
    const image = result.pages[1].images[0]
    expect(image.topPt).toBeCloseTo(72, 1)
    const after = pageLines(result.pages[1]).find((line) => line.text === 'After image')!
    expect(after).toBeDefined()
    expect(image.topPt + image.heightPt).toBeLessThanOrEqual(after.baselinePt)
  })
})

describe('header and footer variant layout against the reference', () => {
  const twoPageBody = (first: string, second: string) =>
    textParagraph(first) + textParagraph(second, '<w:pageBreakBefore/>')
  const headerPart = (text: string) => headerFooterXml('header', textParagraph(text))

  it('matches the header-variants fixture text and positions', () => {
    expect(comparePages(headerVariants.pages, headerVariantsRef)).toEqual([])
  })

  it('draws the first-page header and footer on the first page', () => {
    const page = headerVariants.pages[0]
    const lines = pageLines(page)
    expect(lines[0].text).toBe('First page header')
    expect(lines.at(-1)!.text).toBe('First footer - Page 1 of 4')
    expect(Math.abs(lines[0].xPt - headerVariantsRef.pages[0].lines[0].xPt)).toBeLessThanOrEqual(
      0.5,
    )
  })

  it('draws even-page headers and footers on even pages', () => {
    for (const pageNumber of [2, 4]) {
      const lines = pageLines(headerVariants.pages[pageNumber - 1])
      const header = lines[0]
      expect(header.text).toBe('Even page header')
      expect(Math.abs(header.xPt - 443.85)).toBeLessThanOrEqual(0.5)
      expect(header.fragments[0].italic).toBe(true)
      expect(lines.at(-1)!.text).toBe(`Even footer - Page ${pageNumber} of 4`)
      expect(Math.abs(lines.at(-1)!.xPt - 413.8)).toBeLessThanOrEqual(0.5)
    }
  })

  it('keeps the default header and footer on the remaining pages', () => {
    const lines = pageLines(headerVariants.pages[2])
    expect(lines[0].text).toBe('Default header')
    expect(lines[0].fragments[0].bold).toBe(true)
    expect(Math.abs(lines[0].xPt - 263.5)).toBeLessThanOrEqual(0.5)
    expect(lines.at(-1)!.text).toBe('Default footer - Page 3 of 4')
  })

  it('keeps the default header on the first page when different first page is off', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: twoPageBody('One', 'Two'),
        headerVariants: [
          { type: 'default', xml: headerPart('Default header') },
          { type: 'first', xml: headerPart('First header') },
        ],
      }),
      fonts,
    )
    expect(pageLines(result.pages[0])[0].text).toBe('Default header')
    expect(pageLines(result.pages[1])[0].text).toBe('Default header')
  })

  it('ignores even-page headers and footers when even and odd headers are off', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: twoPageBody('One', 'Two'),
        headerVariants: [
          { type: 'default', xml: headerPart('Default header') },
          { type: 'even', xml: headerPart('Even header') },
        ],
      }),
      fonts,
    )
    expect(pageLines(result.pages[0])[0].text).toBe('Default header')
    expect(pageLines(result.pages[1])[0].text).toBe('Default header')
  })

  it('resolves page fields in the first-page and even-page variants', () => {
    const lines = headerVariants.pages.map((page) => pageLines(page).map((line) => line.text))
    expect(lines[0]).toContain('First footer - Page 1 of 4')
    expect(lines[1]).toContain('Even footer - Page 2 of 4')
    expect(lines[3]).toContain('Even footer - Page 4 of 4')
  })

  it('leaves the page without a header or footer when its enabled variant is absent', async () => {
    const firstPage = await layoutDocument(
      buildDocx({
        body: twoPageBody('One', 'Two'),
        headerVariants: [{ type: 'default', xml: headerPart('Default header') }],
        differentFirstPage: true,
      }),
      fonts,
    )
    expect(pageLines(firstPage.pages[0]).map((line) => line.text)).toEqual(['One'])
    expect(pageLines(firstPage.pages[1])[0].text).toBe('Default header')

    const evenPages = await layoutDocument(
      buildDocx({
        body: twoPageBody('One', 'Two'),
        headerVariants: [{ type: 'default', xml: headerPart('Default header') }],
        evenAndOddHeaders: true,
      }),
      fonts,
    )
    expect(pageLines(evenPages.pages[0])[0].text).toBe('Default header')
    expect(pageLines(evenPages.pages[1]).map((line) => line.text)).toEqual(['Two'])
  })
})

describe('multiple section layout against the reference', () => {
  const bodyLines = (pageIndex: number) =>
    pageLines(sections.pages[pageIndex]).filter((line) => line.text.includes('Section'))

  it('matches the sections fixture page sizes, text and positions', () => {
    expect(comparePages(sections.pages, sectionsRef)).toEqual([])
  })

  it('starts the next section on a new page', () => {
    expect(sections.pages).toHaveLength(5)
    expect(pageLines(sections.pages[0]).some((line) => line.text === 'Section one page one.')).toBe(
      true,
    )
    expect(pageLines(sections.pages[1]).some((line) => line.text === 'Section one page two.')).toBe(
      true,
    )
    const page3 = pageLines(sections.pages[2])
    expect(page3.some((line) => line.text === 'Section two page one.')).toBe(true)
    expect(page3.find((line) => line.text === 'Section two page one.')!.baselinePt).toBeCloseTo(
      69.15,
      1,
    )
    expect(
      pageLines(sections.pages[4]).some((line) => line.text === 'Section three page one.'),
    ).toBe(true)
  })

  it('draws each section at its own page size', () => {
    for (const index of [0, 1, 4]) {
      expect(sections.pages[index].widthPt).toBeCloseTo(595.3, 0)
      expect(sections.pages[index].heightPt).toBeCloseTo(841.89, 0)
    }
    for (const index of [2, 3]) {
      expect(sections.pages[index].widthPt).toBeCloseTo(841.89, 0)
      expect(sections.pages[index].heightPt).toBeCloseTo(595.3, 0)
    }
  })

  it('places section text at its own margins', () => {
    expect(bodyLines(0).find((line) => line.text === 'Section one page one.')!.xPt).toBeCloseTo(
      72,
      0,
    )
    expect(bodyLines(2).find((line) => line.text === 'Section two page one.')!.xPt).toBeCloseTo(
      90,
      0,
    )
    expect(bodyLines(3).find((line) => line.text === 'Section two page two.')!.xPt).toBeCloseTo(
      90,
      0,
    )
    expect(bodyLines(4).find((line) => line.text === 'Section three page one.')!.xPt).toBeCloseTo(
      72,
      0,
    )
  })

  it('places section headers and footers at its own distances', () => {
    const page1 = pageLines(sections.pages[0])
    const page3 = pageLines(sections.pages[2])
    const page5 = pageLines(sections.pages[4])
    expect(page1[0].baselinePt).toBeCloseTo(39.05, 1)
    expect(page3[0].baselinePt).toBeCloseTo(46.7, 1)
    expect(page5[0].baselinePt).toBeCloseTo(50.7, 1)
    expect(page1.at(-1)!.baselinePt).toBeCloseTo(787.65, 1)
    expect(page3.at(-1)!.baselinePt).toBeCloseTo(533.55, 1)
    expect(page5.at(-1)!.baselinePt).toBeCloseTo(782.65, 1)
  })

  it('draws the headers and footers stored by each section', () => {
    expect(pageLines(sections.pages[0])[0].text).toBe('Section one header')
    expect(pageLines(sections.pages[0]).at(-1)!.text).toBe('Section one footer - Page 1 of 5')
    expect(pageLines(sections.pages[2])[0].text).toBe('Section two first header')
    expect(pageLines(sections.pages[2]).at(-1)!.text).toBe('Section two first footer - Page 3 of 5')
    expect(pageLines(sections.pages[3])[0].text).toBe('Section two even header')
  })

  it('inherits a header or footer the section does not store from the previous section', () => {
    expect(pageLines(sections.pages[4])[0].text).toBe('Section two default header')
    expect(pageLines(sections.pages[4]).at(-1)!.text).toBe(
      'Section two default footer - Page 5 of 5',
    )
  })

  it('keeps .docx continuous section content on the current page', () => {
    expect(continuousSections.pages).toHaveLength(2)
    expect(continuousSections.notices).toEqual([])
    const lines = pageLines(continuousSections.pages[0])
    const sectionOne = lines.find((line) => line.text === 'Section one first.')!
    const sectionTwo = lines.find((line) => line.text === 'Section two first.')!
    expect(sectionOne.baselinePt).toBeCloseTo(82.7, 0)
    expect(sectionTwo.baselinePt).toBeCloseTo(150.2, 0)
    expect(lines.map((line) => line.text)).toEqual([
      'First section header',
      'Section one first.',
      'Section one second.',
      'Section one last.',
      'Section two first.',
      'Section two second.',
      'Section two last.',
      'Section footer page 1 of 2',
    ])
  })

  it('keeps .docx section page setup after continuous sections', () => {
    const page2 = continuousSections.pages[1]
    expect(page2.widthPt).toBeCloseTo(792, 1)
    expect(page2.heightPt).toBeCloseTo(612, 1)
    const lines = pageLines(page2)
    expect(lines.map((line) => line.text)).toEqual([
      'Third section header',
      'Section three first.',
      'Section three second.',
      'Section footer page 2 of 2',
    ])
    expect(lines[0].xPt).toBeCloseTo(90, 0)
    expect(lines[0].baselinePt).toBeCloseTo(46.1, 0)
    expect(lines[1].baselinePt).toBeCloseTo(68.5, 0)
    expect(lines[2].baselinePt).toBeCloseTo(91, 0)
    expect(lines[3].baselinePt).toBeCloseTo(564.9, 0)
  })

  it('keeps .docx page layout unchanged around continuous sections', () => {
    expect(comparePages(continuousSections.pages, continuousSectionsRef)).toEqual([])
    expect(
      continuousSections.pages.map((page) => pageLines(page).map((line) => line.text)),
    ).toEqual(continuousSectionsRef.pages.map((page) => page.lines.map((line) => line.text)))
  })

  it('draws supported .docx continuous section breaks without a skipped-content notice', () => {
    expect(continuousSections.pages).toHaveLength(2)
    expect(continuousSections.notices).toEqual([])
  })

  it('selects first-page and even-page variants within each section', () => {
    expect(pageLines(sections.pages[1])[0].text).toBe('Section one even header')
    expect(pageLines(sections.pages[2])[0].text).toBe('Section two first header')
    expect(pageLines(sections.pages[3])[0].text).toBe('Section two even header')
  })

  it('resolves page fields across sections', () => {
    const footers = sections.pages.map((page) => pageLines(page).at(-1)!.text)
    expect(footers).toEqual([
      'Section one footer - Page 1 of 5',
      'Section one even footer - Page 2 of 5',
      'Section two first footer - Page 3 of 5',
      'Section two even footer - Page 4 of 5',
      'Section two default footer - Page 5 of 5',
    ])
  })

  it('counts all sections in NUMPAGES', () => {
    expect(sections.pages).toHaveLength(5)
    for (const page of sections.pages) {
      expect(pageLines(page).at(-1)!.text).toContain('of 5')
    }
  })
})

describe('even-page and odd-page section breaks', () => {
  const header = (text: string) => headerFooterXml('header', textParagraph(text))
  const footer = (text: string) =>
    headerFooterXml(
      'footer',
      `<w:p>${textRun(`${text} `)}${complexField('PAGE', '1')}${textRun(' of ')}${complexField('NUMPAGES', '1')}</w:p>`,
    )

  it('starts .docx even-page sections on the next even page', async () => {
    const result = await layoutDocument(
      buildDocx({
        sections: [
          {
            blocks:
              textParagraph('Even first page.') +
              textParagraph('Even second page.', '<w:pageBreakBefore/>'),
            headerVariants: [{ type: 'default', xml: header('Even header one') }],
          },
          {
            breakType: 'evenPage',
            blocks: textParagraph('Even section.'),
            headerVariants: [{ type: 'default', xml: header('Even header two') }],
          },
        ],
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.pages).toHaveLength(4)
    expect(pageLines(result.pages[0]).map((line) => line.text)).toContain('Even first page.')
    expect(pageLines(result.pages[1]).map((line) => line.text)).toContain('Even second page.')
    expect(pageLines(result.pages[2]).map((line) => line.text)).toEqual(['Even header one'])
    expect(pageLines(result.pages[3]).map((line) => line.text)).toEqual([
      'Even header two',
      'Even section.',
    ])
  })

  it('starts .docx odd-page sections on the next odd page', async () => {
    const result = await layoutDocument(
      buildDocx({
        sections: [
          {
            blocks: textParagraph('Odd first page.'),
            headerVariants: [{ type: 'default', xml: header('Odd header one') }],
          },
          {
            breakType: 'oddPage',
            blocks: textParagraph('Odd section.'),
            headerVariants: [{ type: 'default', xml: header('Odd header two') }],
          },
        ],
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.pages).toHaveLength(3)
    expect(pageLines(result.pages[0]).map((line) => line.text)).toContain('Odd first page.')
    expect(pageLines(result.pages[1]).map((line) => line.text)).toEqual(['Odd header one'])
    expect(pageLines(result.pages[2]).map((line) => line.text)).toEqual([
      'Odd header two',
      'Odd section.',
    ])
  })

  it('inserts a blank page using the previous section page setup for parity section breaks', async () => {
    const result = await layoutDocument(
      buildDocx({
        sections: [
          {
            blocks:
              textParagraph('Portrait one.') +
              textParagraph('Portrait two.', '<w:pageBreakBefore/>'),
            widthTwips: 12240,
            heightTwips: 15840,
            headerVariants: [{ type: 'default', xml: header('Portrait header') }],
          },
          {
            breakType: 'evenPage',
            blocks: textParagraph('Landscape section.'),
            widthTwips: 16838,
            heightTwips: 11906,
            headerVariants: [{ type: 'default', xml: header('Landscape header') }],
          },
        ],
      }),
      fonts,
    )
    expect(result.pages).toHaveLength(4)
    const blank = result.pages[2]
    expect(blank.widthPt).toBeCloseTo(612, 1)
    expect(blank.heightPt).toBeCloseTo(792, 1)
    expect(pageLines(blank).map((line) => line.text)).toEqual(['Portrait header'])
    const next = result.pages[3]
    expect(next.widthPt).toBeCloseTo(841.9, 1)
    expect(next.heightPt).toBeCloseTo(595.3, 1)
    expect(pageLines(next).map((line) => line.text)).toEqual([
      'Landscape header',
      'Landscape section.',
    ])
  })

  it('keeps .docx page numbering and layout after parity section breaks', async () => {
    const result = await layoutDocument(
      buildDocx({
        sections: [
          {
            blocks: textParagraph('Numbered section one.'),
            footerVariants: [{ type: 'default', xml: footer('Footer') }],
          },
          {
            breakType: 'oddPage',
            blocks: textParagraph('Numbered section two.'),
          },
        ],
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.pages).toHaveLength(3)
    expect(result.pages.map((page) => pageLines(page).map((line) => line.text))).toEqual([
      ['Numbered section one.', 'Footer 1 of 3'],
      ['Footer 2 of 3'],
      ['Numbered section two.', 'Footer 3 of 3'],
    ])
  })

  it('draws supported .docx even-page and odd-page section breaks without a skipped-content notice', async () => {
    const result = await layoutDocument(
      buildDocx({
        sections: [
          { blocks: textParagraph('Notice section one.') },
          { breakType: 'evenPage', blocks: textParagraph('Notice section two.') },
          { breakType: 'oddPage', blocks: textParagraph('Notice section three.') },
        ],
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
  })
})

describe('anchored image layout against the reference', () => {
  it('matches the anchored fixture text and image rectangles', () => {
    expect(comparePages(anchored.pages, anchoredRef)).toEqual([])
    expect(compareImages(anchored.pages, anchoredRef)).toEqual([])
    expect(anchored.notices).toEqual([])
  })

  it('draws an anchored image at a stored page offset', () => {
    const page = anchored.pages[0]
    expect(page.images).toHaveLength(2)
    const behind = page.images[0]
    expect(behind).toMatchObject({
      assetId: 'image-1',
      xPt: 72,
      topPt: 72,
      widthPt: 180,
      heightPt: 90,
      alt: 'Background logo',
    })
    expect(behind.front).toBeUndefined()
    expect(Math.abs(behind.xPt - anchoredRef.pages[0].images![0].xPt)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(behind.topPt - anchoredRef.pages[0].images![0].yPt)).toBeLessThanOrEqual(0.5)
  })

  it('aligns an anchored image to a margin edge', () => {
    const page = anchored.pages[0]
    const front = page.images[1]
    expect(front).toMatchObject({
      assetId: 'image-2',
      widthPt: 144,
      heightPt: 48,
      alt: 'Front badge',
      front: true,
    })
    expect(front.xPt + front.widthPt).toBeCloseTo(page.widthPt - 72, 1)
    expect(front.xPt).toBeCloseTo(379.3, 1)
    expect(front.topPt).toBeCloseTo(100, 1)
  })

  it('leaves the text flow unchanged around an anchored image', async () => {
    const lines = pageLines(anchored.pages[0])
    expect(lines.map((line) => line.text)).toEqual([
      'Text over the anchored logo.',
      'Front badge overlaps this paragraph text on the right side of the page.',
      'After the anchored pictures.',
    ])
    expect(lines.map((line) => line.baselinePt)).toEqual([82.7, 105.2, 127.7])

    const plain = await layoutDocument(
      buildDocx({ body: textParagraph('One') + textParagraph('Two') }),
      fonts,
    )
    const withAnchor = await layoutDocument(
      buildDocx({
        body:
          `<w:p>${anchoredPictureXml('rId5', {
            cx: 914400,
            cy: 457200,
            hOffset: 1270000,
            vOffset: 1270000,
          })}${textRun('One')}</w:p>` + textParagraph('Two'),
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    expect(withAnchor.pages).toHaveLength(plain.pages.length)
    expect(withAnchor.pages[0].fragments).toEqual(plain.pages[0].fragments)
    expect(withAnchor.pages[0].images).toHaveLength(1)
  })

  it('anchors relative to the owning section geometry', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: '',
        sections: [
          { blocks: textParagraph('Portrait section') },
          {
            blocks: `<w:p>${anchoredPictureXml('rId5', {
              cx: 914400,
              cy: 457200,
              hRelative: 'margin',
              hAlign: 'right',
              vRelative: 'margin',
              vAlign: 'bottom',
            })}${textRun('Landscape section')}</w:p>`,
            widthTwips: 16838,
            heightTwips: 11906,
            margins: { top: 1080, right: 1440, bottom: 1080, left: 1800 },
          },
        ],
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    expect(result.pages).toHaveLength(2)
    expect(result.pages[0].images).toEqual([])
    expect(result.pages[1].images).toHaveLength(1)
    const image = result.pages[1].images[0]
    expect(image.xPt).toBeCloseTo(697.9, 1)
    expect(image.topPt).toBeCloseTo(505.3, 1)
    expect(image.widthPt).toBeCloseTo(72, 1)
    expect(image.heightPt).toBeCloseTo(36, 1)
  })

  it('centres an anchored image in the column and margin areas', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: `<w:p>${anchoredPictureXml('rId5', {
          cx: 914400,
          cy: 457200,
          hRelative: 'column',
          hAlign: 'center',
          vRelative: 'margin',
          vAlign: 'center',
        })}${textRun('Centred anchor')}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    const image = result.pages[0].images[0]
    expect(image.xPt).toBeCloseTo(72 + (451.3 - 72) / 2, 1)
    expect(image.topPt).toBeCloseTo(72 + (697.89 - 36) / 2, 1)
  })

  it('keeps the line of an anchor-only paragraph', async () => {
    const result = await layoutDocument(
      buildDocx({
        body:
          `<w:p>${anchoredPictureXml('rId5', { hOffset: 914400, vOffset: 914400 })}</w:p>` +
          textParagraph('After'),
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    expect(result.pages[0].images).toHaveLength(1)
    expect(pageLines(result.pages[0]).map((line) => line.text)).toEqual(['After'])
    expect(pageLines(result.pages[0])[0].baselinePt).toBeCloseTo(105.2, 1)
  })

  it('draws .docx anchored pictures with paragraph, line and character relative positions', async () => {
    const result = await layoutDocument(
      buildDocx({
        body:
          `<w:p>${anchoredPictureXml('rId5', {
            id: 1,
            cx: 914400,
            cy: 457200,
            hRelative: 'character',
            hOffset: 914400,
            vRelative: 'paragraph',
            vOffset: 1270000,
          })}${textRun('Character anchor')}</w:p>` +
          `<w:p>${anchoredPictureXml('rId5', {
            id: 2,
            cx: 914400,
            cy: 457200,
            hRelative: 'character',
            hAlign: 'right',
            vRelative: 'line',
            vAlign: 'bottom',
          })}${textRun('Line anchor')}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.pages[0].images).toHaveLength(2)
    const offset = result.pages[0].images[0]
    expect(offset.xPt).toBeCloseTo(72 + 72, 1)
    expect(offset.topPt).toBeCloseTo(72 + 100, 1)
    const aligned = result.pages[0].images[1]
    expect(aligned.xPt).toBeCloseTo(451.3, 1)
    expect(aligned.topPt).toBeCloseTo(733.9, 1)
  })

  it('keeps .docx paragraph line and character anchor placement and wrapping', async () => {
    const words = Array.from({ length: 36 }, (_, index) => `word${index + 1}`).join(' ')
    const result = await layoutDocument(
      buildDocx({
        body: `<w:p>${anchoredPictureXml('rId5', {
          cx: 2286000,
          cy: 685800,
          wrap: 'square',
          hRelative: 'character',
          hAlign: 'left',
          vRelative: 'line',
          vAlign: 'top',
          distR: 127000,
          squareWrapText: 'right',
        })}${textRun(words)}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const image = result.pages[0].images[0]
    expect(image.xPt).toBeCloseTo(72, 1)
    expect(image.topPt).toBeCloseTo(72, 1)
    expect(image.widthPt).toBeCloseTo(180, 1)
    expect(image.heightPt).toBeCloseTo(54, 1)
    const wrapped = pageLines(result.pages[0]).filter((line) => line.baselinePt < 120)
    expect(wrapped.length).toBeGreaterThan(0)
    for (const line of wrapped) expect(line.xPt).toBeCloseTo(72 + 180 + 10, 1)
  })

  it('draws supported .docx paragraph line and character anchors without a skipped-content notice', async () => {
    const result = await layoutDocument(
      buildDocx({
        body:
          `<w:p>${anchoredPictureXml('rId5', { hRelative: 'character', vRelative: 'paragraph' })}${textRun('Character')}</w:p>` +
          `<w:p>${anchoredPictureXml('rId5', { id: 2, hRelative: 'margin', vRelative: 'line' })}${textRun('Line')}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.pages[0].images).toHaveLength(2)
  })
})

describe('top-and-bottom anchored image wrapping against the reference', () => {
  it('matches the wrapped fixture lines and image rectangle', () => {
    expect(comparePages(topBottom.pages, topBottomRef)).toEqual([])
    expect(compareImages(topBottom.pages, topBottomRef)).toEqual([])
    expect(topBottom.notices).toEqual([])
  })

  it('moves lines that meet the image band below it', () => {
    const lines = pageLines(topBottom.pages[0])
    const above = lines.find((line) => line.baselinePt === 140.7)!
    const moved = lines.find((line) => line.text.startsWith('image. Word8'))!
    expect(above).toBeDefined()
    expect(moved).toBeDefined()
    expect(above.baselinePt).toBeCloseTo(140.7, 1)
    expect(moved.baselinePt).toBeCloseTo(220.7, 1)
    expect(moved.baselinePt - above.baselinePt).toBeGreaterThan(70)
  })

  it('keeps lines above the image band', () => {
    const lines = pageLines(topBottom.pages[0])
    expect(lines.slice(0, 5).map((line) => line.baselinePt)).toEqual([
      82.7, 97.2, 111.7, 126.2, 140.7,
    ])
    expect(lines.slice(0, 5).map((line) => line.xPt)).toEqual([72, 72, 72, 72, 72])
  })

  it('keeps following lines and paragraphs below the band', () => {
    const page1 = pageLines(topBottom.pages[0])
    const following = page1.find(
      (line) => line.text === 'Following paragraph below the wrapped image.',
    )!
    const image = topBottom.pages[0].images[0]
    expect(following).toBeDefined()
    expect(following.baselinePt).toBeCloseTo(315.7, 1)
    expect(following.baselinePt).toBeGreaterThan(image.topPt + image.heightPt)
  })

  it('applies the stored top and bottom distances', async () => {
    const lineRuns = Array.from({ length: 8 }, (_, index) => textRun(`Line ${index + 1}`)).join(
      '<w:r><w:br/></w:r>',
    )
    const result = await layoutDocument(
      buildDocx({
        body: `<w:p>${anchoredPictureXml('rId5', {
          cx: 2286000,
          cy: 685800,
          hRelative: 'margin',
          hAlign: 'center',
          vRelative: 'page',
          vOffset: 1905000,
          wrap: 'topBottom',
          distT: 444500,
          distB: 127000,
        })}${lineRuns}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    const lines = pageLines(result.pages[0])
    expect(lines.slice(0, 3).map((line) => line.baselinePt)).toEqual([82.7, 97.2, 111.7])
    const moved = lines.find((line) => line.text === 'Line 4')!
    expect(moved.baselinePt).toBeCloseTo(224.7, 1)
    expect(lines.find((line) => line.text === 'Line 8')!.baselinePt).toBeCloseTo(282.7, 1)
  })

  it('wraps only on the anchoring page', () => {
    expect(topBottom.pages).toHaveLength(2)
    const page2 = pageLines(topBottom.pages[1])
    expect(page2).toHaveLength(1)
    expect(page2[0].text).toBe('Second page starts normally.')
    expect(page2[0].baselinePt).toBeCloseTo(82.7, 1)
    expect(topBottom.pages[1].images).toEqual([])
  })

  it('skips multiple wrap bands in order', async () => {
    const lineRuns = Array.from({ length: 8 }, (_, index) => textRun(`Band ${index + 1}`)).join(
      '<w:r><w:br/></w:r>',
    )
    const first = anchoredPictureXml('rId5', {
      id: 1,
      cy: 254000,
      vOffset: 1270000,
      wrap: 'topBottom',
    })
    const second = anchoredPictureXml('rId5', {
      id: 2,
      cy: 381000,
      vOffset: 1905000,
      wrap: 'topBottom',
    })
    const result = await layoutDocument(
      buildDocx({
        body: `<w:p>${first}${second}${lineRuns}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    const lines = pageLines(result.pages[0])
    const baseline = (text: string) => lines.find((line) => line.text === text)!.baselinePt
    expect(baseline('Band 1')).toBeCloseTo(82.7, 1)
    expect(baseline('Band 2')).toBeCloseTo(97.2, 1)
    expect(baseline('Band 3')).toBeCloseTo(130.7, 1)
    expect(baseline('Band 5')).toBeCloseTo(190.7, 1)
  })

  it('moves lines after a band onto the next page when they no longer fit', async () => {
    const lineRuns = Array.from({ length: 46 }, (_, index) =>
      textRun(`Overflow ${index + 1}`),
    ).join('<w:r><w:br/></w:r>')
    const wrapped = anchoredPictureXml('rId5', {
      cx: 2286000,
      cy: 635000,
      vOffset: 9144000,
      wrap: 'topBottom',
    })
    const result = await layoutDocument(
      buildDocx({
        body: `<w:p>${wrapped}${lineRuns}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    expect(result.pages).toHaveLength(2)
    expect(result.pages[0].images).toHaveLength(1)
    expect(result.pages[1].images).toEqual([])
    const page2 = pageLines(result.pages[1])
    expect(page2[0].text).toBe('Overflow 45')
    expect(page2[0].baselinePt).toBeCloseTo(82.7, 1)
  })
})

describe('square-wrapped anchored image layout against the reference', () => {
  const right = (line: { fragments: Array<{ xPt: number; widthPt: number }> }) =>
    Math.max(...line.fragments.map((fragment) => fragment.xPt + fragment.widthPt))

  it('matches the square fixture lines and image rectangles', () => {
    expect(comparePages(squareWrap.pages, squareWrapRef)).toEqual([])
    expect(compareImages(squareWrap.pages, squareWrapRef)).toEqual([])
    expect(squareWrap.notices).toEqual([])
  })

  it('wraps lines beside a right-margin picture on the left', () => {
    const lines = pageLines(squareWrap.pages[0])
    const narrow = lines.find((line) => line.text.startsWith('Right62'))!
    const full = lines.find((line) => line.text.startsWith('Right1 '))!
    expect(narrow.text).toBe('Right62 Right63 Right64 Right65 Right66 Right67 Right68')
    expect(narrow.baselinePt).toBeCloseTo(155.2, 1)
    expect(narrow.xPt).toBeCloseTo(72, 1)
    expect(right(narrow)).toBeLessThanOrEqual(343.3 - 12.5 + 0.5)
    expect(right(full)).toBeGreaterThan(right(narrow) + 100)
  })

  it('wraps lines beside a left-margin picture on the right', () => {
    const lines = pageLines(squareWrap.pages[1])
    const narrow = lines.find((line) => line.text.startsWith('Left73'))!
    const full = lines.find((line) => line.text.startsWith('Left1 '))!
    expect(narrow.text).toBe('Left73 Left74 Left75 Left76 Left77 Left78 Left79 Left80')
    expect(narrow.baselinePt).toBeCloseTo(155.2, 1)
    expect(narrow.xPt).toBeCloseTo(264.5, 1)
    expect(full.xPt).toBeCloseTo(72, 1)
    expect(right(narrow)).toBeGreaterThan(480)
  })

  it('keeps lines above and below the picture band at their normal width', () => {
    const lines = pageLines(squareWrap.pages[0])
    const above = lines.find((line) => line.text.startsWith('Right50'))!
    const narrow = lines.find((line) => line.text.startsWith('Right62'))!
    const below = lines.find((line) => line.text.startsWith('Follow19'))!
    expect(above.baselinePt).toBeCloseTo(140.7, 1)
    expect(right(above)).toBeGreaterThan(450)
    expect(right(narrow)).toBeLessThanOrEqual(331.3)
    expect(below.xPt).toBeCloseTo(72, 1)
    expect(right(below)).toBeGreaterThan(right(narrow) + 50)
  })

  it('applies the stored side distances', async () => {
    const build = async (distL: number) => {
      const body = `<w:p>${anchoredPictureXml('rId5', {
        cx: 2286000,
        cy: 685800,
        wrap: 'square',
        hRelative: 'margin',
        hAlign: 'right',
        vRelative: 'page',
        vOffset: 1905000,
        distT: 76200,
        distB: 76200,
        distL,
      })}${textRun(Array.from({ length: 120 }, (_, index) => `Word${index + 1}`).join(' '))}</w:p>`
      const result = await layoutDocument(
        buildDocx({ body, images: [{ id: 'rId5', bytes: pngStub() }] }),
        fonts,
      )
      return pageLines(result.pages[0])
    }
    const noGap = await build(0)
    const gap = await build(254000)
    const narrowLine = (lines: ReturnType<typeof pageLines>) =>
      lines.find((line) => line.baselinePt > 150 && line.baselinePt < 160)!
    const noGapLine = narrowLine(noGap)
    const gapLine = narrowLine(gap)
    expect(gapLine.text.split(' ').length).toBeLessThan(noGapLine.text.split(' ').length)
    expect(right(gapLine)).toBeLessThanOrEqual(343.3 - 20 + 0.5)
    expect(right(noGapLine)).toBeLessThanOrEqual(343.3 + 0.5)
  })

  it('wraps following paragraphs beside the picture band', () => {
    const lines = pageLines(squareWrap.pages[0])
    const first = lines.find((line) => line.text.startsWith('Follow1 '))!
    const third = lines.find((line) => line.text.startsWith('Follow13 '))!
    const resumed = lines.find((line) => line.text.startsWith('Follow19 '))!
    expect(first.baselinePt).toBeCloseTo(177.7, 1)
    expect(right(first)).toBeLessThanOrEqual(331.3)
    expect(right(third)).toBeLessThanOrEqual(331.3)
    expect(right(resumed)).toBeGreaterThan(331.3 + 50)
    expect(resumed.xPt).toBeCloseTo(72, 1)
  })

  it('keeps later pages full width beside a square-wrapped picture', () => {
    const page3 = pageLines(squareWrap.pages[2])
    const final = page3.find((line) => line.text.startsWith('Third page keeps normal width'))!
    expect(final.baselinePt).toBeCloseTo(155.2, 1)
    expect(final.xPt).toBeCloseTo(72, 1)
    const page2 = pageLines(squareWrap.pages[1])
    const firstNarrow = page2.find((line) => line.text.startsWith('Left73'))!
    expect(firstNarrow.baselinePt).toBeCloseTo(final.baselinePt, 1)
    expect(firstNarrow.xPt).toBeGreaterThan(260)
    expect(squareWrap.pages[2].images).toEqual([])
  })

  it('intersects overlapping left and right side bands', async () => {
    const first = anchoredPictureXml('rId5', {
      id: 1,
      cx: 1270000,
      cy: 685800,
      wrap: 'square',
      hRelative: 'margin',
      hAlign: 'left',
      vRelative: 'page',
      vOffset: 1905000,
      distT: 76200,
      distB: 76200,
      distR: 127000,
    })
    const second = anchoredPictureXml('rId5', {
      id: 2,
      cx: 1270000,
      cy: 685800,
      wrap: 'square',
      hRelative: 'margin',
      hAlign: 'right',
      vRelative: 'page',
      vOffset: 1905000,
      distT: 76200,
      distB: 76200,
      distL: 127000,
    })
    const text = Array.from({ length: 90 }, (_, index) => `Band${index + 1}`).join(' ')
    const result = await layoutDocument(
      buildDocx({
        body: `<w:p>${first}${second}${textRun(text)}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    const lines = pageLines(result.pages[0])
    const narrow = lines.find((line) => line.baselinePt > 150 && line.baselinePt < 160)!
    expect(narrow.xPt).toBeCloseTo(182, 1)
    expect(right(narrow)).toBeLessThanOrEqual(413.3 + 0.5)
    expect(right(narrow) - narrow.xPt).toBeLessThan(232)
  })

  it('moves overflow lines to the next page with normal width', async () => {
    const first = anchoredPictureXml('rId5', {
      cx: 2286000,
      cy: 685800,
      wrap: 'square',
      hRelative: 'margin',
      hAlign: 'left',
      vRelative: 'page',
      vOffset: 8890000,
      distT: 76200,
      distB: 76200,
      distR: 158750,
    })
    const text = Array.from({ length: 600 }, (_, index) => `Overflow${index + 1}`).join(' ')
    const result = await layoutDocument(
      buildDocx({
        body: `<w:p>${first}${textRun(text)}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    expect(result.pages).toHaveLength(2)
    const page1 = pageLines(result.pages[0])
    const narrow = page1.find((line) => line.xPt > 260)!
    expect(narrow.xPt).toBeCloseTo(264.5, 1)
    expect(narrow.baselinePt).toBeGreaterThan(690)
    const page2 = pageLines(result.pages[1])
    expect(page2[0].xPt).toBeCloseTo(72, 1)
    expect(right(page2[0])).toBeGreaterThan(400)
  })
})

describe('one-sided and largest square-wrapped anchored image layout', () => {
  const words =
    'alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu nu xi omicron pi rho sigma tau upsilon phi chi psi omega'
  const picture = (options: Parameters<typeof anchoredPictureXml>[1]) =>
    anchoredPictureXml('rId5', {
      cx: 2286000,
      cy: 685800,
      wrap: 'square',
      vRelative: 'page',
      vOffset: 914400,
      ...options,
    })
  const rightEdge = (line: { fragments: Array<{ xPt: number; widthPt: number }> }) =>
    Math.max(...line.fragments.map((fragment) => fragment.xPt + fragment.widthPt))

  it('draws .docx one-sided left and right square-wrapped pictures', async () => {
    const rightSide = await layoutDocument(
      buildDocx({
        body: `<w:p>${picture({
          hRelative: 'margin',
          hAlign: 'left',
          squareWrapText: 'right',
        })}${textRun(words)}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    const rightLines = pageLines(rightSide.pages[0]).filter((line) => line.baselinePt < 140)
    expect(rightLines.length).toBeGreaterThan(0)
    for (const line of rightLines) {
      expect(line.xPt).toBeGreaterThan(250)
      expect(rightEdge(line)).toBeLessThanOrEqual(524)
    }

    const leftSide = await layoutDocument(
      buildDocx({
        body: `<w:p>${picture({
          hRelative: 'margin',
          hAlign: 'right',
          squareWrapText: 'left',
        })}${textRun(words)}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    const leftLines = pageLines(leftSide.pages[0]).filter((line) => line.baselinePt < 140)
    expect(leftLines.length).toBeGreaterThan(0)
    for (const line of leftLines) {
      expect(line.xPt).toBeCloseTo(72, 0)
      expect(rightEdge(line)).toBeLessThanOrEqual(344)
    }
  })

  it('draws .docx largest-side square-wrapped pictures', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: `<w:p>${picture({
          hRelative: 'margin',
          hOffset: 127000,
          squareWrapText: 'largest',
        })}${textRun(words)}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    const lines = pageLines(result.pages[0]).filter((line) => line.baselinePt < 140)
    expect(lines.length).toBeGreaterThan(0)
    for (const line of lines) expect(line.xPt).toBeGreaterThan(255)
  })

  it('draws .docx tight and through wrapped pictures with one-sided and largest wrap sides', async () => {
    const tight = await layoutDocument(
      buildDocx({
        body: `<w:p>${picture({
          wrap: 'tight',
          hRelative: 'margin',
          hAlign: 'right',
          squareWrapText: 'left',
        })}${textRun(words)}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    const tightLines = pageLines(tight.pages[0]).filter((line) => line.baselinePt < 140)
    expect(tightLines.length).toBeGreaterThan(0)
    for (const line of tightLines) {
      expect(line.xPt).toBeCloseTo(72, 0)
      expect(rightEdge(line)).toBeLessThanOrEqual(344)
    }

    const through = await layoutDocument(
      buildDocx({
        body: `<w:p>${picture({
          wrap: 'through',
          hRelative: 'margin',
          hOffset: 127000,
          squareWrapText: 'largest',
        })}${textRun(words)}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    const throughLines = pageLines(through.pages[0]).filter((line) => line.baselinePt < 140)
    expect(throughLines.length).toBeGreaterThan(0)
    for (const line of throughLines) expect(line.xPt).toBeGreaterThan(255)
  })

  it('moves .docx text below a largest-side wrapped picture when neither side has room', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: `<w:p>${picture({
          cx: 5731510,
          hRelative: 'margin',
          hAlign: 'left',
          squareWrapText: 'largest',
        })}${textRun('No side room text')}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    const lines = pageLines(result.pages[0])
    expect(lines.length).toBeGreaterThan(0)
    expect(lines[0].baselinePt).toBeGreaterThan(125)
  })

  it('moves .docx text below a one-sided wrapped picture when the stored side has no room', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: `<w:p>${picture({
          hRelative: 'margin',
          hAlign: 'left',
          squareWrapText: 'left',
        })}${textRun('No room text')}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    const lines = pageLines(result.pages[0])
    expect(lines.length).toBeGreaterThan(0)
    expect(lines[0].baselinePt).toBeGreaterThan(125)
  })

  it('draws supported .docx one-sided and largest wrapped pictures without a skipped-content notice', async () => {
    const result = await layoutDocument(
      buildDocx({
        body:
          `<w:p>${picture({
            id: 1,
            hRelative: 'margin',
            hAlign: 'left',
            squareWrapText: 'right',
          })}${textRun('Right side text')}</w:p>` +
          `<w:p>${picture({
            id: 2,
            hRelative: 'margin',
            hAlign: 'right',
            squareWrapText: 'left',
          })}${textRun('Left side text')}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.pages[0].images).toHaveLength(2)
  })

  it('keeps .docx picture boxes at stored positions beside one-sided wrapped text', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: `<w:p>${picture({
          hRelative: 'margin',
          hAlign: 'right',
          squareWrapText: 'left',
        })}${textRun(words)}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    const image = result.pages[0].images[0]
    expect(image.xPt).toBeCloseTo(343.3, 1)
    expect(image.topPt).toBeCloseTo(72, 1)
    expect(image.widthPt).toBeCloseTo(180, 1)
    expect(image.heightPt).toBeCloseTo(54, 1)
    const lines = pageLines(result.pages[0]).filter((line) => line.baselinePt < 140)
    expect(lines.length).toBeGreaterThan(0)
    for (const line of lines) {
      expect(line.xPt).toBeCloseTo(72, 0)
      expect(rightEdge(line)).toBeLessThanOrEqual(image.xPt + 0.5)
    }
  })
})

describe('mid-column square-wrapped anchored image layout against the reference', () => {
  const rightEdge = (line: { fragments: Array<{ xPt: number; widthPt: number }> }) =>
    Math.max(...line.fragments.map((fragment) => fragment.xPt + fragment.widthPt))
  const imageLeft = 207.65
  const imageRight = 387.65
  const leftLimit = imageLeft - 12.5
  const rightStart = imageRight + 18

  it('matches the mid-column fixture lines, spans and image rectangles', () => {
    expect(comparePages(midColumn.pages, midColumnRef)).toEqual([])
    expect(compareImages(midColumn.pages, midColumnRef)).toEqual([])
    expect(midColumn.notices).toEqual([])
  })

  it('splits a line across the left and right sides of a mid-column picture', () => {
    const line = pageLines(midColumn.pages[0]).find((candidate) =>
      candidate.text.startsWith('Follow1 '),
    )!
    expect(line.text).toBe('Follow1 Follow2 Follow3 Follow4 Follow5 Follow6')
    expect(line.baselinePt).toBeCloseTo(177.7, 1)
    expect(line.fragments).toHaveLength(2)
    expect(line.fragments[0].text).toBe('Follow1 Follow2 Follow3')
    expect(line.fragments[1].text).toBe('Follow4 Follow5 Follow6')
    expect(line.fragments[0].xPt).toBeCloseTo(72, 1)
    expect(line.fragments[1].xPt).toBeCloseTo(rightStart, 1)
    expect(rightEdge({ fragments: [line.fragments[0]] })).toBeLessThanOrEqual(leftLimit + 0.5)
    expect(rightEdge(line)).toBeLessThanOrEqual(523.3 + 0.5)
  })

  it('continues split lines across both sides while the picture band is active', () => {
    const lines = pageLines(midColumn.pages[0])
    const splitLines = lines.filter(
      (line) =>
        line.fragments.length === 2 &&
        line.text.startsWith('Follow') &&
        line.baselinePt > 170 &&
        line.baselinePt < 210,
    )
    expect(splitLines.map((line) => line.baselinePt)).toEqual([177.7, 192.2, 206.7])
    for (const line of splitLines) {
      expect(line.fragments[0].xPt).toBeCloseTo(72, 1)
      expect(line.fragments[1].xPt).toBeCloseTo(rightStart, 1)
      expect(rightEdge({ fragments: [line.fragments[0]] })).toBeLessThanOrEqual(leftLimit + 0.5)
    }
    expect(splitLines[1].text).toBe('Follow7 Follow8 Follow9 Follow10 Follow11')
    expect(splitLines[2].text).toBe('Follow12 Follow13 Follow14 Follow15')
  })

  it('leaves the right side empty on a short final line', () => {
    const line = pageLines(midColumn.pages[0]).find((candidate) =>
      candidate.text.startsWith('Mid73'),
    )!
    expect(line.text).toBe('Mid73 Mid74 Mid75')
    expect(line.baselinePt).toBeCloseTo(155.2, 1)
    expect(line.fragments).toHaveLength(1)
    expect(line.fragments[0].xPt).toBeCloseTo(72, 1)
    expect(line.fragments[0].xPt + line.fragments[0].widthPt).toBeLessThanOrEqual(leftLimit + 0.5)
  })

  it('applies stored side distances around a mid-column picture', async () => {
    const lines = pageLines(midColumn.pages[0])
    for (const line of lines.filter((candidate) => candidate.fragments.length === 2)) {
      expect(rightEdge({ fragments: [line.fragments[0]] })).toBeLessThanOrEqual(leftLimit + 0.5)
      expect(line.fragments[1].xPt).toBeGreaterThanOrEqual(rightStart - 0.5)
    }
    const body = (distL: number, distR: number) =>
      `<w:p>${anchoredPictureXml('rId5', {
        cx: 2286000,
        cy: 685800,
        wrap: 'square',
        hRelative: 'margin',
        hAlign: 'center',
        vRelative: 'page',
        vOffset: 1905000,
        distT: 76200,
        distB: 76200,
        distL,
        distR,
      })}${textRun(Array.from({ length: 80 }, (_, index) => `Mid${index + 1}`).join(' '))}</w:p>`
    const layoutWith = async (distL: number, distR: number) => {
      const result = await layoutDocument(
        buildDocx({ body: body(distL, distR), images: [{ id: 'rId5', bytes: pngStub() }] }),
        fonts,
      )
      return pageLines(result.pages[0]).find((line) => line.fragments.length === 2)!
    }
    const tight = await layoutWith(0, 0)
    const wide = await layoutWith(254000, 254000)
    expect(tight.fragments).toHaveLength(2)
    expect(wide.fragments).toHaveLength(2)
    expect(wide.fragments[1].xPt - tight.fragments[1].xPt).toBeGreaterThan(19)
    expect(tight.fragments[0].xPt + tight.fragments[0].widthPt).toBeGreaterThan(
      wide.fragments[0].xPt + wide.fragments[0].widthPt + 19,
    )
  })

  it('aligns and justifies each side of a split line within its own space', () => {
    const centered = pageLines(midColumn.pages[1]).find((line) => line.text.startsWith('Center52'))!
    const centeredRef = findRefLine(midColumnRef, 'Center52')
    expect(centered.fragments).toHaveLength(2)
    expect(Math.abs(centered.fragments[0].xPt - centeredRef.spans[0].xPt)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(centered.fragments[1].xPt - centeredRef.spans[1].xPt)).toBeLessThanOrEqual(0.5)

    const right = pageLines(midColumn.pages[2]).find((line) => line.text.startsWith('Edge63'))!
    const rightRef = findRefLine(midColumnRef, 'Edge63')
    expect(right.fragments).toHaveLength(2)
    expect(Math.abs(right.fragments[0].xPt - rightRef.spans[0].xPt)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(right.fragments[1].xPt - rightRef.spans[1].xPt)).toBeLessThanOrEqual(0.5)

    const justified = pageLines(midColumn.pages[3]).find((line) =>
      line.text.startsWith('Justify53'),
    )!
    expect(justified.fragments).toHaveLength(2)
    const [leftSegment, rightSegment] = justified.fragments
    expect(leftSegment.text).toBe('Justify53 Justify54 Justify55')
    expect(rightSegment.text).toBe('Justify56 Justify57')
    expect(leftSegment.xPt).toBeCloseTo(72, 1)
    expect(Math.abs(leftSegment.xPt + leftSegment.widthPt - leftLimit)).toBeLessThanOrEqual(0.5)
    expect(rightSegment.xPt).toBeCloseTo(rightStart, 1)
    expect(Math.abs(rightSegment.xPt + rightSegment.widthPt - 523.3)).toBeLessThanOrEqual(0.5)
    expect(leftSegment.wordSpacingPt).toBeGreaterThan(0)
    expect(rightSegment.wordSpacingPt).toBeGreaterThan(0)
  })

  it('keeps full-width lines above and below a mid-column picture', () => {
    const centeredLines = pageLines(midColumn.pages[1])
    const above = centeredLines.find((line) => line.baselinePt === 82.7)!
    const below = centeredLines.find((line) => line.baselinePt === 227.7)!
    expect(above.fragments).toHaveLength(1)
    expect(above.text.startsWith('Center1 ')).toBe(true)
    expect(Math.abs(above.xPt - findRefLine(midColumnRef, 'Center1 ').xPt)).toBeLessThanOrEqual(0.5)
    expect(below.fragments).toHaveLength(1)
    expect(below.text.startsWith('Center72 ')).toBe(true)
    expect(Math.abs(below.xPt - findRefLine(midColumnRef, 'Center72 ').xPt)).toBeLessThanOrEqual(
      0.5,
    )
    const justifiedLines = pageLines(midColumn.pages[3])
    expect(justifiedLines.find((line) => line.baselinePt === 82.7)!.fragments).toHaveLength(1)
    expect(justifiedLines.find((line) => line.baselinePt === 227.7)!.fragments).toHaveLength(1)
  })

  it('keeps later pages full width beside a mid-column picture', async () => {
    const picture = anchoredPictureXml('rId5', {
      cx: 2286000,
      cy: 685800,
      wrap: 'square',
      hRelative: 'margin',
      hAlign: 'center',
      vRelative: 'page',
      vOffset: 1905000,
      distT: 76200,
      distB: 76200,
      distL: 158750,
      distR: 228600,
    })
    const asciiBreaks = '<w:r><w:br/></w:r>'
    const pageTwo = [
      'Page two filler one.',
      'Page two filler two.',
      'Page two filler three.',
      'Page two filler four.',
      'Page two filler five.',
      'Page two target line stays full width beside the earlier picture.',
    ]
      .map((text) => textRun(text))
      .join(asciiBreaks)
    const result = await layoutDocument(
      buildDocx({
        body:
          `<w:p>${picture}${textRun('Page one text.')}</w:p>` +
          `<w:p><w:pPr><w:pageBreakBefore/></w:pPr>${pageTwo}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    expect(result.pages).toHaveLength(2)
    const pageTwoLines = pageLines(result.pages[1])
    const target = pageTwoLines.find((line) =>
      line.text.startsWith('Page two target line stays full width'),
    )!
    expect(target.baselinePt).toBeCloseTo(155.2, 1)
    expect(target.fragments).toHaveLength(1)
    expect(target.xPt).toBeCloseTo(72, 1)
  })

  it('uses remaining segments when two mid-column bands overlap on a line', async () => {
    const first = anchoredPictureXml('rId5', {
      id: 1,
      cx: 1270000,
      cy: 685800,
      wrap: 'square',
      hRelative: 'margin',
      hOffset: 0,
      vRelative: 'page',
      vOffset: 1905000,
      distT: 76200,
      distB: 76200,
    })
    const second = anchoredPictureXml('rId5', {
      id: 2,
      cx: 1270000,
      cy: 685800,
      wrap: 'square',
      hRelative: 'margin',
      hOffset: 2794000,
      vRelative: 'page',
      vOffset: 1905000,
      distT: 76200,
      distB: 76200,
    })
    const text = Array.from({ length: 120 }, (_, index) => `Pair${index + 1}`).join(' ')
    const result = await layoutDocument(
      buildDocx({
        body: `<w:p>${first}${second}${textRun(text)}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    const line = pageLines(result.pages[0]).find(
      (candidate) => candidate.baselinePt > 150 && candidate.baselinePt < 160,
    )!
    expect(line.fragments).toHaveLength(2)
    expect(line.fragments[0].xPt).toBeCloseTo(172, 1)
    expect(line.fragments[1].xPt).toBeCloseTo(392, 1)
    expect(line.fragments[0].xPt + line.fragments[0].widthPt).toBeLessThanOrEqual(292.5)
  })

  it('moves overflow lines to the next page with full width', async () => {
    const picture = anchoredPictureXml('rId5', {
      cx: 2286000,
      cy: 685800,
      wrap: 'square',
      hRelative: 'margin',
      hAlign: 'center',
      vRelative: 'page',
      vOffset: 8890000,
      distT: 76200,
      distB: 76200,
      distL: 158750,
      distR: 228600,
    })
    const text = Array.from({ length: 600 }, (_, index) => `Overflow${index + 1}`).join(' ')
    const result = await layoutDocument(
      buildDocx({
        body: `<w:p>${picture}${textRun(text)}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    expect(result.pages).toHaveLength(2)
    expect(pageLines(result.pages[0]).some((line) => line.fragments.length === 2)).toBe(true)
    const pageTwo = pageLines(result.pages[1])
    expect(pageTwo[0].fragments).toHaveLength(1)
    expect(pageTwo[0].xPt).toBeCloseTo(72, 1)
    expect(rightEdge(pageTwo[0])).toBeGreaterThan(400)
  })
})

describe('legacy Word document layout against the reference', () => {
  const lineAt = (pageIndex: number, start: string) =>
    pageLines(legacyBasic.pages[pageIndex]).find((line) => line.text.startsWith(start))!

  it('lays out legacy paragraphs on the stored page with stored margins', () => {
    expect(comparePages(legacyBasic.pages, legacyBasicRef)).toEqual([])
    expect(compareImages(legacyBasic.pages, legacyBasicRef)).toEqual([])
    expect(legacyBasic.notices).toEqual([])
    const page = legacyBasic.pages[0]
    expect(page.widthPt).toBeCloseTo(612, 1)
    expect(page.heightPt).toBeCloseTo(792, 1)
    const first = pageLines(page)[0]
    expect(first.text.startsWith('Legacy paragraph one')).toBe(true)
    expect(first.baselinePt).toBeCloseTo(82.7, 1)
    expect(first.xPt).toBeCloseTo(90, 0)
  })

  it('applies legacy paragraph alignment, spacing, indents and line spacing', () => {
    const lines = pageLines(legacyBasic.pages[0])
    const first = lines.find((line) => line.text.startsWith('Legacy paragraph one'))!
    const second = lines.find((line) => line.text.startsWith('one line of the stored page width'))!
    expect(second.baselinePt - first.baselinePt).toBeCloseTo(14.35, 1)

    const centered = lines.find((line) => line.text.startsWith('Centred bold'))!
    const centeredRef = findRefLine(legacyBasicRef, 'Centred bold')
    expect(centered.baselinePt).toBeCloseTo(128.3, 1)
    expect(Math.abs(centered.xPt - centeredRef.xPt)).toBeLessThanOrEqual(0.5)

    const right = lines.find((line) => line.text.startsWith('Right aligned hanging'))!
    const rightRef = findRefLine(legacyBasicRef, 'Right aligned hanging')
    const rightEnd = lines.find((line) => line.text.startsWith('than one line.'))!
    const rightEndRef = findRefLine(legacyBasicRef, 'than one line.')
    expect(Math.abs(right.xPt - rightRef.xPt)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(rightEnd.xPt - rightEndRef.xPt)).toBeLessThanOrEqual(0.5)
    expect(rightEnd.xPt).toBeGreaterThan(right.xPt + 300)

    const justified = lines.find((line) => line.text.startsWith('Justified legacy'))!
    const justifiedRef = findRefLine(legacyBasicRef, 'Justified legacy')
    expect(Math.abs(justified.xPt - justifiedRef.xPt)).toBeLessThanOrEqual(0.5)
    expect(justified.fragments[0].xPt).toBeCloseTo(126, 0)
    const justifiedNext = lines.find((line) => line.text.startsWith('reference line breaks'))!
    expect(justifiedNext.baselinePt - justified.baselinePt).toBeCloseTo(20.15, 1)

    const exact = lines.find((line) => line.text.startsWith('Exact eighteen point'))!
    expect(exact.fragments[0].lineHeightPt).toBeCloseTo(18, 1)
    expect(exact.baselinePt).toBeCloseTo(270.5, 0)
  })

  it('applies legacy font family, size, bold, italic, underline and strike runs', () => {
    const fragments = legacyBasic.pages[0].fragments
    const bold = fragments.find((fragment) => fragment.text.includes('Centred bold'))!
    const italic = fragments.find((fragment) => fragment.text.includes('italic underlined'))!
    const struck = fragments.find((fragment) => fragment.text === 'struck')!
    expect(bold).toMatchObject({
      fontFamily: 'Calibri',
      fontSizePt: 14,
      bold: true,
      italic: false,
      underline: false,
      strike: false,
    })
    expect(italic).toMatchObject({
      fontFamily: 'Calibri',
      fontSizePt: 11,
      bold: false,
      italic: true,
      underline: true,
      strike: false,
    })
    expect(struck).toMatchObject({
      fontFamily: 'Calibri',
      fontSizePt: 11,
      bold: false,
      italic: false,
      underline: false,
      strike: true,
    })
  })

  it('wraps legacy text and breaks pages at the reference positions', () => {
    expect(legacyBasic.pages).toHaveLength(4)
    expect(comparePages(legacyBasic.pages, legacyBasicRef)).toEqual([])
    expect(lineAt(1, 'Explicit page break placed').text).toBe(
      'Explicit page break placed this paragraph on page two.',
    )
    expect(lineAt(2, 'Legacy399 ').text.startsWith('Legacy399 ')).toBe(true)
    expect(lineAt(3, 'Page break before starts').text).toBe(
      'Page break before starts this paragraph on a new page.',
    )
  })

  it('honors explicit page breaks and page break before in a legacy document', () => {
    const page2 = pageLines(legacyBasic.pages[1])[0]
    expect(page2.text).toContain('Explicit page break placed this paragraph on page two.')
    expect(page2.baselinePt).toBeCloseTo(82.7, 1)
    expect(page2.xPt).toBeCloseTo(90, 0)
    const page4 = pageLines(legacyBasic.pages[3])[0]
    expect(page4.text).toBe('Page break before starts this paragraph on a new page.')
    expect(page4.baselinePt).toBeCloseTo(82.7, 1)
    expect(page4.xPt).toBeCloseTo(90, 0)
  })
})

describe('legacy Word WordArt and line drawing layout', () => {
  it('keeps legacy layout around inline WordArt at reference positions', () => {
    expect(legacyWordArt.pages).toHaveLength(1)
    expect(legacyWordArt.notices).toEqual([])
    const fragment = legacyWordArt.pages[0].fragments.find((item) =>
      item.text.includes('WordArt Sample'),
    )!
    expect(fragment).toMatchObject({
      text: 'WordArt Sample',
      fontFamily: 'Arial',
      bold: true,
      color: '#0000ff',
      baselinePt: 128,
    })
    expect(fragment.lineHeightPt).toBeCloseTo(44.15, 1)
    expect(legacyWordArt.pages[0].fragments.some((item) => item.text.includes('[Picture]'))).toBe(
      false,
    )
    const lines = pageLines(legacyWordArt.pages[0])
    expect(
      lines.find((line) => line.text.includes('Left right of the picture.'))!.baselinePt,
    ).toBeCloseTo(164.5, 1)
    expect(lines.find((line) => line.text.includes('After the pictures.'))!.baselinePt).toBeCloseTo(
      234.5,
      1,
    )
  })

  it('draws anchored legacy line and arrow drawings at stored positions', () => {
    expect(legacyAnchoredLines.pages).toHaveLength(1)
    expect(legacyAnchoredLines.notices).toEqual([])
    const shapes = legacyAnchoredLines.pages[0].shapes
    const lines = shapes.filter(
      (shape): shape is LineShape => shape.kind === 'line' && shape.widthPt > 1,
    )
    expect(lines).toHaveLength(2)
    expect(lines[0]).toMatchObject({
      x1Pt: 89.85,
      y1Pt: 72.4,
      x2Pt: 89.85,
      y2Pt: 281.45,
      color: '#000000',
      widthPt: 2.25,
    })
    expect(lines[1]).toMatchObject({
      x1Pt: 472,
      y1Pt: 94.75,
      x2Pt: 472.15,
      y2Pt: 312.8,
      color: '#000000',
      widthPt: 2.25,
    })
    const polygons = shapes.filter((shape): shape is PolygonShape => shape.kind === 'polygon')
    expect(polygons).toHaveLength(1)
    expect(polygons[0].points[0]).toMatchObject({ xPt: 472.15, yPt: 312.8 })
    expect(polygons[0].color).toBe('#000000')
    expect(
      legacyAnchoredLines.pages[0].fragments.some((item) => item.text.includes('[Picture]')),
    ).toBe(false)
  })

  it('leaves legacy text flow unchanged around anchored line drawings', () => {
    const actual = pageLines(legacyAnchoredLines.pages[0]).map((line) => ({
      text: line.text,
      xPt: line.xPt,
      baselinePt: line.baselinePt,
    }))
    const original = pageLines(legacyAnchoredPictures.pages[0]).map((line) => ({
      text: line.text,
      xPt: line.xPt,
      baselinePt: line.baselinePt,
    }))
    expect(actual).toEqual(original)
  })
})

describe('legacy Word flow formatting layout', () => {
  const lines = () => pageLines(legacyFlowFormatting.pages[0])
  const find = (text: string) => lines().find((line) => line.text.includes(text))!

  it('keeps legacy text after empty paragraphs at reference positions', () => {
    expect(legacyFlowFormatting.pages).toHaveLength(1)
    expect(legacyFlowFormatting.notices).toEqual([])
    expect(find('Before mark.').baselinePt).toBeCloseTo(82.7, 1)
    expect(find('After mark.').baselinePt).toBeCloseTo(116.65, 1)
    expect(find('After mark.').baselinePt - find('Before mark.').baselinePt).toBeCloseTo(33.95, 1)
    expect(find('Final paragraph.').baselinePt).toBeCloseTo(209.35, 1)
  })

  it('sizes legacy empty paragraphs from their paragraph mark formatting', () => {
    const before = find('Before mark.')
    const after = find('After mark.')
    const emptyHeight = after.baselinePt - before.baselinePt - 14.48
    expect(emptyHeight).toBeCloseTo(19.47, 1)
    const paragraph = legacyFlowFormatting.pages[0].fragments.find((fragment) =>
      fragment.text.includes('After mark.'),
    )
    expect(paragraph).toBeDefined()
  })

  it('advances consecutive default tabs by one default interval each', () => {
    const tabbed = find('After three tabs.')
    expect(tabbed.xPt).toBeCloseTo(196.3, 1)
    expect((tabbed.xPt - 90) / 3).toBeCloseTo(35.433, 1)
  })

  it('lays out legacy Times New Roman and Arial lines at reference heights', () => {
    const timesOne = find('Times line one.')
    const timesTwo = find('Times line two.')
    const arialOne = find('Arial line one.')
    const arialTwo = find('Arial line two.')
    expect(timesOne.baselinePt).toBeCloseTo(147.7, 1)
    expect(timesTwo.baselinePt - timesOne.baselinePt).toBeCloseTo(17.25, 1)
    expect(arialOne.baselinePt).toBeCloseTo(180.4, 1)
    expect(arialTwo.baselinePt - arialOne.baselinePt).toBeCloseTo(14.75, 1)
  })
})

describe('legacy Word mixed row table layout', () => {
  const page = () => legacyTableMixedRows.pages[0]
  const rects = () => page().shapes.filter((shape): shape is RectShape => shape.kind === 'rect')
  const lines = () => page().shapes.filter((shape): shape is LineShape => shape.kind === 'line')

  it('keeps legacy table cell text, borders and shading inside their stored row columns', () => {
    expect(legacyTableMixedRows.pages).toHaveLength(1)
    expect(legacyTableMixedRows.notices).toEqual([])
    const headerRects = rects().filter((rect) => rect.color === '#d9e2f3' && rect.yPt < 100)
    expect(headerRects).toHaveLength(2)
    expect(headerRects[0].xPt).toBeCloseTo(120.6, 1)
    expect(headerRects[0].widthPt).toBeCloseTo(250.65, 1)
    expect(headerRects[1].xPt).toBeCloseTo(371.25, 1)
    expect(headerRects[1].widthPt).toBeCloseTo(226.35, 1)
    const wrappedRect = rects().find((rect) => rect.color === '#fff2cc')!
    expect(wrappedRect.xPt).toBeCloseTo(271.6, 1)
    expect(wrappedRect.widthPt).toBeCloseTo(186.8, 1)
    expect(wrappedRect.heightPt).toBeGreaterThan(30)
    const wrappedFragments = pageLines(page())
      .flatMap((line) => line.fragments)
      .filter((fragment) => fragment.xPt > 271 && fragment.xPt < 280)
    expect(wrappedFragments.map((fragment) => fragment.text)).toEqual([
      'Three wraps inside its stored column',
      'because this phrase is longer.',
    ])
    expect(wrappedFragments[0].xPt).toBeCloseTo(277, 1)
    expect(wrappedFragments[1].xPt).toBeCloseTo(277, 1)
    expect(wrappedFragments[1].baselinePt).toBeGreaterThan(wrappedFragments[0].baselinePt)

    const borders = lines()
    const headerLeft = borders.find(
      (line) =>
        Math.abs(line.x1Pt - 120.6) < 0.05 &&
        Math.abs(line.x2Pt - 120.6) < 0.05 &&
        Math.min(line.y1Pt, line.y2Pt) < 95 &&
        Math.max(line.y1Pt, line.y2Pt) > 116,
    )
    expect(headerLeft?.color).toBe('#404040')
    const headerTop = borders.find(
      (line) =>
        Math.abs(line.y1Pt - 94.35) < 0.05 &&
        Math.abs(line.y2Pt - 94.35) < 0.05 &&
        line.x1Pt < 121 &&
        line.x2Pt > 371,
    )
    expect(headerTop?.color).toBe('#404040')
    expect(
      borders.some(
        (line) =>
          Math.abs(line.x1Pt - 212.8) < 0.05 &&
          Math.abs(line.x2Pt - 271.6) < 0.05 &&
          Math.abs(line.y1Pt - 117.2) < 0.05,
      ),
    ).toBe(true)
  })

  it('shifts a legacy left-aligned table by its stored horizontal offset', () => {
    const lines = pageLines(page())
    const offsetHeader = lines.find((line) => line.text.startsWith('Header left'))!
    const plainHeader = lines.find((line) => line.text.startsWith('Merge header left'))!
    expect(offsetHeader.xPt).toBeCloseTo(126, 1)
    expect(offsetHeader.xPt - 90).toBeCloseTo(36, 1)
    expect(offsetHeader.xPt - plainHeader.xPt).toBeCloseTo(30.6, 1)
    const headerRect = rects().find((rect) => rect.color === '#d9e2f3' && rect.xPt < 130)!
    expect(headerRect.xPt).toBeCloseTo(90 + 36 - 5.4, 1)
  })

  it('spans a legacy vertical merge across rows with different column boundaries', () => {
    const merged = rects().find((rect) => rect.color === '#d9e2f3' && rect.xPt > 400)!
    expect(merged.xPt).toBeCloseTo(401.9, 1)
    expect(merged.widthPt).toBeCloseTo(165.2, 1)
    expect(merged.yPt).toBeCloseTo(198.9, 1)
    expect(merged.heightPt).toBeCloseTo(66.9, 1)
    const mergedLines = pageLines(page())
    expect(mergedLines.some((line) => line.text.includes('Merged side'))).toBe(true)
    expect(mergedLines.some((line) => line.text.includes('Merge two'))).toBe(true)
    expect(merged.yPt).toBeLessThan(209.7)
    expect(merged.yPt + merged.heightPt).toBeGreaterThan(254.25)
    expect(merged.yPt + merged.heightPt).toBeLessThan(276.55)
  })

  it('aligns legacy table content below a cross-row merge at reference positions', () => {
    const lines = pageLines(page())
    const find = (text: string) => lines.find((line) => line.text.includes(text))!
    expect(find('Merge two').baselinePt).toBeCloseTo(254.25, 1)
    expect(find('After one').baselinePt).toBeCloseTo(276.55, 1)
    expect(find('After one').baselinePt - find('Merge two').baselinePt).toBeLessThan(25)
    const fragmentX = (text: string) =>
      lines.flatMap((line) => line.fragments).find((fragment) => fragment.text.startsWith(text))!
        .xPt
    expect(fragmentX('After two')).toBeCloseTo(fragmentX('Body two'), 1)
    expect(fragmentX('After five')).toBeCloseTo(fragmentX('Merged side'), 1)
  })
})

describe('legacy Word table layout against the reference', () => {
  const page = () => pageLines(legacyTable.pages[0])

  it('draws legacy table cells side by side in their stored columns', () => {
    expect(legacyTable.pages).toHaveLength(1)
    expect(comparePages(legacyTable.pages, legacyTableRef)).toEqual([])
    expect(legacyTable.notices).toEqual([])
    const firstRow = page().find((line) => line.text.startsWith('Cell A1 wraps'))!
    const firstRowRef = findRefLine(legacyTableRef, 'Cell A1 wraps')
    expect(firstRow.fragments).toHaveLength(2)
    expect(firstRow.text).toContain('Cell B1 is centred')
    expect(firstRow.fragments[0].xPt).toBeCloseTo(95.4, 0)
    expect(Math.abs(firstRow.fragments[1].xPt - firstRowRef.spans[1].xPt)).toBeLessThanOrEqual(0.5)
    const secondRow = page().find((line) => line.text.startsWith('Cell A2'))!
    const cellB2 = secondRow.fragments.find((fragment) => fragment.text.startsWith('Cell B2'))!
    expect(cellB2.xPt).toBeCloseTo(275.4, 0)
  })

  it('wraps text inside a legacy table cell', () => {
    const lines = page()
    const firstCellLine = lines.find((line) => line.text.startsWith('Cell A1 wraps'))!
    const firstCellWrap = lines.find((line) => line.text === 'its narrower column.')!
    expect(Math.abs(firstCellWrap.baselinePt - 119.4)).toBeLessThanOrEqual(0.5)
    expect(firstCellWrap.xPt).toBeCloseTo(95.4, 0)
    expect(firstCellWrap.baselinePt).toBeGreaterThan(firstCellLine.baselinePt)

    const secondRow = lines.find((line) => line.text.startsWith('Cell A2'))!
    expect(Math.abs(secondRow.baselinePt - 141.7)).toBeLessThanOrEqual(0.5)
    const secondCellWrap = lines.find((line) =>
      line.text.startsWith('stores more text than fits on one line.'),
    )!
    expect(Math.abs(secondCellWrap.baselinePt - 156.05)).toBeLessThanOrEqual(0.5)
    expect(secondCellWrap.xPt).toBeCloseTo(275.4, 0)
    expect(secondCellWrap.baselinePt).toBeGreaterThan(secondRow.baselinePt)
  })

  it('keeps paragraphs before and after a legacy table in place', () => {
    const lines = page()
    const before = lines.find((line) => line.text === 'Before the legacy table.')!
    const after = lines.find((line) => line.text === 'After the legacy table.')!
    const firstCell = lines.find((line) => line.text.startsWith('Cell A1 wraps'))!
    const lastCellLine = lines.find((line) =>
      line.text.startsWith('stores more text than fits on one line.'),
    )!
    expect(Math.abs(before.baselinePt - 82.7)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(after.baselinePt - 178.35)).toBeLessThanOrEqual(0.5)
    expect(before.baselinePt).toBeLessThan(firstCell.baselinePt)
    expect(after.baselinePt).toBeGreaterThan(lastCellLine.baselinePt)
    expect(before.xPt).toBeCloseTo(90, 0)
    expect(after.xPt).toBeCloseTo(90, 0)
  })

  it('applies formatting inside legacy table cells', () => {
    const fragments = legacyTable.pages[0].fragments
    const bold = fragments.find((fragment) => fragment.text === 'bold')!
    const italic = fragments.find((fragment) => fragment.text === 'italic')!
    const centred = fragments.find((fragment) => fragment.text.startsWith('Cell B1'))!
    expect(bold).toMatchObject({ fontFamily: 'Calibri', fontSizePt: 11, bold: true, italic: false })
    expect(italic).toMatchObject({
      fontFamily: 'Calibri',
      fontSizePt: 11,
      bold: false,
      italic: true,
    })
    expect(italic.xPt).toBeGreaterThan(bold.xPt)
    const firstRowRef = findRefLine(legacyTableRef, 'Cell A1 wraps')
    expect(Math.abs(centred.xPt - firstRowRef.spans[1].xPt)).toBeLessThanOrEqual(0.5)
  })
})

describe('legacy Word table properties layout against the reference', () => {
  const page1 = () => pageLines(legacyTableProperties.pages[0])
  const page2 = () => pageLines(legacyTableProperties.pages[1])

  it('draws legacy table cell padding and stored row heights', () => {
    expect(legacyTableProperties.pages).toHaveLength(2)
    expect(legacyTableProperties.notices).toEqual([])
    expect(comparePages(legacyTableProperties.pages, legacyTablePropertiesRef)).toEqual([])

    const header = page1().find((line) => line.text === 'Item Qty Unit Total')!
    const headerRef = legacyTablePropertiesRef.pages[0].lines.find(
      (line) => line.text === 'Item Qty Unit Total',
    )!
    expect(header.fragments[0].xPt).toBeCloseTo(95.125, 1)
    expect(Math.abs(header.xPt - headerRef.xPt)).toBeLessThanOrEqual(0.5)
    const bottomCell = page2().find((line) => line.text === 'Bottom aligned')!
    expect(bottomCell.fragments[0].xPt).toBeCloseTo(260.075, 1)

    const storedTop = linesOf(legacyTableProperties, 1).find(
      (line) =>
        Math.abs(line.y1Pt - line.y2Pt) < 0.01 &&
        Math.abs(line.y1Pt - 159.15) < 0.05 &&
        Math.abs(line.x1Pt - 89.625) < 0.05,
    )
    const storedBottom = linesOf(legacyTableProperties, 1).find(
      (line) =>
        Math.abs(line.y1Pt - line.y2Pt) < 0.01 &&
        Math.abs(line.y1Pt - 201.9) < 0.05 &&
        Math.abs(line.x1Pt - 89.625) < 0.05,
    )
    expect(storedTop).toBeDefined()
    expect(storedBottom).toBeDefined()
    const rowHeightPt = storedBottom!.y1Pt - storedTop!.y1Pt
    expect(rowHeightPt).toBeGreaterThanOrEqual(720 / 20)
    expect(rowHeightPt).toBeCloseTo(42.75, 1)
  })

  it('draws legacy table borders and cell shading', () => {
    const headerShading = rectsOf(legacyTableProperties, 0, '#d9e2f3')
    expect(headerShading).toHaveLength(4)
    for (const rect of headerShading) {
      expect(rect.yPt).toBeCloseTo(94.35, 1)
      expect(rect.heightPt).toBeCloseTo(29.05, 1)
    }
    expect(rectsOf(legacyTableProperties, 0, '#fff2cc')).toHaveLength(1)
    const repeatedHeaderShading = rectsOf(legacyTableProperties, 1, '#d9e2f3')
    expect(repeatedHeaderShading).toHaveLength(4)
    for (const rect of repeatedHeaderShading) {
      expect(rect.yPt).toBeCloseTo(72, 1)
    }
    const subtotalShading = rectsOf(legacyTableProperties, 1, '#f2f2f2')
    expect(subtotalShading).toHaveLength(2)

    const page1Borders = linesOf(legacyTableProperties, 0)
    expect(page1Borders).toHaveLength(332)
    expect(page1Borders.every((line) => line.widthPt === 0.75)).toBe(true)
    expect(page1Borders.filter((line) => line.color === '#404040')).toHaveLength(45)
    expect(page1Borders.filter((line) => line.color === '#808080')).toHaveLength(287)
    const topBorder = page1Borders.find(
      (line) =>
        Math.abs(line.y1Pt - line.y2Pt) < 0.01 &&
        Math.abs(line.y1Pt - 94.35) < 0.05 &&
        Math.abs(line.x1Pt - 89.625) < 0.05,
    )
    expect(topBorder).toMatchObject({ color: '#404040', widthPt: 0.75 })
    const insideBorder = page1Borders.find(
      (line) =>
        Math.abs(line.y1Pt - line.y2Pt) < 0.01 &&
        Math.abs(line.y1Pt - 123.4) < 0.05 &&
        Math.abs(line.x1Pt - 89.625) < 0.05,
    )
    expect(insideBorder?.color).toBe('#808080')
    const page2Borders = linesOf(legacyTableProperties, 1)
    expect(page2Borders).toHaveLength(72)
    expect(page2Borders.filter((line) => line.color === '#404040')).toHaveLength(16)
    expect(page2Borders.filter((line) => line.color === '#808080')).toHaveLength(56)
  })

  it('spans and merges legacy table cells as stored', () => {
    const merged = rectsOf(legacyTableProperties, 0, '#fff2cc')
    expect(merged).toHaveLength(1)
    expect(merged[0].xPt).toBeCloseTo(89.65, 2)
    expect(merged[0].yPt).toBeCloseTo(239.6, 2)
    expect(merged[0].widthPt).toBeCloseTo(110, 2)
    expect(merged[0].heightPt).toBeCloseTo(58.1, 1)
    const page1Borders = linesOf(legacyTableProperties, 0)
    expect(
      page1Borders.filter(
        (line) =>
          Math.abs(line.y1Pt - line.y2Pt) < 0.01 &&
          Math.abs(line.y1Pt - 268.65) < 0.05 &&
          line.x1Pt < 199 &&
          line.x2Pt > 90,
      ),
    ).toEqual([])
    const mergedLeft = page1Borders.find(
      (line) =>
        Math.abs(line.x1Pt - 89.625) < 0.05 &&
        Math.abs(line.x2Pt - 89.625) < 0.05 &&
        Math.abs(line.y1Pt - 239.6) < 0.05 &&
        Math.abs(line.y2Pt - 297.7) < 0.05,
    )
    expect(mergedLeft).toMatchObject({ color: '#404040', widthPt: 0.75 })
    expect(page1().find((line) => line.text === 'Stock note: deliveries')).toBeDefined()
    expect(page1().find((line) => line.text === 'arrive on Tuesday.')).toBeDefined()

    const subtotalShading = rectsOf(legacyTableProperties, 1, '#f2f2f2')
    expect(subtotalShading).toHaveLength(2)
    expect(subtotalShading[0].xPt).toBeCloseTo(89.65, 2)
    expect(subtotalShading[0].widthPt).toBeCloseTo(255, 2)
    expect(subtotalShading[1].xPt).toBeCloseTo(344.65, 2)
    expect(subtotalShading[1].widthPt).toBeCloseTo(95, 2)
    const spanTop = linesOf(legacyTableProperties, 1).find(
      (line) =>
        Math.abs(line.y1Pt - line.y2Pt) < 0.01 &&
        Math.abs(line.y1Pt - 201.9) < 0.05 &&
        Math.abs(line.x1Pt - 89.625) < 0.05 &&
        Math.abs(line.x2Pt - 344.625) < 0.05,
    )
    expect(spanTop).toMatchObject({ color: '#808080', widthPt: 0.75 })
    const subtotal = page2().find((line) => line.text.startsWith('Subtotal for the spring order'))!
    expect(subtotal.fragments.map((fragment) => fragment.text)).toEqual([
      'Subtotal for the spring order',
      '389.05',
    ])
    expect(subtotal.fragments[1].xPt).toBeCloseTo(403.31, 1)
  })

  it('aligns legacy table cell content vertically as stored', () => {
    const lines = page2()
    const top = lines.find((line) => line.text.startsWith('Top aligned'))!
    const centre = lines.find((line) => line.text === 'Centred')!
    const bottom = lines.find((line) => line.text === 'Bottom aligned')!
    const reference = legacyTablePropertiesRef.pages[1].lines
    const topRef = reference.find((line) => line.text.startsWith('Top aligned'))!
    const centreRef = reference.find((line) => line.text === 'Centred')!
    const bottomRef = reference.find((line) => line.text === 'Bottom aligned')!
    expect(Math.abs(top.baselinePt - topRef.baselinePt)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(centre.baselinePt - centreRef.baselinePt)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(bottom.baselinePt - bottomRef.baselinePt)).toBeLessThanOrEqual(0.5)
    expect(top.baselinePt).toBeGreaterThan(159.15)
    expect(top.baselinePt).toBeLessThan(centre.baselinePt)
    expect(centre.baselinePt).toBeLessThan(bottom.baselinePt)
    expect(bottom.baselinePt).toBeLessThan(201.9)
    expect(lines.find((line) => line.text === 'Top aligned Default top')).toBeDefined()
  })

  it('repeats legacy table header rows on continuation pages', () => {
    const firstPageLines = page1()
    const secondPageLines = page2()
    expect(firstPageLines[1].text).toBe('Item Qty Unit Total')
    expect(secondPageLines[0].text).toBe('Item Qty Unit Total')
    const headerRef = legacyTablePropertiesRef.pages[1].lines[0]
    expect(Math.abs(secondPageLines[0].baselinePt - headerRef.baselinePt)).toBeLessThanOrEqual(0.5)
    expect(secondPageLines[0].fragments.map((fragment) => fragment.text)).toEqual([
      'Item',
      'Qty',
      'Unit',
      'Total',
    ])
    expect(secondPageLines[0].fragments.every((fragment) => fragment.bold)).toBe(true)
    expect(firstPageLines.some((line) => line.text.startsWith('Item 20'))).toBe(true)
    expect(secondPageLines.some((line) => line.text.startsWith('Item 21'))).toBe(true)
    const repeatedShading = rectsOf(legacyTableProperties, 1, '#d9e2f3')
    expect(repeatedShading).toHaveLength(4)
    expect(repeatedShading.every((rect) => Math.abs(rect.yPt - 72) < 0.05)).toBe(true)
  })

  it('keeps legacy table paragraphs around the table in place', () => {
    const before = page1()[0]
    const after = page2().find((line) => line.text === 'After the formatted table.')!
    const beforeRef = legacyTablePropertiesRef.pages[0].lines[0]
    const afterRef = legacyTablePropertiesRef.pages[1].lines.find(
      (line) => line.text === 'After the formatted table.',
    )!
    expect(before.text).toBe('Legacy formatted table follows.')
    expect(after.text).toBe('After the formatted table.')
    expect(Math.abs(before.xPt - beforeRef.xPt)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(before.baselinePt - beforeRef.baselinePt)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(after.xPt - afterRef.xPt)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(after.baselinePt - afterRef.baselinePt)).toBeLessThanOrEqual(0.5)
    expect(before.baselinePt).toBeLessThan(94.35)
    expect(after.baselinePt).toBeGreaterThan(230.95)
  })
})

describe('legacy Word list layout against the reference', () => {
  const page = () => pageLines(legacyLists.pages[0])

  it('draws legacy bullet markers at the stored list indent', () => {
    expect(legacyLists.pages).toHaveLength(1)
    expect(comparePages(legacyLists.pages, legacyListsRef)).toEqual([])
    expect(compareImages(legacyLists.pages, legacyListsRef)).toEqual([])
    expect(legacyLists.notices).toEqual([])
    const lines = page()
    const expected = ['First bullet', 'Second bullet', 'Third bullet']
    for (const [index, text] of expected.entries()) {
      const line = lines.find((candidate) => candidate.text.includes(text))!
      expect(line.text).toBe(`\u2022 ${text}`)
      expect(Math.abs(line.xPt - 108.1)).toBeLessThanOrEqual(0.5)
      expect(line.fragments).toHaveLength(2)
      expect(line.fragments[0]).toMatchObject({
        text: '\u2022',
        fontFamily: 'Calibri',
        fontSizePt: 11,
      })
      expect(Math.abs(line.fragments[1].xPt - 126.1)).toBeLessThanOrEqual(0.5)
      expect(Math.abs(line.baselinePt - (105.05 + index * 22.35))).toBeLessThanOrEqual(0.5)
    }
  })

  it('numbers legacy decimal list paragraphs from the stored start', () => {
    const lines = page()
    const expected = [
      ['2.', 'First number'],
      ['3.', 'Second number'],
      ['4.', 'Third number'],
    ]
    for (const [index, [marker, text]] of expected.entries()) {
      const line = lines.find((candidate) => candidate.text.includes(text))!
      expect(line.text).toBe(`${marker} ${text}`)
      expect(Math.abs(line.xPt - 108.1)).toBeLessThanOrEqual(0.5)
      expect(line.fragments).toHaveLength(2)
      expect(line.fragments[0]).toMatchObject({
        text: marker,
        fontFamily: 'Calibri',
        fontSizePt: 11,
      })
      expect(Math.abs(line.fragments[1].xPt - 126.1)).toBeLessThanOrEqual(0.5)
      expect(Math.abs(line.baselinePt - (194.45 + index * 22.35))).toBeLessThanOrEqual(0.5)
    }
  })

  it('keeps paragraphs around legacy lists in place', () => {
    const lines = page()
    const before = lines.find((line) => line.text === 'Before the legacy lists.')!
    const between = lines.find((line) => line.text === 'Between the legacy lists.')!
    const after = lines.find((line) => line.text === 'After the legacy lists.')!
    const firstBullet = lines.find((line) => line.text.includes('First bullet'))!
    const firstNumber = lines.find((line) => line.text.includes('First number'))!
    expect(Math.abs(before.baselinePt - 82.7)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(between.baselinePt - 172.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(after.baselinePt - 261.5)).toBeLessThanOrEqual(0.5)
    expect(before.baselinePt).toBeLessThan(firstBullet.baselinePt)
    expect(firstBullet.baselinePt).toBeLessThan(between.baselinePt)
    expect(between.baselinePt).toBeLessThan(firstNumber.baselinePt)
    expect(firstNumber.baselinePt).toBeLessThan(after.baselinePt)
    for (const line of [before, between, after]) expect(line.xPt).toBeCloseTo(90, 0)
  })
})

describe('legacy multi-level list layout against the reference', () => {
  const page = () => pageLines(legacyListLevels.pages[0])

  it('draws nested legacy list levels at their stored indents', () => {
    expect(legacyListLevels.pages).toHaveLength(1)
    expect(comparePages(legacyListLevels.pages, legacyListLevelsRef)).toEqual([])
    expect(compareImages(legacyListLevels.pages, legacyListLevelsRef)).toEqual([])
    expect(legacyListLevels.notices).toEqual([])
    const lines = page()
    const top = lines.find((line) => line.text.includes('Top one'))!
    const sub = lines.find((line) => line.text.includes('Sub one'))!
    const subsub = lines.find((line) => line.text.includes('Subsub one'))!
    expect(Math.abs(top.xPt - 108.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(sub.xPt - 126.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(subsub.xPt - 144.1)).toBeLessThanOrEqual(0.5)
    expect(sub.fragments).toHaveLength(2)
    expect(sub.fragments[1].xPt).toBeCloseTo(162, 0)
    expect(subsub.fragments).toHaveLength(2)
    expect(subsub.fragments[1].xPt).toBeCloseTo(198, 0)
  })

  it('resolves legacy level placeholders from running counters', () => {
    const lines = page()
    expect(lines.find((line) => line.text.includes('Top one'))!.text).toBe('1. Top one')
    expect(lines.find((line) => line.text.includes('Sub one'))!.text).toBe('1.a. Sub one')
    expect(lines.find((line) => line.text.includes('Subsub one'))!.text).toBe('1.a.i. Subsub one')
    expect(lines.find((line) => line.text.includes('Sub two'))!.text).toBe('1.b. Sub two')
    expect(lines.find((line) => line.text.includes('Sub three'))!.text).toBe('2.a. Sub three')
  })

  it('formats legacy upper and lower Roman and letter markers', () => {
    const lines = page()
    expect(lines.find((line) => line.text.includes('Roman four'))!.text).toBe('IV. Roman four')
    expect(lines.find((line) => line.text.includes('Roman five'))!.text).toBe('V. Roman five')
    expect(lines.find((line) => line.text.includes('Sub letter A'))!.text).toBe('A) Sub letter A')
    for (const marker of ['1.a.', '1.a.i.', 'IV.', 'A)']) {
      const fragment = legacyListLevels.pages[0].fragments.find(
        (candidate) => candidate.text === marker,
      )!
      expect(fragment).toMatchObject({ fontFamily: 'Calibri', fontSizePt: 11 })
    }
  })

  it('resets deeper legacy list counters when a higher level advances', () => {
    const lines = page()
    const topTwoIndex = lines.findIndex((line) => line.text === '2. Top two')
    const subThree = lines[topTwoIndex + 1]
    expect(subThree.text).toBe('2.a. Sub three')
    const subsubIndex = lines.findIndex((line) => line.text.includes('Subsub one'))
    expect(lines[subsubIndex + 1].text).toBe('1.b. Sub two')
  })

  it('keeps paragraphs around multi-level lists in place', () => {
    const lines = page()
    const before = lines.find((line) => line.text === 'Before multilevel lists.')!
    const between = lines.find((line) => line.text === 'Between the lists.')!
    const after = lines.find((line) => line.text === 'After the lists.')!
    expect(Math.abs(before.baselinePt - 82.7)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(between.baselinePt - 239.15)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(after.baselinePt - 328.55)).toBeLessThanOrEqual(0.5)
    expect(lines.find((line) => line.text === '1. Top one')!.baselinePt).toBeGreaterThan(
      before.baselinePt,
    )
    expect(lines.find((line) => line.text === 'IV. Roman four')!.baselinePt).toBeGreaterThan(
      between.baselinePt,
    )
  })
})

describe('legacy list suffix and legal layout against the reference', () => {
  const page = () => pageLines(legacyListLabels.pages[0])

  it('keeps legacy text layout unchanged around list suffixes', () => {
    expect(legacyListLabels.pages).toHaveLength(1)
    expect(legacyListLabels.notices).toEqual([])
    expect(comparePages(legacyListLabels.pages, legacyListLabelsRef)).toEqual([])
    expect(page().map((line) => line.text)).toEqual(
      legacyListLabelsRef.pages[0].lines.map((line) => line.text),
    )
    const lines = page()
    const space = lines.find((line) => line.text === 'a. Space suffix item')!
    expect(space.xPt).toBeCloseTo(108.1, 0)
    expect(space.fragments).toHaveLength(1)
    expect(space.fragments[0].text).toBe('a. Space suffix item')
    const spaceWrapStart = lines.find((line) => line.text.startsWith('b. Space suffix wraps'))!
    const spaceWrapEnd = lines.find(
      (line) => line.text === 'starts at the stored list text indent.',
    )!
    expect(spaceWrapStart.xPt).toBeCloseTo(108.1, 0)
    expect(spaceWrapEnd.xPt).toBeCloseTo(126.1, 0)
    const nothing = lines.find((line) => line.text === 'b.aNothing suffix item')!
    expect(nothing.xPt).toBeCloseTo(126.1, 0)
    expect(nothing.fragments).toHaveLength(1)
    expect(nothing.fragments[0].text).toBe('b.aNothing suffix item')
    const nothingWrapEnd = lines.find(
      (line) => line.text === 'line starts at the stored list text indent.',
    )!
    expect(nothingWrapEnd.xPt).toBeCloseTo(162.1, 0)
    const tabbed = lines.find((line) => line.text === 'a. Letter outer root')!
    expect(tabbed.fragments).toHaveLength(2)
    expect(tabbed.fragments[0]).toMatchObject({ text: 'a.' })
    expect(tabbed.fragments[0].xPt).toBeCloseTo(108.1, 0)
    expect(tabbed.fragments[1].text).toBe('Letter outer root')
    expect(tabbed.fragments[1].xPt).toBeCloseTo(126.1, 0)
  })

  it('keeps legacy text layout unchanged around legal numbering', () => {
    expect(legacyListLabels.pages).toHaveLength(1)
    expect(legacyListLabels.notices).toEqual([])
    expect(comparePages(legacyListLabels.pages, legacyListLabelsRef)).toEqual([])
    const lines = page()
    const legalOne = lines.find((line) => line.text === '1.1. Legal nested one')!
    const legalTwo = lines.find((line) => line.text === '1.2. Legal nested two')!
    const legalUnderSecond = lines.find((line) => line.text === '2.1. Legal nested under second')!
    for (const line of [legalOne, legalTwo, legalUnderSecond]) {
      expect(line.fragments).toHaveLength(2)
      expect(line.fragments[0].xPt).toBeCloseTo(126.1, 0)
      expect(line.fragments[1].xPt).toBeCloseTo(162.1, 0)
    }
    expect(legalOne.fragments[0].text).toBe('1.1.')
    expect(legalTwo.fragments[0].text).toBe('1.2.')
    expect(legalUnderSecond.fragments[0].text).toBe('2.1.')
    expect(lines.find((line) => line.text === 'a. Letter outer root')!.fragments[0].text).toBe('a.')
    expect(lines.find((line) => line.text === 'b. Letter outer second')!.fragments[0].text).toBe(
      'b.',
    )
  })
})

describe('legacy list ordinal and text format layout against the reference', () => {
  const allLines = () => legacyListTextFormats.pages.flatMap((page) => pageLines(page))
  const lineOf = (text: string) => allLines().find((line) => line.text === text)!
  const lineStarting = (prefix: string) => allLines().find((line) => line.text.startsWith(prefix))!

  it('draws legacy ordinal list markers with correct suffixes', () => {
    expect(legacyListTextFormats.pages).toHaveLength(2)
    expect(legacyListTextFormats.notices).toEqual([])
    expect(lineOf('1st First ordinal item')).toBeDefined()
    expect(lineOf('2nd Second ordinal item')).toBeDefined()
    expect(lineOf('3rd Third ordinal item')).toBeDefined()
    expect(lineOf('11th Eleventh ordinal item')).toBeDefined()
    expect(lineOf('12th Twelfth ordinal item')).toBeDefined()
    expect(lineOf('13th Thirteenth ordinal item')).toBeDefined()
    expect(lineOf('21st Twenty-first ordinal item')).toBeDefined()
    expect(lineOf('22nd Twenty-second ordinal item')).toBeDefined()
    expect(lineStarting('101st One hundred first ordinal item')).toBeDefined()
  })

  it('draws legacy cardinal text list markers in title-case English words', () => {
    const texts = allLines().map((line) => line.text)
    expect(texts).toContain('One One item')
    expect(texts).toContain('Two Two item')
    expect(texts).toContain('Three Three item')
    expect(texts).toContain('Twenty-one Twenty-one item')
    expect(texts).toContain('Twenty-two Twenty-two item')
    expect(texts).toContain('One hundred One hundred item')
    expect(texts).toContain('One hundred one One hundred one item')
    expect(texts).toContain('One thousand One thousand item')
  })

  it('draws legacy ordinal text list markers with the final word ordinalized', () => {
    const texts = allLines().map((line) => line.text)
    expect(texts).toContain('First First word item')
    expect(texts).toContain('Second Second word item')
    expect(texts).toContain('Third Third word item')
    expect(texts).toContain('Eleventh Eleventh word item')
    expect(texts).toContain('Twelfth Twelfth word item')
    expect(texts).toContain('Thirteenth Thirteenth word item')
    expect(texts).toContain('Twentieth Twentieth word item')
    expect(texts).toContain('Twenty-first Twenty-first word item')
    expect(texts).toContain('Twenty-second Twenty-second word item')
    expect(texts).toContain('One hundredth One hundredth word item')
    expect(texts).toContain('One hundred first One hundred first word item')
    expect(texts).toContain('One thousandth One thousandth word item')
  })

  it('keeps legacy list indentation and suffix spacing for text number markers', () => {
    const first = lineOf('1st First ordinal item')
    expect(first.xPt).toBeCloseTo(108.1, 0)
    expect(first.fragments).toHaveLength(1)
    expect(first.fragments[0]).toMatchObject({
      fontFamily: 'Calibri',
      fontSizePt: 11,
      text: '1st First ordinal item',
    })
    const wrappedStart = lineStarting('101st One hundred first ordinal item')
    const wrappedEnd = lineOf('stored list text indent.')
    expect(wrappedStart.xPt).toBeCloseTo(108.1, 0)
    expect(wrappedEnd.xPt).toBeCloseTo(126.1, 0)
    expect(lineOf('Twenty-one Twenty-one item').xPt).toBeCloseTo(108.1, 0)
    expect(lineOf('One hundredth One hundredth word item').xPt).toBeCloseTo(108.1, 0)
  })

  it('keeps legacy page layout unchanged around text-format list markers', () => {
    expect(legacyListTextFormats.notices).toEqual([])
    expect(comparePages(legacyListTextFormats.pages, legacyListTextFormatsRef)).toEqual([])
    expect(compareImages(legacyListTextFormats.pages, legacyListTextFormatsRef)).toEqual([])
    expect(
      legacyListTextFormats.pages.map((page) => pageLines(page).map((line) => line.text)),
    ).toEqual(legacyListTextFormatsRef.pages.map((page) => page.lines.map((line) => line.text)))
  })
})

describe('legacy Word table merged-row split layout against the reference', () => {
  it('splits legacy table rows with vertically merged cells across pages', () => {
    expect(legacyTableMergeSplit.pages).toHaveLength(3)
    expect(legacyTableMergeSplit.notices).toEqual([])
    const page1 = pageLines(legacyTableMergeSplit.pages[0])
    const page2 = pageLines(legacyTableMergeSplit.pages[1])
    const page3 = pageLines(legacyTableMergeSplit.pages[2])
    expect(page1).toHaveLength(28)
    expect(page1[0].text).toBe('Before merge table.')
    expect(page1[1].text).toBe('Merged top Split line 1.')
    expect(page1[1].fragments[0].xPt).toBeCloseTo(95.15, 1)
    expect(page1[1].fragments[1].xPt).toBeCloseTo(255.15, 1)
    expect(page1[27].text).toBe('Split line 27.')
    expect(page1[27].baselinePt).toBeCloseTo(686.65, 1)
    expect(page2).toHaveLength(28)
    expect(page2[0].text).toBe('Split line 28.')
    expect(page2[0].baselinePt).toBeCloseTo(83.2, 1)
    expect(page2[27].text).toBe('Split line 55.')
    expect(page2[27].baselinePt).toBeCloseTo(686.65, 1)
    expect(page3).toHaveLength(4)
    expect(page3[0].text).toBe('Split line 56.')
    expect(page3[1].text).toBe('Second right')
    expect(page3[1].baselinePt).toBeCloseTo(106, 1)
    expect(page3[2].text).toBe('After merge left After merge right')
    expect(page3[3].text).toBe('After merge table.')
  })

  it('continues legacy merged cell borders and shading across split pages', () => {
    for (const pageIndex of [0, 1, 2]) {
      const mergedShading = rectsOf(legacyTableMergeSplit, pageIndex, '#d9e2f3')
      expect(mergedShading.length).toBeGreaterThan(0)
      expect(mergedShading[0].xPt).toBeCloseTo(89.75, 1)
      expect(mergedShading[0].widthPt).toBeCloseTo(160, 1)
      expect(linesOf(legacyTableMergeSplit, pageIndex).length).toBeGreaterThan(0)
    }
    for (const pageIndex of [0, 1]) {
      const splitShading = rectsOf(legacyTableMergeSplit, pageIndex, '#fff2cc')
      expect(splitShading).toHaveLength(1)
      expect(splitShading[0].xPt).toBeCloseTo(249.75, 1)
      expect(splitShading[0].widthPt).toBeCloseTo(240, 1)
    }
    const lastMerged = rectsOf(legacyTableMergeSplit, 2, '#d9e2f3')
    expect(
      lastMerged[lastMerged.length - 1].yPt + lastMerged[lastMerged.length - 1].heightPt,
    ).toBeCloseTo(117.6, 1)
  })

  it('keeps legacy table rows around merged row splits at reference positions', () => {
    expect(legacyTableMergeSplit.pages).toHaveLength(3)
    expect(legacyTableMergeSplit.notices).toEqual([])
    expect(comparePages(legacyTableMergeSplit.pages, legacyTableMergeSplitRef)).toEqual([])
    expect(compareImages(legacyTableMergeSplit.pages, legacyTableMergeSplitRef)).toEqual([])
    expect(
      legacyTableMergeSplit.pages.map((page) => pageLines(page).map((line) => line.text)),
    ).toEqual(legacyTableMergeSplitRef.pages.map((page) => page.lines.map((line) => line.text)))
  })
})

describe('legacy Word header and footer layout against the reference', () => {
  it('draws legacy default headers and footers at stored distances', () => {
    expect(legacyHeaderFooter.pages).toHaveLength(2)
    expect(comparePages(legacyHeaderFooter.pages, legacyHeaderFooterRef)).toEqual([])
    expect(compareImages(legacyHeaderFooter.pages, legacyHeaderFooterRef)).toEqual([])
    expect(legacyHeaderFooter.notices).toEqual([])
    for (const [index, page] of legacyHeaderFooter.pages.entries()) {
      const lines = pageLines(page)
      const header = lines.find((line) => line.text === 'Legacy header')!
      const footer = lines.find((line) => line.text === `Page ${index + 1} of 2`)!
      expect(Math.abs(header.baselinePt - 39.05)).toBeLessThanOrEqual(0.5)
      expect(header.xPt).toBeCloseTo(282.45, 0)
      expect(footer.baselinePt).toBeCloseTo(737.9, 0)
      expect(footer.xPt).toBeCloseTo(490.9, 0)
      expect(header.fragments[0]).toMatchObject({
        text: 'Legacy header',
        fontFamily: 'Calibri',
        fontSizePt: 11,
        bold: true,
      })
      expect(footer.fragments[0]).toMatchObject({
        fontFamily: 'Calibri',
        fontSizePt: 11,
      })
    }
  })

  it('resolves PAGE and NUMPAGES fields in legacy headers and footers', () => {
    const footers = legacyHeaderFooter.pages.map(
      (page) => pageLines(page).find((line) => line.text.startsWith('Page '))?.text ?? '',
    )
    expect(footers).toEqual(['Page 1 of 2', 'Page 2 of 2'])
    const variantFooters = legacyHeaderVariants.pages.map(
      (page) => pageLines(page).find((line) => line.text.includes('footer - Page '))?.text ?? '',
    )
    expect(variantFooters).toEqual([
      'First footer - Page 1 of 3',
      'Even footer - Page 2 of 3',
      'Default footer - Page 3 of 3',
    ])
  })

  it('selects legacy first-page and even-page headers and footers', () => {
    expect(legacyHeaderVariants.pages).toHaveLength(3)
    expect(comparePages(legacyHeaderVariants.pages, legacyHeaderVariantsRef)).toEqual([])
    expect(compareImages(legacyHeaderVariants.pages, legacyHeaderVariantsRef)).toEqual([])
    expect(legacyHeaderVariants.notices).toEqual([])
    const headers = legacyHeaderVariants.pages.map(
      (page) => pageLines(page).find((line) => line.text.endsWith('legacy header'))?.text ?? '',
    )
    expect(headers).toEqual(['First legacy header', 'Even legacy header', 'Default legacy header'])
    const pageLinesByPage = legacyHeaderVariants.pages.map((page) => pageLines(page))
    const firstHeader = pageLinesByPage[0].find((line) => line.text === 'First legacy header')!
    const evenHeader = pageLinesByPage[1].find((line) => line.text === 'Even legacy header')!
    const defaultHeader = pageLinesByPage[2].find((line) => line.text === 'Default legacy header')!
    const firstFooter = pageLinesByPage[0].find((line) => line.text.startsWith('First footer'))!
    const evenFooter = pageLinesByPage[1].find((line) => line.text.startsWith('Even footer'))!
    const defaultFooter = pageLinesByPage[2].find((line) => line.text.startsWith('Default footer'))!
    expect(firstHeader.xPt).toBeCloseTo(456.05, 0)
    expect(firstHeader.fragments[0]).toMatchObject({ italic: true })
    expect(evenHeader.xPt).toBeCloseTo(90.1, 0)
    expect(defaultHeader.xPt).toBeCloseTo(266.35, 0)
    expect(firstFooter.xPt).toBeCloseTo(432.7, 0)
    expect(evenFooter.xPt).toBeCloseTo(90.1, 0)
    expect(defaultFooter.xPt).toBeCloseTo(254.65, 0)
    for (const header of [firstHeader, evenHeader, defaultHeader]) {
      expect(Math.abs(header.baselinePt - 39.05)).toBeLessThanOrEqual(0.5)
    }
    for (const footer of [firstFooter, evenFooter, defaultFooter]) {
      expect(footer.baselinePt).toBeCloseTo(737.9, 0)
    }
  })
})

describe('legacy Word multi-section layout against the reference', () => {
  const linesOn = (pageIndex: number) => pageLines(legacySections.pages[pageIndex])
  const lineOn = (pageIndex: number, text: string) =>
    linesOn(pageIndex).find((line) => line.text === text)!

  it('starts each legacy next-page section on a new page with its stored geometry', () => {
    expect(legacySections.pages).toHaveLength(4)
    expect(comparePages(legacySections.pages, legacySectionsRef)).toEqual([])
    expect(compareImages(legacySections.pages, legacySectionsRef)).toEqual([])
    expect(legacySections.notices).toEqual([])
    expect(legacySections.pages[0].widthPt).toBeCloseTo(595.3, 1)
    expect(legacySections.pages[0].heightPt).toBeCloseTo(841.9, 1)
    expect(legacySections.pages[1].widthPt).toBeCloseTo(841.9, 1)
    expect(legacySections.pages[1].heightPt).toBeCloseTo(595.3, 1)
    expect(legacySections.pages[2].widthPt).toBeCloseTo(841.9, 1)
    expect(legacySections.pages[2].heightPt).toBeCloseTo(595.3, 1)
    expect(legacySections.pages[3].widthPt).toBeCloseTo(595.3, 1)
    expect(legacySections.pages[3].heightPt).toBeCloseTo(841.9, 1)
    const bodies = [
      ['Legacy section one page.', 82.7],
      ['Legacy section two page one.', 69.0],
      ['Legacy section two page two.', 69.0],
      ['Legacy section three page.', 82.7],
    ] as const
    for (const [pageIndex, [text, baseline]] of bodies.entries()) {
      const line = lineOn(pageIndex, text)
      expect(Math.abs(line.baselinePt - baseline)).toBeLessThanOrEqual(0.5)
      expect(line.xPt).toBeCloseTo(90, 0)
    }
  })

  it("draws each legacy section's stored headers and footers at its stored distances", () => {
    const headers = [
      'Legacy section one header',
      'Legacy section two first header',
      'Legacy section two default header',
      'Legacy section two default header',
    ]
    const footers = [
      'Section one footer - Page 1 of 4',
      'Section two first footer - Page 2 of 4',
      'Section two default footer - Page 3 of 4',
      'Section two default footer - Page 4 of 4',
    ]
    const headerBaselines = [39.05, 46.7, 46.7, 55.7]
    const footerBaselines = [787.8, 533.7, 533.7, 790.3]
    for (let pageIndex = 0; pageIndex < 4; pageIndex += 1) {
      const header = lineOn(pageIndex, headers[pageIndex])
      const footer = lineOn(pageIndex, footers[pageIndex])
      expect(Math.abs(header.baselinePt - headerBaselines[pageIndex])).toBeLessThanOrEqual(0.5)
      expect(Math.abs(footer.baselinePt - footerBaselines[pageIndex])).toBeLessThanOrEqual(0.5)
    }
    expect(lineOn(0, 'Legacy section one header').fragments[0]).toMatchObject({ bold: true })
    expect(lineOn(1, 'Legacy section two first header').fragments[0]).toMatchObject({
      italic: true,
    })
    expect(lineOn(0, 'Legacy section one header').xPt).toBeGreaterThan(200)
    expect(lineOn(1, 'Legacy section two first header').xPt).toBeGreaterThan(600)
    expect(lineOn(3, 'Legacy section two default header').xPt).toBeGreaterThan(200)
  })

  it('counts page fields across legacy sections', () => {
    expect(
      legacySections.pages.map(
        (_, pageIndex) =>
          linesOn(pageIndex).find((line) => line.text.includes('footer - Page '))?.text ?? '',
      ),
    ).toEqual([
      'Section one footer - Page 1 of 4',
      'Section two first footer - Page 2 of 4',
      'Section two default footer - Page 3 of 4',
      'Section two default footer - Page 4 of 4',
    ])
  })
})

describe('legacy header and footer table flow fallback', () => {
  const patchUtf16 = (bytes: Uint8Array, from: string, to: string): Uint8Array => {
    const needle = new Uint8Array(from.length * 2)
    for (let index = 0; index < from.length; index += 1) {
      const code = from.charCodeAt(index)
      needle[index * 2] = code & 0xff
      needle[index * 2 + 1] = code >> 8
    }
    const at = findBytes(bytes, needle)
    expect(at).toBeGreaterThanOrEqual(0)
    const copy = bytes.slice()
    for (let index = 0; index < to.length; index += 1) {
      const code = to.charCodeAt(index)
      copy[at + index * 2] = code & 0xff
      copy[at + index * 2 + 1] = code >> 8
    }
    return copy
  }
  const patchedFixture = (header: string, footer: string) =>
    patchUtf16(
      patchUtf16(loadFixture('legacy-header-footer.doc').slice(), 'Legacy header', header),
      'Page ',
      footer,
    )
  const linesOf = (result: LayoutResult) => pageLines(result.pages[0]).map((line) => line.text)

  it('draws legacy header and footer table cell text in story order', async () => {
    const result = await layoutDocument(patchedFixture('Legacy\x07header', 'P\x07age'), fonts)
    expect(result.notices).toEqual([])
    const lines = linesOf(result)
    const legacyIndex = lines.indexOf('Legacy')
    const headerIndex = lines.indexOf('header')
    expect(legacyIndex).toBeGreaterThanOrEqual(0)
    expect(headerIndex).toBeGreaterThan(legacyIndex)
    const paIndex = lines.indexOf('P')
    expect(paIndex).toBeGreaterThanOrEqual(0)
    expect(lines.slice(paIndex + 1).some((line) => line.startsWith('age'))).toBe(true)
  })

  it('skips blank legacy header and footer table delimiter paragraphs', async () => {
    const result = await layoutDocument(patchedFixture('Legacy\x07\x07heade', '\x07Page'), fonts)
    expect(result.notices).toEqual([])
    const lines = linesOf(result)
    expect(lines).toContain('Legacy')
    expect(lines).toContain('heade')
    expect(lines.filter((line) => line === '')).toHaveLength(0)
    expect(lines.some((line) => line.startsWith('Page'))).toBe(true)
  })

  it('draws supported legacy header and footer tables without a skipped-content notice', async () => {
    const result = await layoutDocument(patchedFixture('Legacy\x07header', 'P\x07age'), fonts)
    expect(result.notices).toEqual([])
  })
})

describe('legacy Word continuous and parity section breaks', () => {
  const sepxHex =
    '3c300040500000425002001fb0822e20b0c64121b0080722b0a00517b037022390a00518b052032490a0053250000031906400307000000000335000002832000e3000'
  const patchedBreak = (code: number) => {
    const bytes = loadFixture('legacy-sections.doc').slice()
    const sepx = Uint8Array.from(
      (sepxHex.match(/../g) ?? []).map((byte) => Number.parseInt(byte, 16)),
    )
    const at = findBytes(bytes, sepx)
    expect(at).toBeGreaterThanOrEqual(0)
    const end = at + sepx.length
    bytes[end - 3] = 0x09
    bytes[end - 2] = 0x30
    bytes[end - 1] = code
    return bytes
  }
  const linesOf = (result: LayoutResult, pageIndex: number) =>
    pageLines(result.pages[pageIndex]).map((line) => line.text)

  it('continues legacy continuous sections on the current page', async () => {
    const result = await layoutDocument(patchedBreak(0x00), fonts)
    expect(result.notices).toEqual([])
    expect(linesOf(result, 0)).toContain('Legacy section one page.')
    expect(linesOf(result, 0)).toContain('Legacy section two page one.')
  })

  it('starts legacy next-column sections on the next page', async () => {
    const result = await layoutDocument(patchedBreak(0x02), fonts)
    expect(result.notices).toEqual([])
    expect(result.pages).toHaveLength(4)
    expect(linesOf(result, 0)).toContain('Legacy section one page.')
    expect(linesOf(result, 1)).toContain('Legacy section two page one.')
    expect(linesOf(result, 1).at(-1)).toBe('Section two first footer - Page 2 of 4')
    expect(linesOf(result, 3)).toContain('Legacy section three page.')
  })

  it('keeps legacy next-column section page setup and headers', async () => {
    const result = await layoutDocument(patchedBreak(0x02), fonts)
    expect(result.pages).toHaveLength(4)
    expect(result.pages[0].widthPt).toBeCloseTo(595.3, 1)
    expect(result.pages[1].widthPt).toBeCloseTo(841.9, 1)
    expect(linesOf(result, 1)[0]).toBe('Legacy section two first header')
    expect(linesOf(result, 1).at(-1)).toBe('Section two first footer - Page 2 of 4')
    expect(result.pages.map((_, pageIndex) => linesOf(result, pageIndex).at(-1))).toEqual([
      'Section one footer - Page 1 of 4',
      'Section two first footer - Page 2 of 4',
      'Section two default footer - Page 3 of 4',
      'Section two default footer - Page 4 of 4',
    ])
  })

  it('draws supported legacy next-column section breaks without a skipped-content notice', async () => {
    const result = await layoutDocument(patchedBreak(0x02), fonts)
    expect(result.notices).toEqual([])
  })

  it('draws legacy unknown section break codes as next page sections without a notice', async () => {
    const result = await layoutDocument(patchedBreak(0x05), fonts)
    expect(result.notices).toEqual([])
    expect(result.pages).toHaveLength(4)
    expect(linesOf(result, 0)).toContain('Legacy section one page.')
    expect(linesOf(result, 1)).toContain('Legacy section two page one.')
    expect(linesOf(result, 1)[0]).toBe('Legacy section two first header')
    expect(linesOf(result, 1).at(-1)).toBe('Section two first footer - Page 2 of 4')
  })

  it('starts legacy even-page sections on the next even page', async () => {
    const result = await layoutDocument(patchedBreak(0x03), fonts)
    expect(result.notices).toEqual([])
    expect(result.pages).toHaveLength(4)
    expect(linesOf(result, 0)).toContain('Legacy section one page.')
    expect(linesOf(result, 1)).toContain('Legacy section two page one.')
    expect(linesOf(result, 1).at(-1)).toBe('Section two first footer - Page 2 of 4')
  })

  it('starts legacy odd-page sections on the next odd page', async () => {
    const result = await layoutDocument(patchedBreak(0x04), fonts)
    expect(result.notices).toEqual([])
    expect(result.pages).toHaveLength(5)
    expect(linesOf(result, 0)).toContain('Legacy section one page.')
    expect(linesOf(result, 1)).toEqual([
      'Legacy section one header',
      'Section one footer - Page 2 of 5',
    ])
    expect(linesOf(result, 2)).toContain('Legacy section two page one.')
    expect(linesOf(result, 2).at(-1)).toBe('Section two first footer - Page 3 of 5')
    expect(linesOf(result, 4).at(-1)).toBe('Section two default footer - Page 5 of 5')
  })

  it('keeps legacy page setup and headers across legacy continuous and parity sections', async () => {
    const result = await layoutDocument(patchedBreak(0x04), fonts)
    expect(result.pages).toHaveLength(5)
    expect(result.pages[0].widthPt).toBeCloseTo(595.3, 1)
    expect(result.pages[1].widthPt).toBeCloseTo(595.3, 1)
    expect(result.pages[2].widthPt).toBeCloseTo(841.9, 1)
    expect(linesOf(result, 1)).toEqual([
      'Legacy section one header',
      'Section one footer - Page 2 of 5',
    ])
  })

  it('keeps legacy page numbers and total page counts across legacy parity sections', async () => {
    const result = await layoutDocument(patchedBreak(0x04), fonts)
    expect(result.pages.map((_, pageIndex) => linesOf(result, pageIndex).at(-1))).toEqual([
      'Section one footer - Page 1 of 5',
      'Section one footer - Page 2 of 5',
      'Section two first footer - Page 3 of 5',
      'Section two default footer - Page 4 of 5',
      'Section two default footer - Page 5 of 5',
    ])
  })

  it('draws supported legacy continuous, even-page and odd-page section breaks without a skipped-content notice', async () => {
    for (const code of [0x00, 0x03, 0x04]) {
      const result = await layoutDocument(patchedBreak(code), fonts)
      expect(result.notices).toEqual([])
    }
  })
})

describe('legacy column break fallback', () => {
  const patchText = (bytes: Uint8Array, from: string, to: string): Uint8Array => {
    const needle = new Uint8Array(from.length * 2)
    for (let index = 0; index < from.length; index += 1) {
      const code = from.charCodeAt(index)
      needle[index * 2] = code & 0xff
      needle[index * 2 + 1] = code >> 8
    }
    const at = findBytes(bytes, needle)
    expect(at).toBeGreaterThanOrEqual(0)
    const copy = bytes.slice()
    for (let index = 0; index < to.length; index += 1) {
      const code = to.charCodeAt(index)
      copy[at + index * 2] = code & 0xff
      copy[at + index * 2 + 1] = code >> 8
    }
    return copy
  }
  const bodyFixture = () =>
    patchText(
      loadFixture('legacy-basic.doc').slice(),
      'Legacy paragraph one',
      'Legacy\x0eparagraph one',
    )
  const storyFixture = () =>
    patchText(
      patchText(
        loadFixture('legacy-header-footer.doc').slice(),
        'Legacy header',
        'Legacy\x0eheader',
      ),
      'Page ',
      'P\x0eage',
    )

  it('draws legacy column breaks as page breaks in single-column flow', async () => {
    const base = await layoutDocument(loadFixture('legacy-basic.doc'), fonts)
    const result = await layoutDocument(bodyFixture(), fonts)
    expect(result.notices).toEqual([])
    expect(result.pages.length).toBe(base.pages.length + 1)
    const page1 = pageLines(result.pages[0])
    expect(page1.some((line) => line.text.startsWith('Legacy'))).toBe(true)
    expect(page1.some((line) => line.text.includes('paragraph one'))).toBe(false)
    expect(pageLines(result.pages[1]).some((line) => line.text.includes('paragraph one'))).toBe(
      true,
    )
  })

  it('draws legacy header and footer column breaks as line breaks', async () => {
    const result = await layoutDocument(storyFixture(), fonts)
    expect(result.notices).toEqual([])
    expect(result.pages).toHaveLength(2)
    const page1 = pageLines(result.pages[0])
    expect(page1.some((line) => line.text === 'Legacy')).toBe(true)
    expect(page1.some((line) => line.text === 'header')).toBe(true)
    expect(page1.some((line) => line.text.startsWith('P'))).toBe(true)
    expect(page1.some((line) => line.text.startsWith('age'))).toBe(true)
  })

  it('draws supported legacy column breaks without a skipped-content notice', async () => {
    const body = await layoutDocument(bodyFixture(), fonts)
    const stories = await layoutDocument(storyFixture(), fonts)
    expect(body.notices).toEqual([])
    expect(stories.notices).toEqual([])
  })
})

describe('legacy Symbol and Wingdings bullet fallback', () => {
  const patchedBulletFixture = () => {
    const bytes = loadFixture('legacy-lists.doc').slice()
    const at = findBytes(bytes, Uint8Array.from([0x22, 0x20]))
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at] = 0xb7
    bytes[at + 1] = 0xf0
    return bytes
  }

  it('draws readable fallback markers for legacy Symbol and Wingdings bullets', async () => {
    const result = await layoutDocument(patchedBulletFixture(), fonts)
    expect(result.notices).toEqual([])
    const lines = pageLines(result.pages[0])
    const bulletLine = lines.find((line) => line.text.startsWith('\u2022'))
    expect(bulletLine).toBeDefined()
    expect(bulletLine!.fragments[0].text).toBe('\u2022')
  })

  it('draws supported legacy Symbol and Wingdings bullet lists without a skipped-content notice', async () => {
    const result = await layoutDocument(patchedBulletFixture(), fonts)
    expect(result.notices).toEqual([])
    expect(result.pages.length).toBeGreaterThan(0)
  })
})

describe('legacy list format and override fallbacks', () => {
  const fromHex = (hex: string) =>
    Uint8Array.from((hex.match(/../g) ?? []).map((byte) => Number.parseInt(byte, 16)))

  it('draws decimal fallback markers for unsupported legacy number formats', async () => {
    const bytes = loadFixture('legacy-lists.doc').slice()
    const at = findBytes(bytes, fromHex('01000000000001000000000000000000000000000000000000100000'))
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at + 4] = 0x2a
    const result = await layoutDocument(bytes, fonts)
    expect(result.notices).toEqual([])
    const text = pageLines(result.pages[0])
      .map((line) => line.text)
      .join(' ')
    expect(text).toContain('2.')
    expect(text).toContain('First number')
  })

  it('draws base markers for legacy lists with stored overrides', async () => {
    const bytes = loadFixture('legacy-lists.doc').slice()
    const at = findBytes(bytes, fromHex('03000000010000000000000000000000'))
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at + 12] = 1
    const result = await layoutDocument(bytes, fonts)
    expect(result.notices).toEqual([])
    const text = pageLines(result.pages[0])
      .map((line) => line.text)
      .join(' ')
    expect(text).toContain('\u2022')
    expect(text).toContain('First bullet')
  })

  it('draws supported legacy list format fallbacks and overrides without a skipped-content notice', async () => {
    const formatBytes = loadFixture('legacy-lists.doc').slice()
    const levelAt = findBytes(
      formatBytes,
      fromHex('01000000000001000000000000000000000000000000000000100000'),
    )
    expect(levelAt).toBeGreaterThanOrEqual(0)
    formatBytes[levelAt + 4] = 0x2a
    expect((await layoutDocument(formatBytes, fonts)).notices).toEqual([])
    const overrideBytes = loadFixture('legacy-lists.doc').slice()
    const lfoAt = findBytes(overrideBytes, fromHex('03000000010000000000000000000000'))
    expect(lfoAt).toBeGreaterThanOrEqual(0)
    overrideBytes[lfoAt + 12] = 1
    expect((await layoutDocument(overrideBytes, fonts)).notices).toEqual([])
  })
})

describe('legacy multi-column section fallback', () => {
  const columnsFixture = () => {
    const bytes = loadFixture('legacy-sections.doc').slice()
    const at = findBytes(bytes, Uint8Array.from([0x32, 0x50, 0x00, 0x00]))
    expect(at).toBeGreaterThanOrEqual(0)
    bytes.set(Uint8Array.from([0x0b, 0x50, 0x01, 0x00]), at)
    return bytes
  }
  const linesOf = (result: LayoutResult, pageIndex: number) =>
    pageLines(result.pages[pageIndex]).map((line) => line.text)

  it('draws legacy multi-column sections in single-column flow', async () => {
    const result = await layoutDocument(columnsFixture(), fonts)
    expect(result.notices).toEqual([])
    expect(comparePages(result.pages, legacySectionsRef)).toEqual([])
    const line = pageLines(result.pages[0]).find(
      (candidate) => candidate.text === 'Legacy section one page.',
    )!
    expect(line.xPt).toBeCloseTo(90, 1)
  })

  it('draws legacy multi-column sections beside stored geometry and stories', async () => {
    const result = await layoutDocument(columnsFixture(), fonts)
    expect(result.notices).toEqual([])
    expect(result.pages).toHaveLength(4)
    expect(result.pages[0].widthPt).toBeCloseTo(595.3, 1)
    expect(result.pages[1].widthPt).toBeCloseTo(841.9, 1)
    expect(linesOf(result, 1)[0]).toBe('Legacy section two first header')
    expect(linesOf(result, 1).at(-1)).toBe('Section two first footer - Page 2 of 4')
  })

  it('draws supported legacy multi-column sections without a skipped-content notice', async () => {
    const result = await layoutDocument(columnsFixture(), fonts)
    expect(result.notices).toEqual([])
  })
})

describe('legacy header and footer marker fallback layout', () => {
  it('lays out legacy header and footer marker fallbacks without a skipped-content notice', async () => {
    const bytes = loadFixture('legacy-header-footer.doc')
    const patched = (() => {
      const needle = new Uint8Array('Legacy header'.length * 2)
      for (let index = 0; index < 'Legacy header'.length; index += 1) {
        const code = 'Legacy header'.charCodeAt(index)
        needle[index * 2] = code & 0xff
        needle[index * 2 + 1] = code >> 8
      }
      const at = findBytes(bytes, needle)
      expect(at).toBeGreaterThanOrEqual(0)
      const copy = bytes.slice()
      const replacement = 'Legacy\x0cheader'
      for (let index = 0; index < replacement.length; index += 1) {
        const code = replacement.charCodeAt(index)
        copy[at + index * 2] = code & 0xff
        copy[at + index * 2 + 1] = code >> 8
      }
      return copy
    })()
    const result = await layoutDocument(patched, fonts)
    expect(result.notices).toEqual([])
    const lines = result.pages
      .flatMap((page) => pageLines(page).map((line) => line.text))
      .join('\n')
    expect(lines).toContain('Legacy')
    expect(lines).toContain('header')
  })
})

describe('legacy revision form fallback layout', () => {
  it('lays out legacy unsupported revision forms as plain text without a skipped-content notice', async () => {
    const bytes = loadFixture('legacy-tracked-changes.doc').slice()
    const needle = Uint8Array.from([0xa8, 0xec, 0x27, 0x0d, 0x01, 0x08])
    const at = findBytes(bytes, needle)
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at + 4] = 0x02
    const result = await layoutDocument(bytes, fonts)
    expect(result.notices).toEqual([])
    const text = result.pages.flatMap((page) => pageLines(page).map((line) => line.text)).join('\n')
    expect(text).toContain('Start AliceInsert mid AliceDelete then BobInsert end BobDelete.')
    expect(text).toContain('Before legacy tracked changes.')
    expect(text).toContain('After legacy tracked changes.')
  })
})

describe('legacy body picture placeholder layout', () => {
  it('lays out legacy body picture placeholders without a skipped-content notice', async () => {
    const bytes = loadFixture('legacy-pictures.doc').slice()
    const at = findBytes(bytes, TEST_PNG_SIGNATURE)
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at] = 0
    const result = await layoutDocument(bytes, fonts)
    expect(result.notices).toEqual([])
    const text = result.pages.flatMap((page) => pageLines(page).map((line) => line.text)).join('\n')
    expect(text).toContain('Legacy figures follow.')
    expect(text).toContain('[Picture]')
    expect(text).toContain('After the pictures.')
  })
})

describe('legacy header and footer picture placeholder layout', () => {
  it('lays out legacy header and footer picture placeholders without a skipped-content notice', async () => {
    const bytes = loadFixture('legacy-header-footer-pictures.doc').slice()
    const wrappedRecord = Uint8Array.from([
      1, 4, 0, 0, 0xf0, 0x1e, 0, 0, 0x40, 0x38, 0, 0, 0x27, 0x23, 0, 0, 0x5b, 0x3a, 0, 0, 0x74,
      0x40, 0, 0,
    ])
    const at = findBytes(bytes, wrappedRecord)
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at + 20] = 0xb4
    const result = await layoutDocument(bytes, fonts)
    expect(result.notices).toEqual([])
    const text = result.pages.flatMap((page) => pageLines(page).map((line) => line.text)).join('\n')
    expect(text).toContain('Legacy header text')
    expect(text).toContain('[Picture]Footer note - Page 1 of 2')
    expect(text).toContain('[Picture]Footer note - Page 2 of 2')
  })
})

describe('legacy notes and comments layout against the reference', () => {
  const page = () => legacyNotesComments.pages[0]
  const pageText = () =>
    pageLines(page())
      .map((line) => line.text)
      .join('\n')

  it('draws legacy footnote text at the bottom of the page with a separator line', () => {
    expect(legacyNotesComments.pages).toHaveLength(1)
    expect(comparePages(legacyNotesComments.pages, legacyNotesCommentsRef)).toEqual([])
    const lines = pageLines(page())
    const footnote = lines.find((line) => line.text === '1Footnote text content.')!
    expect(footnote).toBeDefined()
    expect(Math.abs(footnote.baselinePt - 717.25)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(footnote.xPt - 72.1)).toBeLessThanOrEqual(0.5)
    const separator = page().shapes.find(
      (shape) =>
        shape.kind === 'line' &&
        Math.abs(shape.y1Pt - 701.4) < 0.05 &&
        Math.abs(shape.x1Pt - 72) < 0.05 &&
        Math.abs(shape.x2Pt - 216) < 0.05,
    )
    expect(separator).toBeDefined()
    expect(separator?.kind === 'line' ? separator.widthPt : 0).toBeCloseTo(0.5, 1)
  })

  it('draws legacy footnote reference markers as superscripts', () => {
    const marker = page().fragments.find(
      (fragment) =>
        fragment.text === '1' && fragment.verticalAlign === 'superscript' && fragment.topPt < 100,
    )
    expect(marker).toBeDefined()
    expect(marker).toMatchObject({ fontSizePt: 6.4, verticalAlign: 'superscript' })
    expect(Math.abs((marker?.baselineShiftPt ?? 0) + 4.55)).toBeLessThanOrEqual(0.5)
    expect(Math.abs((marker?.xPt ?? 0) - 126.8)).toBeLessThanOrEqual(0.5)
  })

  it('draws legacy endnote text after the body with a separator line', () => {
    const lines = pageLines(page())
    const body = lines.find((line) => line.text === 'Final body paragraph.')!
    const endnote = lines.find((line) => line.text === 'iEndnote text content.')!
    expect(endnote).toBeDefined()
    expect(Math.abs(endnote.baselinePt - 176.65)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(endnote.xPt - 72.1)).toBeLessThanOrEqual(0.5)
    expect(endnote.baselinePt).toBeGreaterThan(body.baselinePt)
    const separator = page().shapes.find(
      (shape) =>
        shape.kind === 'line' &&
        Math.abs(shape.y1Pt - 160.8) < 0.05 &&
        Math.abs(shape.x1Pt - 72) < 0.05 &&
        Math.abs(shape.x2Pt - 216) < 0.05,
    )
    expect(separator).toBeDefined()
    expect(separator?.kind === 'line' ? separator.widthPt : 0).toBeCloseTo(0.5, 1)
  })

  it('draws legacy endnote reference markers as superscripts', () => {
    const marker = page().fragments.find(
      (fragment) =>
        fragment.text === 'i' && fragment.verticalAlign === 'superscript' && fragment.topPt < 130,
    )
    expect(marker).toBeDefined()
    expect(marker).toMatchObject({ fontSizePt: 6.4, verticalAlign: 'superscript' })
    expect(Math.abs((marker?.baselineShiftPt ?? 0) + 4.55)).toBeLessThanOrEqual(0.5)
    expect(Math.abs((marker?.xPt ?? 0) - 167.1)).toBeLessThanOrEqual(0.5)
  })

  it('omits legacy comment markers and comment text from the page', () => {
    const text = pageText()
    expect(text).toContain('Commented body text.')
    expect(text).not.toContain('Comment text content.')
    expect(text).not.toContain('Comment:')
    expect(text).not.toContain('\u0005')
  })

  it('draws supported legacy footnotes without a skipped-content notice', () => {
    expect(legacyNotesComments.notices).toEqual([])
    expect(pageText()).toContain('1Footnote text content.')
  })

  it('draws supported legacy endnotes without a skipped-content notice', () => {
    expect(legacyNotesComments.notices).toEqual([])
    expect(pageText()).toContain('iEndnote text content.')
  })

  it('draws legacy footnote, endnote and omitted comment stories without a skipped-content notice', () => {
    expect(legacyNotesComments.notices).toEqual([])
    expect(pageText()).not.toContain('Comment text content.')
  })
})

describe('legacy table style layout against the reference', () => {
  it('draws legacy tables with stored table styles using stored table and cell formatting without a skipped-content notice', () => {
    expect(legacyTableStyle.notices).toEqual([])
    expect(legacyTableStyle.pages).toHaveLength(1)
    expect(comparePages(legacyTableStyle.pages, legacyTableStyleRef)).toEqual([])
    const text = pageLines(legacyTableStyle.pages[0])
      .map((line) => line.text)
      .join('\n')
    expect(text).toContain('Before styled table.')
    expect(text).toContain('Styled header A')
    expect(text).toContain('Styled header B')
    expect(text).toContain('Styled body A')
    expect(text).toContain('Styled body B')
    expect(text).toContain('After styled table.')
    expect(text.indexOf('Before styled table.')).toBeLessThan(text.indexOf('Styled header A'))
    expect(text.indexOf('Styled body B')).toBeLessThan(text.indexOf('After styled table.'))
  })

  it('shifts a legacy left-aligned table by its stored negative horizontal offset', () => {
    const lines = pageLines(legacyTableStyle.pages[0])
    const header = lines.find((line) => line.text.startsWith('Styled header A'))!
    expect(Math.abs(header.xPt - 72.1)).toBeLessThanOrEqual(0.5)
    const borders = linesOf(legacyTableStyle, 0)
    const left = borders.find(
      (line) =>
        Math.abs(line.x1Pt - line.x2Pt) < 0.01 &&
        Math.abs(line.x1Pt - 66.6) < 0.05 &&
        Math.abs(Math.min(line.y1Pt, line.y2Pt) - 94.35) < 0.05,
    )
    expect(left).toBeDefined()
    expect(left!.x1Pt).toBeCloseTo(66.6, 1)
  })
})

describe('legacy floating table layout against the reference', () => {
  it('draws a legacy floating table at its stored horizontal offset', () => {
    expect(legacyFloatingTable.pages).toHaveLength(1)
    expect(comparePages(legacyFloatingTable.pages, legacyFloatingTableRef)).toEqual([])
    const lines = pageLines(legacyFloatingTable.pages[0])
    const firstCellLine = lines.find((line) => line.text.startsWith('Floating left'))!
    expect(Math.abs(firstCellLine.xPt - 107.6)).toBeLessThanOrEqual(0.5)
    const borders = linesOf(legacyFloatingTable, 0)
    const left = borders.find(
      (line) => Math.abs(line.x1Pt - line.x2Pt) < 0.01 && Math.abs(line.x1Pt - 102.1) < 0.05,
    )
    expect(left).toBeDefined()
    expect(left!.x1Pt).toBeCloseTo(102.1, 1)
  })

  it('wraps legacy text beside a floating table at the stored side clearance', () => {
    const lines = pageLines(legacyFloatingTable.pages[0])
    const first = lines.find((line) => line.text.startsWith('Paragraph after floating table:'))!
    expect(Math.abs(first.xPt - 327.2)).toBeLessThanOrEqual(0.5)
    expect(first.xPt - 318.1).toBeCloseTo(9, 0)
  })

  it('keeps legacy text order above and below a floating table', () => {
    const lines = pageLines(legacyFloatingTable.pages[0])
    const before = lines.find((line) => line.text === 'Paragraph before floating table.')!
    const afterFirst = lines.find((line) =>
      line.text.startsWith('Paragraph after floating table:'),
    )!
    const afterLast = lines[lines.length - 1]
    expect(before.baselinePt).toBeCloseTo(82.7, 1)
    expect(afterFirst.baselinePt).toBeCloseTo(105.05, 1)
    expect(afterLast.baselinePt).toBeCloseTo(162.45, 1)
    expect(before.baselinePt).toBeLessThan(afterFirst.baselinePt)
    expect(afterFirst.baselinePt).toBeLessThan(afterLast.baselinePt)
  })

  it('draws supported legacy floating tables without a skipped-content notice', () => {
    expect(legacyFloatingTable.notices).toEqual([])
    expect(legacyFloatingTable.pages).toHaveLength(1)
  })

  it('draws a centered legacy floating table at its reference table box', () => {
    expect(legacyWideFloatingTable.notices).toEqual([])
    expect(legacyWideFloatingTable.pages).toHaveLength(1)
    expect(comparePages(legacyWideFloatingTable.pages, legacyWideFloatingTableRef)).toEqual([])
    const lines = pageLines(legacyWideFloatingTable.pages[0])
    const firstRow = lines.find((line) => line.text.startsWith('A A'))!
    expect(Math.abs(firstRow.xPt - 11.5)).toBeLessThanOrEqual(0.5)
    const horizontal = legacyWideFloatingTable.pages[0].shapes.filter(
      (shape): shape is Extract<typeof shape, { kind: 'line' }> =>
        shape.kind === 'line' && Math.abs(shape.y1Pt - shape.y2Pt) < 0.01,
    )
    expect(horizontal.length).toBeGreaterThan(0)
    expect(Math.min(...horizontal.map((line) => Math.min(line.x1Pt, line.x2Pt)))).toBeCloseTo(6, 0)
    expect(Math.max(...horizontal.map((line) => Math.max(line.x1Pt, line.x2Pt)))).toBeCloseTo(
      606,
      0,
    )
  })

  it('draws a right-aligned legacy floating table at its reference table box', () => {
    expect(legacyRightFloatingTable.notices).toEqual([])
    expect(legacyRightFloatingTable.pages).toHaveLength(1)
    expect(comparePages(legacyRightFloatingTable.pages, legacyRightFloatingTableRef)).toEqual([])
    const lines = pageLines(legacyRightFloatingTable.pages[0])
    const tableLine = lines.find((line) => line.text.startsWith('Right left'))!
    expect(Math.abs(tableLine.xPt - 329.5)).toBeLessThanOrEqual(0.5)
    const afterLine = lines.find((line) =>
      line.text.startsWith('Paragraph after right floating table:'),
    )!
    expect(Math.abs(afterLine.xPt - 72.1)).toBeLessThanOrEqual(0.5)
  })

  it('moves following lines below a full-width legacy floating table when no side room remains', () => {
    const lines = pageLines(legacyWideFloatingTable.pages[0])
    const after = lines.find((line) => line.text === 'After floating table.')!
    const following = lines.find((line) => line.text.startsWith('Following text'))!
    const horizontal = legacyWideFloatingTable.pages[0].shapes.filter(
      (shape): shape is Extract<typeof shape, { kind: 'line' }> =>
        shape.kind === 'line' && Math.abs(shape.y1Pt - shape.y2Pt) < 0.01,
    )
    const tableBottom = Math.max(...horizontal.map((line) => line.y1Pt))
    expect(after.baselinePt).toBeGreaterThan(tableBottom)
    expect(following.baselinePt).toBeGreaterThan(after.baselinePt)
    expect(Math.abs(following.xPt - 72.1)).toBeLessThanOrEqual(0.5)
  })
})

describe('legacy empty content layout against the reference', () => {
  it('sizes legacy whitespace-only paragraphs from their paragraph mark formatting', () => {
    expect(legacyWhitespaceTextbox.notices).toEqual([])
    expect(legacyWhitespaceTextbox.pages).toHaveLength(1)
    expect(comparePages(legacyWhitespaceTextbox.pages, legacyWhitespaceTextboxRef)).toEqual([])
    const lines = pageLines(legacyWhitespaceTextbox.pages[0])
    const after = lines.find((line) => line.text === 'After whitespace paragraph.')!
    expect(Math.abs(after.baselinePt - 98.3)).toBeLessThanOrEqual(0.5)
  })
})

describe('legacy malformed list fallback layout', () => {
  const withoutListDefinitions = () => {
    const bytes = loadFixture('legacy-lists.doc').slice()
    const at = findBytes(bytes, Uint8Array.from([3, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]))
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at] = 0
    bytes[at + 1] = 0
    bytes[at + 2] = 0
    bytes[at + 3] = 0
    return bytes
  }

  it('lays out legacy malformed list forms as plain text in document order', async () => {
    const result = await layoutDocument(withoutListDefinitions(), fonts)
    expect(result.notices).toEqual([])
    const text = result.pages.flatMap((page) => pageLines(page).map((line) => line.text)).join('\n')
    expect(text).toContain('Before the legacy lists.')
    expect(text).toContain('First bullet')
    expect(text).toContain('First number')
    expect(text).toContain('Between the legacy lists.')
    expect(text).toContain('After the legacy lists.')
    expect(text.indexOf('First bullet')).toBeLessThan(text.indexOf('Between the legacy lists.'))
    expect(text.indexOf('First number')).toBeLessThan(text.indexOf('After the legacy lists.'))
  })
})

describe('legacy nested table layout against the reference', () => {
  it('draws a legacy nested table inside the enclosing table cell at stored columns', () => {
    expect(legacyNestedTable.pages).toHaveLength(1)
    expect(comparePages(legacyNestedTable.pages, legacyNestedTableRef)).toEqual([])
    const lines = pageLines(legacyNestedTable.pages[0])
    const inner = lines.find((line) => line.text === 'Inner A Inner B')!
    expect(inner).toBeDefined()
    expect(Math.abs(inner.xPt - 82.65)).toBeLessThanOrEqual(0.5)
    const innerFragments = inner.fragments
    expect(innerFragments).toHaveLength(2)
    expect(Math.abs(innerFragments[1].xPt - 202.65)).toBeLessThanOrEqual(0.5)
    const borders = linesOf(legacyNestedTable, 0)
    const nestedLeft = borders.find(
      (line) =>
        Math.abs(line.x1Pt - line.x2Pt) < 0.01 &&
        Math.abs(line.x1Pt - 77.15) < 0.05 &&
        Math.min(line.y1Pt, line.y2Pt) < 119 &&
        Math.max(line.y1Pt, line.y2Pt) > 139,
    )
    expect(nestedLeft).toBeDefined()
    expect(nestedLeft!.widthPt).toBeCloseTo(0.5, 1)
    const nestedTop = borders.find(
      (line) =>
        Math.abs(line.y1Pt - line.y2Pt) < 0.01 &&
        Math.abs(line.y1Pt - 117.7) < 0.05 &&
        line.x1Pt < 80 &&
        line.x2Pt > 190,
    )
    expect(nestedTop).toBeDefined()
    expect(nestedTop!.widthPt).toBeCloseTo(0.5, 1)
  })

  it('places enclosing cell text before and after a nested table in document order', () => {
    const lines = pageLines(legacyNestedTable.pages[0])
    const before = lines.find((line) => line.text === 'Outer before nested.')!
    const inner = lines.find((line) => line.text === 'Inner A Inner B')!
    const after = lines.find((line) => line.text === 'Outer after nested.')!
    expect(before.baselinePt).toBeCloseTo(106.05, 1)
    expect(inner.baselinePt).toBeCloseTo(128.9, 1)
    expect(after.baselinePt).toBeCloseTo(151.7, 1)
    expect(before.baselinePt).toBeLessThan(inner.baselinePt)
    expect(inner.baselinePt).toBeLessThan(after.baselinePt)
  })

  it('preserves enclosing legacy table layout around a nested table', () => {
    const lines = pageLines(legacyNestedTable.pages[0])
    const bodyBefore = lines.find((line) => line.text === 'Before outer table.')!
    const bodyAfter = lines.find((line) => line.text === 'After outer table.')!
    expect(bodyBefore.baselinePt).toBeCloseTo(82.7, 1)
    expect(bodyAfter.baselinePt).toBeCloseTo(175, 1)
    const borders = linesOf(legacyNestedTable, 0)
    const outerLeft = borders.find(
      (line) =>
        Math.abs(line.x1Pt - line.x2Pt) < 0.01 &&
        Math.abs(line.x1Pt - 71.5) < 0.05 &&
        Math.min(line.y1Pt, line.y2Pt) < 95 &&
        Math.max(line.y1Pt, line.y2Pt) > 163,
    )
    expect(outerLeft).toBeDefined()
    expect(outerLeft!.color).toBe('#404040')
  })

  it('draws supported legacy nested tables without a skipped-content notice', () => {
    expect(legacyNestedTable.notices).toEqual([])
    expect(legacyNestedTable.pages).toHaveLength(1)
  })
})

describe('legacy floating wrap-code-zero pictures', () => {
  const patched = () => {
    const bytes = loadFixture('legacy-square-wrap.doc').slice()
    for (const record of [
      '0304000032150000b80b000041230000ef0f0000540000000000',
      '0204000000000000b80b00000f0e0000ef0f0000540000000000',
    ]) {
      const needle = Uint8Array.from(
        (record.match(/../g) ?? []).map((byte) => Number.parseInt(byte, 16)),
      )
      const at = findBytes(bytes, needle)
      expect(at).toBeGreaterThanOrEqual(0)
      bytes[at + 20] = 0x14
    }
    return bytes
  }

  it('draws legacy floating pictures with wrap code zero as square-wrapped anchored pictures', async () => {
    const result = await layoutDocument(patched(), fonts)
    expect(result.notices).toEqual([])
    expect(result.pages[0].images[0]).toMatchObject({ widthPt: 180, heightPt: 54 })
  })

  it('preserves legacy layout around wrap-code-zero floating pictures', async () => {
    const result = await layoutDocument(patched(), fonts)
    expect(result.notices).toEqual([])
    expect(comparePages(result.pages, legacySquareWrapRef)).toEqual([])
    expect(compareImages(result.pages, legacySquareWrapRef)).toEqual([])
  })

  it('draws supported legacy floating wrap-code-zero pictures without a skipped-content notice', async () => {
    const result = await layoutDocument(patched(), fonts)
    expect(result.notices).toEqual([])
    expect(result.pages).toHaveLength(3)
  })
})

describe('legacy Word page number restarts against the reference', () => {
  const linesOn = (pageIndex: number) => pageLines(legacyPageNumberRestarts.pages[pageIndex])
  const lineOn = (pageIndex: number, text: string) =>
    linesOn(pageIndex).find((line) => line.text === text)!

  it('restarts legacy page numbers at a stored section start', () => {
    expect(legacyPageNumberRestarts.pages).toHaveLength(4)
    expect(legacyPageNumberRestarts.notices).toEqual([])
    expect(
      legacyPageNumberRestarts.pages.map(
        (_, pageIndex) =>
          linesOn(pageIndex).find((line) => line.text.includes('footer - Page '))?.text ?? '',
      ),
    ).toEqual([
      'Restart footer - Page 1',
      'Restart footer - Page 5',
      'Even restart footer - Page 6',
      'Restart footer - Page 7',
    ])
  })

  it('continues legacy page numbering across sections after a restart', () => {
    expect(lineOn(1, 'Restart footer - Page 5')).toBeDefined()
    expect(lineOn(2, 'Even restart footer - Page 6')).toBeDefined()
    expect(lineOn(3, 'Restart footer - Page 7')).toBeDefined()
  })

  it('selects legacy even and odd headers and footers from the displayed page number', () => {
    expect(
      legacyPageNumberRestarts.pages.map(
        (_, pageIndex) =>
          linesOn(pageIndex).find((line) => line.text.includes('restart header'))?.text ?? '',
      ),
    ).toEqual([
      'Odd restart header',
      'Odd restart header',
      'Even restart header',
      'Odd restart header',
    ])
    expect(lineOn(2, 'Even restart header')).toBeDefined()
    expect(lineOn(2, 'Even restart footer - Page 6')).toBeDefined()
    expect(lineOn(1, 'Restart footer - Page 5')).toBeDefined()
    expect(lineOn(3, 'Restart footer - Page 7')).toBeDefined()
  })

  it('keeps legacy page layout unchanged with restarted page numbering', () => {
    expect(comparePages(legacyPageNumberRestarts.pages, legacyPageNumberRestartsRef)).toEqual([])
    expect(compareImages(legacyPageNumberRestarts.pages, legacyPageNumberRestartsRef)).toEqual([])
    const expected = [
      ['Odd restart header', 'Restart section one page.', 'Restart footer - Page 1'],
      ['Odd restart header', 'Restart section two page one.', 'Restart footer - Page 5'],
      ['Even restart header', 'Restart section two page two.', 'Even restart footer - Page 6'],
      ['Odd restart header', 'Restart section three page.', 'Restart footer - Page 7'],
    ]
    for (const [pageIndex, page] of legacyPageNumberRestarts.pages.entries()) {
      expect(pageLines(page).map((line) => line.text)).toEqual(expected[pageIndex])
    }
  })
})

describe('legacy Word page number formats against the reference', () => {
  const linesOn = (pageIndex: number) => pageLines(legacyPageNumberFormats.pages[pageIndex])
  const lineOn = (pageIndex: number, text: string) =>
    linesOn(pageIndex).find((line) => line.text === text)!

  it('draws legacy page fields in stored Roman and letter formats', () => {
    expect(legacyPageNumberFormats.pages).toHaveLength(5)
    expect(legacyPageNumberFormats.notices).toEqual([])
    expect(
      legacyPageNumberFormats.pages.map(
        (_, pageIndex) =>
          linesOn(pageIndex).find((line) => line.text.includes('Formatted footer - Page '))?.text ??
          '',
      ),
    ).toEqual([
      'Formatted footer - Page 1 of 5',
      'Formatted footer - Page II of 5',
      'Formatted footer - Page iii of 5',
      'Formatted footer - Page D of 5',
      'Formatted footer - Page e of 5',
    ])
  })

  it('continues legacy page numbering in stored formats across sections', () => {
    expect(lineOn(0, 'Formatted footer - Page 1 of 5')).toBeDefined()
    expect(lineOn(1, 'Formatted footer - Page II of 5')).toBeDefined()
    expect(lineOn(2, 'Formatted footer - Page iii of 5')).toBeDefined()
    expect(lineOn(3, 'Formatted footer - Page D of 5')).toBeDefined()
    expect(lineOn(4, 'Formatted footer - Page e of 5')).toBeDefined()
  })

  it('keeps legacy total page counts decimal with formatted page numbers', () => {
    for (const [pageIndex] of legacyPageNumberFormats.pages.entries()) {
      const footer = linesOn(pageIndex).find((line) =>
        line.text.includes('Formatted footer - Page '),
      )
      expect(footer?.text.endsWith(' of 5')).toBe(true)
    }
  })

  it('keeps legacy page layout unchanged with formatted page numbers', () => {
    expect(comparePages(legacyPageNumberFormats.pages, legacyPageNumberFormatsRef)).toEqual([])
    expect(compareImages(legacyPageNumberFormats.pages, legacyPageNumberFormatsRef)).toEqual([])
    const expected = [
      ['Decimal page.', 'Formatted footer - Page 1 of 5'],
      ['Upper Roman page.', 'Formatted footer - Page II of 5'],
      ['Lower Roman page.', 'Formatted footer - Page iii of 5'],
      ['Upper Letter page.', 'Formatted footer - Page D of 5'],
      ['Lower Letter page.', 'Formatted footer - Page e of 5'],
    ]
    for (const [pageIndex, page] of legacyPageNumberFormats.pages.entries()) {
      expect(pageLines(page).map((line) => line.text)).toEqual(expected[pageIndex])
    }
  })
})

describe('legacy Word inline picture layout against the reference', () => {
  it('draws legacy inline PNG, JPEG, GIF, BMP and WebP pictures at their stored extents', () => {
    expect(legacyPictures.pages).toHaveLength(1)
    expect(comparePages(legacyPictures.pages, legacyPicturesRef)).toEqual([])
    expect(compareImages(legacyPictures.pages, legacyPicturesRef)).toEqual([])
    expect(legacyPictures.notices).toEqual([])
    const images = legacyPictures.pages[0].images
    expect(images).toHaveLength(3)
    expect(images.map((image) => image.assetId)).toEqual(['image-1', 'image-2', 'image-3'])
    expect(images.map((image) => image.widthPt)).toEqual([108, 36, 72])
    expect(images.map((image) => image.heightPt)).toEqual([54, 18, 36])
    const expected = [
      { xPt: 90.05, topPt: 94.35 },
      { xPt: 109.4, topPt: 157.25 },
      { xPt: 119.25, topPt: 186.9 },
    ]
    for (const [index, image] of images.entries()) {
      expect(Math.abs(image.xPt - expected[index].xPt)).toBeLessThanOrEqual(0.5)
      expect(Math.abs(image.topPt - expected[index].topPt)).toBeLessThanOrEqual(0.5)
    }
  })

  it('flows paragraph text around legacy inline pictures', () => {
    const lines = pageLines(legacyPictures.pages[0])
    const expected = [
      ['Legacy figures follow.', 82.7],
      ['Left right of the picture.', 175.25],
      ['Photo after the photo.', 222.9],
      ['After the pictures.', 245.25],
    ] as const
    expect(lines.map((line) => line.text)).toEqual(expected.map(([text]) => text))
    for (const [index, line] of lines.entries()) {
      expect(Math.abs(line.baselinePt - expected[index][1])).toBeLessThanOrEqual(0.5)
      expect(line.xPt).toBeCloseTo(90, 0)
    }
  })

  it('keeps legacy layout unchanged around GIF, BMP and WebP pictures', async () => {
    let inlineBytes = patchImage(
      loadFixture('legacy-pictures.doc'),
      TEST_PNG_SIGNATURE,
      0,
      GIF_IMAGE,
    )
    inlineBytes = patchImage(inlineBytes, TEST_PNG_SIGNATURE, 0, BMP_IMAGE)
    inlineBytes = patchImage(inlineBytes, TEST_JPEG_SIGNATURE, 0, WEBP_IMAGE)
    const inline = await layoutDocument(inlineBytes, fonts)
    expect(inline.notices).toEqual([])
    expect(comparePages(inline.pages, legacyPicturesRef)).toEqual([])
    expect(compareImages(inline.pages, legacyPicturesRef)).toEqual([])

    let headerFooterBytes = patchImage(
      loadFixture('legacy-header-footer-pictures.doc'),
      TEST_PNG_SIGNATURE,
      0,
      GIF_IMAGE,
    )
    headerFooterBytes = patchImage(headerFooterBytes, TEST_JPEG_SIGNATURE, 0, BMP_IMAGE)
    const headerFooter = await layoutDocument(headerFooterBytes, fonts)
    expect(headerFooter.notices).toEqual([])
    expect(comparePages(headerFooter.pages, legacyHeaderFooterPicturesRef)).toEqual([])
    expect(compareImages(headerFooter.pages, legacyHeaderFooterPicturesRef)).toEqual([])
  })
})

describe('legacy Word inline picture crop layout against the reference', () => {
  const page = () => pageLines(legacyInlinePictureCropping.pages[0])

  it('draws legacy inline pictures with stored horizontal and vertical crops', () => {
    expect(legacyInlinePictureCropping.pages).toHaveLength(1)
    expect(legacyInlinePictureCropping.notices).toEqual([])
    const images = legacyInlinePictureCropping.pages[0].images
    expect(images).toHaveLength(3)
    expect(images[0]).toMatchObject({
      crop: { left: 0.25, right: 0.25, top: 0, bottom: 0 },
    })
    expect(images[1]).toMatchObject({
      crop: { left: 0, right: 0, top: 0.25, bottom: 0.25 },
    })
    expect(images[2]).toMatchObject({
      crop: { left: 0.25, right: 0.25, top: 0.25, bottom: 0.25 },
    })
    const boxes = [
      [110.35, 94.35, 216.1, 53.9],
      [152.15, 132.95, 107.9, 108],
      [127.95, 207.6, 143.6, 72],
    ]
    for (const [index, image] of images.entries()) {
      const [x, y, width, height] = boxes[index]!
      expect(Math.abs(image.xPt - x)).toBeLessThanOrEqual(0.5)
      expect(Math.abs(image.topPt - y)).toBeLessThanOrEqual(0.5)
      expect(Math.abs(image.widthPt - width)).toBeLessThanOrEqual(0.5)
      expect(Math.abs(image.heightPt - height)).toBeLessThanOrEqual(0.5)
    }
  })

  it('flows legacy text and lines at the cropped inline picture frame', () => {
    const lines = page()
    const expected = [
      ['Before cropped pictures.', 82.7],
      ['Horizontal crop: after horizontal crop.', 148.35],
      ['Vertical crop: after vertical crop.', 214],
      ['Combined crop: after combined crop.', 261.65],
      ['After cropped pictures.', 284],
    ] as const
    expect(lines.map((line) => line.text)).toEqual(expected.map(([text]) => text))
    for (const [index, [text, baseline]] of expected.entries()) {
      expect(lines[index].text).toBe(text)
      expect(Math.abs(lines[index].baselinePt - baseline)).toBeLessThanOrEqual(0.5)
      expect(lines[index].xPt).toBeCloseTo(90.1, 0)
    }
    const afterHorizontal = lines[1].fragments.find((fragment) =>
      fragment.text.includes('after horizontal crop.'),
    )!
    const afterVertical = lines[2].fragments.find((fragment) =>
      fragment.text.includes('after vertical crop.'),
    )!
    const afterCombined = lines[3].fragments.find((fragment) =>
      fragment.text.includes('after combined crop.'),
    )!
    expect(afterHorizontal.xPt).toBeCloseTo(272.5, 0)
    expect(afterVertical.xPt).toBeCloseTo(260.2, 0)
    expect(afterCombined.xPt).toBeCloseTo(235.85, 0)
  })

  it('keeps legacy page layout unchanged around cropped inline pictures', () => {
    expect(comparePages(legacyInlinePictureCropping.pages, legacyInlinePictureCroppingRef)).toEqual(
      [],
    )
    expect(
      compareImages(legacyInlinePictureCropping.pages, legacyInlinePictureCroppingRef),
    ).toEqual([])
    expect(page().map((line) => line.text)).toEqual(
      legacyInlinePictureCroppingRef.pages[0].lines.map((line) => line.text),
    )
  })
})

describe('legacy Word anchored picture crop layout against the reference', () => {
  const page = (index: number) => pageLines(legacyAnchoredPictureCropping.pages[index])

  it('draws legacy anchored pictures with stored horizontal and vertical crops', () => {
    expect(legacyAnchoredPictureCropping.pages).toHaveLength(2)
    expect(legacyAnchoredPictureCropping.notices).toEqual([])
    const page1 = legacyAnchoredPictureCropping.pages[0].images
    const page2 = legacyAnchoredPictureCropping.pages[1].images
    expect(page1).toHaveLength(2)
    expect(page2).toHaveLength(1)
    expect(page1[0]).toMatchObject({
      crop: { left: 0.25, right: 0.25, top: 0, bottom: 0 },
    })
    expect(page1[0].front).toBeUndefined()
    expect(page1[1]).toMatchObject({
      crop: { left: 0, right: 0, top: 0.25, bottom: 0.25 },
      front: true,
    })
    expect(page2[0]).toMatchObject({
      crop: { left: 0.25, right: 0.25, top: 0.25, bottom: 0.25 },
      front: true,
    })
    const boxes = [
      [17.95, 72, 216.05, 53.85],
      [415.4, 72.9, 107.85, 108.05],
      [17.95, 81, 216.05, 107.85],
    ]
    for (const [index, image] of [...page1, ...page2].entries()) {
      const [x, y, width, height] = boxes[index]!
      expect(Math.abs(image.xPt - x)).toBeLessThanOrEqual(0.5)
      expect(Math.abs(image.topPt - y)).toBeLessThanOrEqual(0.5)
      expect(Math.abs(image.widthPt - width)).toBeLessThanOrEqual(0.5)
      expect(Math.abs(image.heightPt - height)).toBeLessThanOrEqual(0.5)
    }
  })

  it('keeps legacy anchored picture ordering and wrap layout with stored crops', () => {
    const first = page(0)
    expect(first.map((line) => line.text)).toEqual([
      'Legacy anchored crop behind this text.',
      'A legacy front anchored crop overlaps this paragraph text on the right side of the page.',
    ])
    for (const line of first) expect(line.xPt).toBeCloseTo(72.1, 0)
    const second = page(1)
    const xs = second.slice(0, 11).map((line) => line.xPt)
    expect(xs.slice(0, 2).every((x) => Math.abs(x - 72.1) <= 0.5)).toBe(true)
    expect(xs.slice(2, 7).every((x) => Math.abs(x - 180.05) <= 0.5)).toBe(true)
    expect(xs.slice(7, 11).every((x) => Math.abs(x - 72.1) <= 0.5)).toBe(true)
  })

  it('keeps legacy page layout unchanged around cropped anchored pictures', () => {
    expect(
      comparePages(legacyAnchoredPictureCropping.pages, legacyAnchoredPictureCroppingRef),
    ).toEqual([])
    expect(
      compareImages(legacyAnchoredPictureCropping.pages, legacyAnchoredPictureCroppingRef),
    ).toEqual([])
    expect(
      legacyAnchoredPictureCropping.pages.map((item) => pageLines(item).map((line) => line.text)),
    ).toEqual(
      legacyAnchoredPictureCroppingRef.pages.map((item) => item.lines.map((line) => line.text)),
    )
  })
})

describe('legacy Word anchored picture rotation layout against the reference', () => {
  const page = () => pageLines(legacyAnchoredPictureRotation.pages[0])

  it('draws legacy anchored pictures at stored rotation angles', () => {
    expect(legacyAnchoredPictureRotation.pages).toHaveLength(1)
    expect(legacyAnchoredPictureRotation.notices).toEqual([])
    const images = legacyAnchoredPictureRotation.pages[0].images
    expect(images).toHaveLength(3)
    expect(images.map((image) => image.rotation)).toEqual([90, 180, 45])
    expect(images.map((image) => [image.sourceWidthPt, image.sourceHeightPt])).toEqual([
      [108.05, 54.05],
      [108.05, 54.05],
      [108.05, 54.05],
    ])
    const boxes = [
      [99.05, 45, 53.9, 107.9],
      [415.35, 100, 107.9, 53.9],
      [196.75, 219.7, 114.45, 114.45],
    ]
    for (const [index, image] of images.entries()) {
      const [x, y, width, height] = boxes[index]!
      expect(Math.abs(image.xPt - x)).toBeLessThanOrEqual(0.5)
      expect(Math.abs(image.topPt - y)).toBeLessThanOrEqual(0.5)
      expect(Math.abs(image.widthPt - width)).toBeLessThanOrEqual(0.5)
      expect(Math.abs(image.heightPt - height)).toBeLessThanOrEqual(0.5)
    }
  })

  it('keeps legacy anchored picture ordering and positions with stored rotations', () => {
    const images = legacyAnchoredPictureRotation.pages[0].images
    expect(images.map((image) => image.front)).toEqual([undefined, true, true])
    const centers = images.map((image) => [
      image.xPt + image.widthPt / 2,
      image.topPt + image.heightPt / 2,
    ])
    expect(centers[0][0]).toBeCloseTo(126, 0)
    expect(centers[0][1]).toBeCloseTo(99, 0)
    expect(centers[1][0]).toBeCloseTo(469.3, 0)
    expect(centers[1][1]).toBeCloseTo(126.95, 0)
    expect(centers[2][0]).toBeCloseTo(254, 0)
    expect(centers[2][1]).toBeCloseTo(277, 0)
    const lines = page()
    expect(lines.map((line) => line.text)).toEqual([
      'Legacy anchored rotation behind this text.',
      'A legacy front anchored rotation overlaps this paragraph text on the right side of the page.',
      'An angled rotated anchored picture follows.',
      'After rotated anchored pictures.',
    ])
    for (const line of lines) expect(line.xPt).toBeCloseTo(72.1, 0)
  })

  it('keeps legacy page layout unchanged around rotated anchored pictures', () => {
    expect(
      comparePages(legacyAnchoredPictureRotation.pages, legacyAnchoredPictureRotationRef),
    ).toEqual([])
    expect(
      compareImages(legacyAnchoredPictureRotation.pages, legacyAnchoredPictureRotationRef),
    ).toEqual([])
    expect(page().map((line) => line.text)).toEqual(
      legacyAnchoredPictureRotationRef.pages[0].lines.map((line) => line.text),
    )
  })
})

describe('legacy Word anchored picture layout against the reference', () => {
  it('draws legacy anchored PNG, JPEG, GIF, BMP and WebP pictures at their stored positions', () => {
    expect(legacyAnchoredPictures.pages).toHaveLength(1)
    expect(legacyAnchoredPictures.notices).toEqual([])
    expect(comparePages(legacyAnchoredPictures.pages, legacyAnchoredPicturesRef)).toEqual([])
    expect(compareImages(legacyAnchoredPictures.pages, legacyAnchoredPicturesRef)).toEqual([])
    const images = legacyAnchoredPictures.pages[0].images
    expect(images).toHaveLength(2)
    expect(images[0]).toMatchObject({
      assetId: 'image-1',
      xPt: 72,
      topPt: 72,
      widthPt: 180,
      heightPt: 90,
    })
    expect(images[1]).toMatchObject({
      assetId: 'image-2',
      xPt: 379.3,
      topPt: 100,
      widthPt: 144,
      heightPt: 48,
    })
    const reference = legacyAnchoredPicturesRef.pages[0].images!
    for (const [index, image] of images.entries()) {
      expect(Math.abs(image.xPt - reference[index].xPt)).toBeLessThanOrEqual(0.5)
      expect(Math.abs(image.topPt - reference[index].yPt)).toBeLessThanOrEqual(0.5)
      expect(Math.abs(image.widthPt - reference[index].widthPt)).toBeLessThanOrEqual(0.5)
      expect(Math.abs(image.heightPt - reference[index].heightPt)).toBeLessThanOrEqual(0.5)
    }
  })

  it('aligns legacy anchored pictures to stored page or margin alignments', () => {
    const page = legacyAnchoredPictures.pages[0]
    const [behind, front] = page.images
    expect(behind.xPt).toBeCloseTo(72, 1)
    expect(behind.topPt).toBeCloseTo(72, 1)
    expect(front.xPt + front.widthPt).toBeCloseTo(page.widthPt - 72, 1)
    expect(front.xPt).toBeCloseTo(379.3, 1)
    expect(front.topPt).toBeCloseTo(100, 1)
  })

  it('draws legacy anchored pictures behind or in front of text', () => {
    const [behind, front] = legacyAnchoredPictures.pages[0].images
    expect(behind.front).toBeUndefined()
    expect(front.front).toBe(true)
    expect(legacyAnchoredPictures.assets.map((asset) => asset.mediaType)).toEqual([
      'image/png',
      'image/jpeg',
    ])
    expect(Array.from(legacyAnchoredPictures.assets[0].bytes.slice(0, 4))).toEqual([
      0x89, 0x50, 0x4e, 0x47,
    ])
    expect(Array.from(legacyAnchoredPictures.assets[1].bytes.slice(0, 4))).toEqual([
      0xff, 0xd8, 0xff, 0xe0,
    ])
  })

  it('leaves legacy text flow unchanged around anchored pictures', () => {
    const lines = pageLines(legacyAnchoredPictures.pages[0])
    expect(lines.map((line) => line.text)).toEqual([
      'Legacy anchored logo sits behind this text.',
      'A legacy badge overlaps this paragraph text on the right side of the page.',
      'After the anchored pictures.',
    ])
    expect(lines.map((line) => line.xPt)).toEqual([72, 72, 72])
    expect(lines.map((line) => line.baselinePt)).toEqual([82.7, 105.05, 127.4])
    expect(comparePages(legacyAnchoredPictures.pages, legacyAnchoredPicturesRef)).toEqual([])
  })
})

describe('legacy Word top-and-bottom wrapped picture layout against the reference', () => {
  it('draws legacy top-and-bottom wrapped pictures at their stored extents', () => {
    expect(legacyTopBottomWrap.pages).toHaveLength(2)
    expect(legacyTopBottomWrap.notices).toEqual([])
    expect(comparePages(legacyTopBottomWrap.pages, legacyTopBottomWrapRef)).toEqual([])
    expect(compareImages(legacyTopBottomWrap.pages, legacyTopBottomWrapRef)).toEqual([])
    const images = legacyTopBottomWrap.pages[0].images
    expect(images).toHaveLength(1)
    const image = images[0]
    expect(image).toMatchObject({
      assetId: 'image-1',
      xPt: 207.65,
      topPt: 150,
      widthPt: 180,
      heightPt: 54,
      front: true,
    })
    const reference = legacyTopBottomWrapRef.pages[0].images![0]
    expect(Math.abs(image.xPt - reference.xPt)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(image.topPt - reference.yPt)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(image.widthPt - reference.widthPt)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(image.heightPt - reference.heightPt)).toBeLessThanOrEqual(0.5)
  })

  it('moves legacy text below a top-and-bottom wrapped picture', () => {
    const lines = pageLines(legacyTopBottomWrap.pages[0])
    expect(lines).toHaveLength(12)
    expect(lines[4].baselinePt).toBeCloseTo(140.1, 1)
    expect(lines[5].baselinePt).toBeCloseTo(220.7, 1)
    expect(lines[5].baselinePt - lines[4].baselinePt).toBeGreaterThan(60)
    expect(lines[5].text.startsWith('image. Word8')).toBe(true)
    expect(lines[11].text).toBe('Following paragraph below the wrapped image.')
    expect(lines[11].baselinePt).toBeCloseTo(314.8, 1)
    expect(lines[11].baselinePt).toBeGreaterThan(150 + 54)
  })

  it('leaves legacy text above and on later pages in place', () => {
    const page1 = pageLines(legacyTopBottomWrap.pages[0])
    expect(page1.slice(0, 5).map((line) => line.baselinePt)).toEqual([
      82.7, 97.05, 111.4, 125.75, 140.1,
    ])
    expect(page1.slice(0, 5).every((line) => line.xPt === 72)).toBe(true)
    const page2 = pageLines(legacyTopBottomWrap.pages[1])
    expect(page2).toHaveLength(1)
    expect(page2[0]).toMatchObject({ baselinePt: 82.7, xPt: 72 })
    expect(page2[0].text).toBe('Second page starts normally.')
  })
})

describe('legacy Word square-wrapped picture layout against the reference', () => {
  const lineRight = (line: ReturnType<typeof pageLines>[number]) =>
    Math.max(...line.fragments.map((fragment) => fragment.xPt + fragment.widthPt))

  it('draws legacy square-wrapped pictures at their stored extents and clearances', () => {
    expect(legacySquareWrap.pages).toHaveLength(3)
    expect(legacySquareWrap.notices).toEqual([])
    expect(comparePages(legacySquareWrap.pages, legacySquareWrapRef)).toEqual([])
    expect(compareImages(legacySquareWrap.pages, legacySquareWrapRef)).toEqual([])
    const page1 = legacySquareWrap.pages[0].images
    const page2 = legacySquareWrap.pages[1].images
    expect(page1).toHaveLength(1)
    expect(page2).toHaveLength(1)
    expect(legacySquareWrap.pages[2].images).toHaveLength(0)
    expect(page1[0]).toMatchObject({
      assetId: 'image-1',
      xPt: 343.3,
      topPt: 150,
      widthPt: 180,
      heightPt: 54,
    })
    expect(page2[0]).toMatchObject({
      assetId: 'image-2',
      xPt: 72,
      topPt: 150,
      widthPt: 180,
      heightPt: 54,
    })
    for (const [pageIndex, image] of [
      [0, page1[0]],
      [1, page2[0]],
    ] as const) {
      const reference = legacySquareWrapRef.pages[pageIndex].images![0]
      expect(Math.abs(image.xPt - reference.xPt)).toBeLessThanOrEqual(0.5)
      expect(Math.abs(image.topPt - reference.yPt)).toBeLessThanOrEqual(0.5)
      expect(Math.abs(image.widthPt - reference.widthPt)).toBeLessThanOrEqual(0.5)
      expect(Math.abs(image.heightPt - reference.heightPt)).toBeLessThanOrEqual(0.5)
    }
  })

  it('wraps legacy text beside a margin square-wrapped picture', () => {
    const rightLines = pageLines(legacySquareWrap.pages[0])
    expect(rightLines).toHaveLength(11)
    expect(rightLines[4].baselinePt).toBeCloseTo(140.1, 1)
    expect(lineRight(rightLines[4])).toBeGreaterThan(450)
    expect(rightLines[5].baselinePt).toBeCloseTo(154.45, 1)
    expect(rightLines[5].text.startsWith('Right62')).toBe(true)
    expect(lineRight(rightLines[5])).toBeLessThanOrEqual(343.3 - 12.45)
    expect(lineRight(rightLines[5])).toBeLessThan(lineRight(rightLines[4]))

    const leftLines = pageLines(legacySquareWrap.pages[1])
    expect(leftLines).toHaveLength(11)
    expect(leftLines[4].xPt).toBe(72)
    expect(leftLines[5].baselinePt).toBeCloseTo(154.45, 1)
    expect(leftLines[5].xPt).toBeCloseTo(72 + 180 + 12.45, 1)
    expect(leftLines[10].xPt).toBe(72)
    expect(leftLines[10].text.startsWith('Left111')).toBe(true)
  })

  it('wraps legacy text beside a mid-column square-wrapped picture', () => {
    expect(legacyMidColumnWrap.pages).toHaveLength(4)
    expect(legacyMidColumnWrap.notices).toEqual([])
    expect(comparePages(legacyMidColumnWrap.pages, legacyMidColumnWrapRef)).toEqual([])
    expect(compareImages(legacyMidColumnWrap.pages, legacyMidColumnWrapRef)).toEqual([])
    for (const page of legacyMidColumnWrap.pages) {
      expect(page.images).toHaveLength(1)
      expect(page.images[0]).toMatchObject({
        assetId: 'image-1',
        xPt: 207.65,
        topPt: 150,
        widthPt: 180,
        heightPt: 54,
      })
    }

    const firstPage = pageLines(legacyMidColumnWrap.pages[0])
    expect(firstPage[5].baselinePt).toBeCloseTo(154.45, 1)
    expect(firstPage[6].baselinePt).toBeCloseTo(176.8, 1)
    expect(firstPage[6].fragments).toHaveLength(2)
    expect(firstPage[6].fragments[0].xPt).toBeCloseTo(72, 1)
    expect(firstPage[6].fragments[0].xPt + firstPage[6].fragments[0].widthPt).toBeLessThanOrEqual(
      195.2,
    )
    expect(firstPage[6].fragments[1].xPt).toBeGreaterThanOrEqual(405.65)
    expect(firstPage[6].fragments[1].xPt).toBeCloseTo(405.65, 1)
    expect(firstPage[10].fragments).toHaveLength(1)
    expect(firstPage[10].xPt).toBe(72)

    const centered = pageLines(legacyMidColumnWrap.pages[1])
    expect(centered[5].fragments).toHaveLength(2)
    expect(centered[5].fragments[0].xPt).toBeCloseTo(91.1, 1)
    expect(centered[5].fragments[1].xPt).toBeCloseTo(421.97, 1)
    expect(centered[0].fragments).toHaveLength(1)
    expect(centered[0].xPt).toBeGreaterThan(72)

    const rightAligned = pageLines(legacyMidColumnWrap.pages[2])
    expect(rightAligned[5].fragments).toHaveLength(2)
    expect(rightAligned[5].fragments[0].xPt + rightAligned[5].fragments[0].widthPt).toBeCloseTo(
      195.2,
      1,
    )
    expect(rightAligned[5].fragments[1].xPt + rightAligned[5].fragments[1].widthPt).toBeCloseTo(
      523.3,
      1,
    )

    const justified = pageLines(legacyMidColumnWrap.pages[3])
    expect(justified[5].fragments).toHaveLength(2)
    expect(justified[5].fragments[0].xPt).toBeCloseTo(72, 1)
    expect(justified[5].fragments[0].xPt + justified[5].fragments[0].widthPt).toBeCloseTo(195.2, 1)
    expect(justified[5].fragments[1].xPt).toBeCloseTo(405.65, 1)
    expect(justified[5].fragments[1].xPt + justified[5].fragments[1].widthPt).toBeCloseTo(523.3, 1)
  })

  it('leaves legacy text and later pages unchanged outside a square-wrapped picture band', () => {
    const first = pageLines(legacySquareWrap.pages[0])
    expect(first.slice(0, 5).map((line) => line.baselinePt)).toEqual([
      82.7, 97.05, 111.4, 125.75, 140.1,
    ])
    expect(first.slice(0, 5).every((line) => line.xPt === 72)).toBe(true)
    expect(first[10].fragments).toHaveLength(1)
    expect(first[10].xPt).toBe(72)

    const third = pageLines(legacySquareWrap.pages[2])
    expect(third.map((line) => line.xPt)).toEqual([72, 72, 72, 72, 72, 72])
    expect(third.map((line) => line.baselinePt)).toEqual([
      82.7, 97.05, 111.4, 125.75, 140.1, 154.45,
    ])
    expect(third[5].text).toBe('Third page keeps normal width beside the earlier picture.')
  })
})

describe('legacy Word tight and through wrap layout against the reference', () => {
  const lineRight = (line: ReturnType<typeof pageLines>[number]) =>
    Math.max(...line.fragments.map((fragment) => fragment.xPt + fragment.widthPt))

  it('wraps legacy tight-wrapped pictures beside their stored bounds', () => {
    expect(legacyTightThroughWrap.notices).toEqual([])
    const images = legacyTightThroughWrap.pages[0].images
    expect(images).toHaveLength(1)
    expect(images[0]).toMatchObject({
      assetId: 'image-1',
      xPt: 343.3,
      topPt: 150,
      widthPt: 180,
      heightPt: 54,
    })
    const reference = legacyTightThroughWrapRef.pages[0].images![0]
    expect(Math.abs(images[0].xPt - reference.xPt)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(images[0].topPt - reference.yPt)).toBeLessThanOrEqual(0.5)
    const lines = pageLines(legacyTightThroughWrap.pages[0])
    expect(lines).toHaveLength(11)
    expect(lines[4].baselinePt).toBeCloseTo(140.1, 1)
    expect(lineRight(lines[4])).toBeGreaterThan(450)
    expect(lines[5].baselinePt).toBeCloseTo(154.45, 1)
    expect(lines[5].text.startsWith('Tight62')).toBe(true)
    expect(lineRight(lines[5])).toBeLessThanOrEqual(343.3 - 12.45)
    expect(lineRight(lines[5])).toBeLessThan(lineRight(lines[4]))
    expect(lines[9].xPt).toBe(72)
    expect(lines[10].text).toContain('Follow25')
  })

  it('wraps legacy through-wrapped pictures beside their stored bounds', () => {
    expect(legacyTightThroughWrap.notices).toEqual([])
    const images = legacyTightThroughWrap.pages[1].images
    expect(images).toHaveLength(1)
    expect(images[0]).toMatchObject({
      assetId: 'image-2',
      xPt: 72,
      topPt: 150,
      widthPt: 180,
      heightPt: 54,
    })
    const reference = legacyTightThroughWrapRef.pages[1].images![0]
    expect(Math.abs(images[0].xPt - reference.xPt)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(images[0].topPt - reference.yPt)).toBeLessThanOrEqual(0.5)
    const lines = pageLines(legacyTightThroughWrap.pages[1])
    expect(lines).toHaveLength(18)
    expect(lines[4].xPt).toBe(72)
    expect(lines[5].baselinePt).toBeCloseTo(154.45, 1)
    expect(lines[5].xPt).toBeCloseTo(72 + 180 + 12.45, 1)
    expect(lines[5].text.startsWith('Through42')).toBe(true)
    expect(lines[10].xPt).toBe(72)
    expect(lines[16].text).toContain('Through114')
    expect(lines[17].text).toBe('After tight and through wrap.')
  })

  it('keeps legacy layout unchanged around tight and through wrapped pictures', () => {
    expect(legacyTightThroughWrap.pages).toHaveLength(2)
    expect(legacyTightThroughWrap.notices).toEqual([])
    expect(comparePages(legacyTightThroughWrap.pages, legacyTightThroughWrapRef)).toEqual([])
    expect(compareImages(legacyTightThroughWrap.pages, legacyTightThroughWrapRef)).toEqual([])
    expect(
      legacyTightThroughWrap.pages.map((page) => pageLines(page).map((line) => line.text)),
    ).toEqual(legacyTightThroughWrapRef.pages.map((page) => page.lines.map((line) => line.text)))
  })
})

describe('legacy Word text colour layout against the reference', () => {
  it('keeps legacy text layout unchanged by run colours', () => {
    expect(legacyTextColours.pages).toHaveLength(1)
    expect(legacyTextColours.notices).toEqual([])
    expect(comparePages(legacyTextColours.pages, legacyTextColoursRef)).toEqual([])
    expect(pageLines(legacyTextColours.pages[0]).map((line) => line.text)).toEqual(
      legacyTextColoursRef.pages[0].lines.map((line) => line.text),
    )
  })

  it('paints legacy coloured runs on layout fragments', () => {
    const fragments = allFragments(legacyTextColours)
    const fragment = (text: string): Fragment => {
      const found = fragments.find((item) => item.text === text)
      if (!found) throw new Error(`missing fragment ${text}`)
      return found
    }
    expect(fragment('Legacy run colours follow.').color).toBeUndefined()
    expect(fragment('Default ink ').color).toBeUndefined()
    expect(fragment('red alert')).toMatchObject({ color: '#ff0000' })
    expect(fragment('green note')).toMatchObject({ color: '#00b050' })
    expect(fragment('blue link')).toMatchObject({ color: '#0000ff' })
    expect(fragment('Bold orange')).toMatchObject({ color: '#ed7d31', bold: true })
    expect(fragment('italic purple')).toMatchObject({ color: '#7030a0', italic: true })
    expect(fragment('underlined grey')).toMatchObject({ color: '#595959', underline: true })
    expect(fragment('larger teal')).toMatchObject({ color: '#008080', fontSizePt: 14 })
    expect(fragment('struck brown')).toMatchObject({ color: '#833c00', strike: true })
    expect(fragment('After the coloured text.').color).toBeUndefined()
    expect(
      fragments.find((item) => item.text.startsWith(' words with wrapping text'))?.color,
    ).toBeUndefined()
  })
})

describe('legacy Word custom tab layout against the reference', () => {
  const pageLines1 = () => pageLines(legacyCustomTabs.pages[0])

  it('aligns legacy tabbed text at stored left, centre and right tab stops', () => {
    expect(legacyCustomTabs.pages).toHaveLength(1)
    expect(legacyCustomTabs.notices).toEqual([])
    expect(comparePages(legacyCustomTabs.pages, legacyCustomTabsRef)).toEqual([])
    const [, left, centered, right] = pageLines1()
    expect(left.fragments).toHaveLength(2)
    expect(left.fragments[0]).toMatchObject({ text: 'Left tab:', xPt: 90 })
    expect(left.fragments[1].text).toBe('value starts at the left tab stop.')
    expect(left.fragments[1].xPt).toBeCloseTo(234, 2)

    expect(centered.fragments).toHaveLength(2)
    expect(centered.fragments[0]).toMatchObject({ text: 'Centred:', xPt: 90 })
    const centeredLabel = centered.fragments[1]
    expect(centeredLabel.text).toBe('centred label')
    expect(centeredLabel.xPt + centeredLabel.widthPt / 2).toBeCloseTo(378, 1)

    expect(right.fragments).toHaveLength(2)
    expect(right.fragments[0]).toMatchObject({ text: 'Right:', xPt: 90 })
    const rightLabel = right.fragments[1]
    expect(rightLabel.text).toBe('right label')
    expect(rightLabel.xPt + rightLabel.widthPt).toBeCloseTo(540, 1)
  })

  it('advances several legacy tabs across stored custom stops in one paragraph', () => {
    const multi = pageLines1()[4]
    expect(multi.fragments).toHaveLength(3)
    expect(multi.fragments.map((fragment) => fragment.text)).toEqual(['One', 'Two', 'Three'])
    expect(multi.fragments[0].xPt).toBeCloseTo(90, 1)
    expect(multi.fragments[1].xPt).toBeCloseTo(234, 2)
    const last = multi.fragments[2]
    expect(last.xPt + last.widthPt).toBeCloseTo(540, 1)
  })

  it('uses default legacy tab stops when no custom stops are stored', () => {
    const defaultLine = pageLines1()[5]
    expect(defaultLine.fragments).toHaveLength(2)
    expect(defaultLine.fragments[0]).toMatchObject({ text: 'Default:', xPt: 90 })
    const value = defaultLine.fragments[1]
    expect(value.text).toBe('default tab value')
    const reference = legacyCustomTabsRef.pages[0].lines[5].spans[1]
    expect(Math.abs(value.xPt - reference.xPt)).toBeLessThanOrEqual(0.5)
    expect(value.xPt).toBeCloseTo(160.866, 1)
  })

  it('keeps legacy text layout unchanged around custom tab stops', () => {
    expect(comparePages(legacyCustomTabs.pages, legacyCustomTabsRef)).toEqual([])
    expect(pageLines1().map((line) => line.text)).toEqual([
      'Before custom tabs.',
      'Left tab: value starts at the left tab stop.',
      'Centred: centred label',
      'Right: right label',
      'One Two Three',
      'Default: default tab value',
      'After custom tabs.',
    ])
    expect(pageLines1().map((line) => line.baselinePt)).toEqual([
      82.7, 105.05, 127.4, 149.75, 172.1, 194.45, 216.8,
    ])
    expect(pageLines1()[0].xPt).toBe(90)
    expect(pageLines1()[6].xPt).toBe(90)
  })
})

describe('legacy Word named paragraph style layout against the reference', () => {
  const linesOfPage = () => pageLines(legacyParagraphStyles.pages[0])

  it('keeps legacy text layout unchanged around named paragraph styles', () => {
    expect(legacyParagraphStyles.pages).toHaveLength(1)
    expect(legacyParagraphStyles.notices).toEqual([])
    expect(comparePages(legacyParagraphStyles.pages, legacyParagraphStylesRef)).toEqual([])
    const lines = linesOfPage()
    expect(lines.map((line) => line.text)).toEqual(
      legacyParagraphStylesRef.pages[0].lines.map((line) => line.text),
    )
    expect(lines[0]).toMatchObject({ baselinePt: 82.7, xPt: 90 })
    expect(lines[7].xPt).toBe(90)
    expect(
      Math.abs(lines[7].baselinePt - legacyParagraphStylesRef.pages[0].lines[7].baselinePt),
    ).toBeLessThanOrEqual(0.5)
  })

  it('paints legacy named style formatting and direct overrides on layout fragments', () => {
    const lines = linesOfPage()
    const reference = legacyParagraphStylesRef.pages[0].lines
    const notice = lines[1]
    expect(notice.text).toBe('Notice style paragraph with stored centre alignment and spacing.')
    expect(Math.abs(notice.xPt - reference[1].xPt)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(notice.baselinePt - reference[1].baselinePt)).toBeLessThanOrEqual(0.5)
    expect(notice.fragments[0]).toMatchObject({
      fontFamily: 'Calibri',
      fontSizePt: 14,
      bold: true,
      italic: false,
      color: '#1f4e79',
    })

    const quote = lines[2]
    expect(quote.text).toBe('Quote style inherits bold colour and size while adding italic, indent')
    expect(Math.abs(quote.xPt - reference[2].xPt)).toBeLessThanOrEqual(0.5)
    expect(quote.fragments[0]).toMatchObject({
      fontFamily: 'Calibri',
      fontSizePt: 14,
      bold: true,
      italic: true,
      color: '#1f4e79',
    })

    const direct = lines[5]
    expect(Math.abs(direct.xPt - reference[5].xPt)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(direct.baselinePt - reference[5].baselinePt)).toBeLessThanOrEqual(0.5)
    expect(direct.fragments).toHaveLength(2)
    expect(direct.fragments[0]).toMatchObject({
      text: 'Direct overrides keep style size but use red regular text',
      fontSizePt: 14,
      bold: false,
      color: '#ff0000',
    })
    expect(direct.fragments[1]).toMatchObject({
      text: ' and inherited notice',
      fontSizePt: 14,
      bold: true,
      color: '#1f4e79',
    })
    expect(lines[6].text).toBe('style.')
    expect(lines[6].fragments[0]).toMatchObject({
      fontSizePt: 14,
      bold: true,
      color: '#1f4e79',
    })
    expect(lines[0].fragments[0].color).toBeUndefined()
    expect(lines[7].fragments[0].color).toBeUndefined()
  })
})

describe('legacy Word body field layout against the reference', () => {
  const linesOfPage = () => pageLines(legacyBodyFields.pages[0])

  it('keeps legacy text layout unchanged around body fields', () => {
    expect(legacyBodyFields.pages).toHaveLength(1)
    expect(legacyBodyFields.notices).toEqual([])
    expect(comparePages(legacyBodyFields.pages, legacyBodyFieldsRef)).toEqual([])
    const lines = linesOfPage()
    expect(lines.map((line) => line.text)).toEqual(
      legacyBodyFieldsRef.pages[0].lines.map((line) => line.text),
    )
    expect(lines[0]).toMatchObject({ baselinePt: 82.7, xPt: 90 })
    expect(lines[2]).toMatchObject({ baselinePt: 127.4, xPt: 90 })
    expect(
      Math.abs(lines[1].baselinePt - legacyBodyFieldsRef.pages[0].lines[1].baselinePt),
    ).toBeLessThanOrEqual(0.5)
  })

  it('draws legacy body field result fragments with surrounding run formatting', () => {
    const fieldLine = linesOfPage()[1]
    expect(fieldLine.text).toBe(
      'Start IF true result middle Example link and Quoted body result end.',
    )
    const fragments = fieldLine.fragments
    expect(fragments[0]).toMatchObject({ text: 'Start ', bold: true })
    expect(fragments.find((fragment) => fragment.text === 'Example link')).toMatchObject({
      italic: true,
      color: '#0000ff',
    })
    expect(fragments.find((fragment) => fragment.text === 'Quoted body result')).toMatchObject({
      underline: true,
    })
    expect(fragments[fragments.length - 1]).toMatchObject({ text: ' end.', bold: true })
  })
})

describe('legacy Word body page field layout against the reference', () => {
  it('draws stored legacy body page number fields on each page', () => {
    expect(legacyBodyPageFields.pages).toHaveLength(3)
    expect(legacyBodyPageFields.notices).toEqual([])
    expect(comparePages(legacyBodyPageFields.pages, legacyBodyPageFieldsRef)).toEqual([])
    expect(
      legacyBodyPageFields.pages.map((page) => pageLines(page).map((line) => line.text)),
    ).toEqual([
      ['First page body field: 1 of 3.'],
      ['Second page body field: 2 of 3.'],
      ['Third page body field: 3 of 3.'],
    ])
    for (const page of legacyBodyPageFields.pages) {
      expect(pageLines(page)[0]).toMatchObject({ xPt: 90, baselinePt: 82.7 })
    }
  })
})

describe('legacy Word body reference field layout against the reference', () => {
  it('draws stored legacy body reference fields', () => {
    expect(legacyBodyReferenceFields.pages).toHaveLength(2)
    expect(legacyBodyReferenceFields.notices).toEqual([])
    expect(comparePages(legacyBodyReferenceFields.pages, legacyBodyReferenceFieldsRef)).toEqual([])
    const first = pageLines(legacyBodyReferenceFields.pages[0])
    expect(first.map((line) => line.text)).toEqual([
      'Reference target text.',
      'Body references: Reference target text. / 1.',
    ])
    expect(first.map((line) => line.baselinePt)).toEqual([82.7, 105.05])
    const second = pageLines(legacyBodyReferenceFields.pages[1])
    expect(second.map((line) => line.text)).toEqual([
      'Repeated references: Reference target text. / 1.',
    ])
    expect(second[0]).toMatchObject({ xPt: 90, baselinePt: 82.7 })
    for (const line of first) expect(line.xPt).toBe(90)
  })
})

describe('legacy Word body form text field layout against the reference', () => {
  it('draws stored legacy body form text fields', () => {
    expect(legacyBodyFormTextFields.pages).toHaveLength(1)
    expect(legacyBodyFormTextFields.notices).toEqual([])
    expect(comparePages(legacyBodyFormTextFields.pages, legacyBodyFormTextFieldsRef)).toEqual([])
    const lines = pageLines(legacyBodyFormTextFields.pages[0])
    expect(lines.map((line) => line.text)).toEqual([
      'Form text: Filled form text end.',
      'Second field: Another value.',
    ])
    expect(lines.map((line) => line.baselinePt)).toEqual([82.7, 105.05])
    for (const line of lines) expect(line.xPt).toBe(90)
    expect(
      lines[0].fragments.find((fragment) => fragment.text === 'Filled form text'),
    ).toMatchObject({ bold: true })
    expect(lines[1].fragments).toEqual([
      expect.objectContaining({ text: 'Second field: Another value.', bold: false }),
    ])
  })
})

describe('legacy Word body document-information field layout against the reference', () => {
  it('draws stored legacy body document-information fields', () => {
    expect(legacyBodyDocumentInfoFields.pages).toHaveLength(1)
    expect(legacyBodyDocumentInfoFields.notices).toEqual([])
    expect(
      comparePages(legacyBodyDocumentInfoFields.pages, legacyBodyDocumentInfoFieldsRef),
    ).toEqual([])
    const lines = pageLines(legacyBodyDocumentInfoFields.pages[0])
    expect(lines.map((line) => line.text)).toEqual([
      'Title and subject: Fixture Info Title / Fixture Info Subject.',
      'Author and editor: Fixture Info Author / Fixture Info Editor.',
      'File and properties: legacy-body-document-info-fields.doc / Fixture Info Title / Fixture Info Company.',
    ])
    expect(lines.map((line) => line.baselinePt)).toEqual([82.7, 105.05, 127.4])
    for (const line of lines) expect(line.xPt).toBe(90)
  })
})

describe('legacy Word header and footer document-information field layout against the reference', () => {
  it('draws stored document-information fields in legacy headers and footers', () => {
    expect(legacyHeaderFooterDocumentInfoFields.pages).toHaveLength(1)
    expect(legacyHeaderFooterDocumentInfoFields.notices).toEqual([])
    expect(
      comparePages(
        legacyHeaderFooterDocumentInfoFields.pages,
        legacyHeaderFooterDocumentInfoFieldsRef,
      ),
    ).toEqual([])
    const lines = pageLines(legacyHeaderFooterDocumentInfoFields.pages[0])
    expect(lines.map((line) => line.text)).toEqual([
      'Header: Fixture Info Title / legacy-header-footer-document-info-fields.doc.',
      'Header and footer document-information fields.',
      'Footer info: Fixture Info Subject / Fixture Info Author.',
      'Footer details: Fixture Info Editor / Fixture Info Title.',
    ])
    for (const [index, baseline] of [39.05, 82.7, 715.55, 737.9].entries()) {
      expect(Math.abs(lines[index].baselinePt - baseline)).toBeLessThanOrEqual(0.5)
      expect(lines[index].xPt).toBe(90)
    }
  })
})

describe('legacy Word stored-result field layout against the reference', () => {
  it('draws stored legacy body fields for remaining stored-result codes', async () => {
    expect(legacyStoredResultFields.pages).toHaveLength(1)
    expect(legacyStoredResultFields.notices).toEqual([])
    expect(comparePages(legacyStoredResultFields.pages, legacyStoredResultFieldsRef)).toEqual([])
    const lines = pageLines(legacyStoredResultFields.pages[0])
    expect(lines.map((line) => line.text)).toEqual([
      'Merge and user: Merge value / User value.',
      'Created and saved: 1/2/2026 3:04:05 AM / 1/2/2026 3:04:05 AM.',
      'Variable and object: Variable value / Embed result / Control result.',
      'Footer: Story variable / 1.',
    ])
    expect(lines.slice(0, 3).map((line) => line.baselinePt)).toEqual([82.7, 105.05, 127.4])
    for (const line of lines) expect(line.xPt).toBe(90)
    const bytes = loadFixture('legacy-stored-result-fields.doc')
    for (const token of [
      'FILLIN',
      'MACROBUTTON',
      'DATE',
      'TIME',
      'PRINTDATE',
      'SEQ',
      'STYLEREF',
      'TOC',
    ]) {
      const patched = await layoutDocument(
        replaceLegacyFieldToken(bytes, ' DOCVARIABLE Version ', token),
        fonts,
      )
      expect(patched.notices).toEqual([])
      expect(comparePages(patched.pages, legacyStoredResultFieldsRef)).toEqual([])
    }
  })

  it('draws stored legacy header and footer fields for remaining stored-result codes', async () => {
    const footer = pageLines(legacyStoredResultFields.pages[0]).at(-1)!
    expect(footer.text).toBe('Footer: Story variable / 1.')
    expect(Math.abs(footer.baselinePt - 737.9)).toBeLessThanOrEqual(0.5)
    expect(footer.xPt).toBe(90)
    const bytes = loadFixture('legacy-stored-result-fields.doc')
    for (const token of [
      'FILLIN',
      'MACROBUTTON',
      'MERGEFIELD',
      'USERNAME',
      'CREATEDATE',
      'SAVEDATE',
      'DATE',
      'TIME',
      'PRINTDATE',
      'SEQ',
      'STYLEREF',
      'TOC',
      'EMBED',
      'CONTROL',
    ]) {
      const patched = await layoutDocument(
        replaceLegacyFieldToken(bytes, ' DOCVARIABLE StoryVar ', token),
        fonts,
      )
      expect(patched.notices).toEqual([])
      expect(comparePages(patched.pages, legacyStoredResultFieldsRef)).toEqual([])
    }
  })
})

describe('legacy Word header and footer reference field layout against the reference', () => {
  it('draws stored reference and link fields in legacy headers and footers', () => {
    expect(legacyHeaderFooterReferenceFields.pages).toHaveLength(1)
    expect(legacyHeaderFooterReferenceFields.notices).toEqual([])
    expect(
      comparePages(legacyHeaderFooterReferenceFields.pages, legacyHeaderFooterReferenceFieldsRef),
    ).toEqual([])
    const lines = pageLines(legacyHeaderFooterReferenceFields.pages[0])
    expect(lines.map((line) => line.text)).toEqual([
      'Header: Example link / Reference target text. / 1.',
      'Reference target text.',
      'Header and footer reference fields.',
      'Footer: 1 / Reference target text. / Example link.',
    ])
    for (const [index, baseline] of [39.05, 82.7, 105.05, 737.9].entries()) {
      expect(Math.abs(lines[index].baselinePt - baseline)).toBeLessThanOrEqual(0.5)
      expect(lines[index].xPt).toBe(90)
    }
  })
})

describe('legacy Word header and footer picture layout against the reference', () => {
  it('keeps legacy page layout unchanged around header and footer pictures', () => {
    expect(legacyHeaderFooterPictures.pages).toHaveLength(2)
    expect(legacyHeaderFooterPictures.notices).toEqual([])
    expect(comparePages(legacyHeaderFooterPictures.pages, legacyHeaderFooterPicturesRef)).toEqual(
      [],
    )
    expect(compareImages(legacyHeaderFooterPictures.pages, legacyHeaderFooterPicturesRef)).toEqual(
      [],
    )
    expect(legacyHeaderFooterPictures.pages[0].images).toHaveLength(2)
    expect(legacyHeaderFooterPictures.pages[1].images).toHaveLength(2)
  })

  it('repeats legacy header and footer pictures with their text and page fields', () => {
    for (const [index, page] of legacyHeaderFooterPictures.pages.entries()) {
      const lines = pageLines(page)
      const bodyLine =
        index === 0
          ? 'First page with the legacy header logo and footer badge.'
          : 'Second page repeats the legacy header logo and footer badge.'
      expect(lines.map((line) => line.text)).toEqual([
        'Legacy header text',
        bodyLine,
        `Footer note - Page ${index + 1} of 2`,
      ])
      expect(Math.abs(lines[0].baselinePt - 64.35)).toBeLessThanOrEqual(0.5)
      expect(Math.abs(lines[2].baselinePt - 737.9)).toBeLessThanOrEqual(0.5)
      expect(page.images.map((image) => image.assetId)).toEqual(['image-1', 'image-2'])
      const [headerImage, footerImage] = page.images
      const referenceImages = legacyHeaderFooterPicturesRef.pages[index].images!
      expect(headerImage.topPt).toBeCloseTo(28.35, 2)
      expect(headerImage.widthPt).toBeCloseTo(72, 0)
      expect(headerImage.heightPt).toBeCloseTo(36, 0)
      expect(Math.abs(headerImage.xPt - referenceImages[0].xPt)).toBeLessThanOrEqual(0.5)
      expect(footerImage.topPt).toBeCloseTo(720, 1)
      expect(footerImage.widthPt).toBeCloseTo(54, 0)
      expect(footerImage.heightPt).toBeCloseTo(27, 0)
      expect(Math.abs(footerImage.xPt - referenceImages[1].xPt)).toBeLessThanOrEqual(0.5)
    }
  })

  it('draws legacy wrapped anchored pictures in headers and footers', () => {
    expect(legacyHeaderFooterWrappedPictures.pages).toHaveLength(2)
    expect(legacyHeaderFooterWrappedPictures.notices).toEqual([])
    expect(
      comparePages(legacyHeaderFooterWrappedPictures.pages, legacyHeaderFooterWrappedPicturesRef),
    ).toEqual([])
    expect(
      compareImages(legacyHeaderFooterWrappedPictures.pages, legacyHeaderFooterWrappedPicturesRef),
    ).toEqual([])
    for (const [index, page] of legacyHeaderFooterWrappedPictures.pages.entries()) {
      expect(page.images).toHaveLength(4)
      const byId = new Map(page.images.map((image) => [image.assetId, image]))
      expect([...byId.keys()].sort()).toEqual(['image-1', 'image-2', 'image-3', 'image-4'])
      expect(byId.get('image-1')).toMatchObject({ xPt: 90, topPt: 28.35, widthPt: 72 })
      expect(byId.get('image-2')).toMatchObject({ xPt: 468, topPt: 28.35, widthPt: 72 })
      expect(byId.get('image-3')).toMatchObject({ xPt: 90, topPt: 708.65, widthPt: 72 })
      expect(byId.get('image-4')).toMatchObject({ xPt: 486, topPt: 720, widthPt: 54 })
      expect(pageLines(page).map((line) => line.text)).toEqual([
        `Wrapped header text - Page ${index + 1}`,
        index === 0
          ? 'First page with wrapped header and footer pictures.'
          : 'Second page repeats wrapped header and footer pictures.',
        `Wrapped footer note - Page ${index + 1} of 2`,
      ])
    }
  })
})

describe('legacy Word header and footer list layout against the reference', () => {
  it('applies legacy list formats and suffixes in headers and footers', () => {
    expect(legacyHeaderFooterLists.notices).toEqual([])
    for (const page of legacyHeaderFooterLists.pages) {
      const lines = pageLines(page)
      expect(lines.slice(0, 4).map((line) => line.text)).toEqual([
        '\u2022Header bullet one',
        '\u2022Header bullet two',
        '4. Header number four',
        '5. Header number five',
      ])
      expect(lines.slice(6, 8).map((line) => line.text)).toEqual([
        'b. Footer letter b',
        'c. Footer letter c',
      ])
      for (const line of [...lines.slice(0, 4), ...lines.slice(6, 8)]) {
        expect(line.xPt).toBeCloseTo(108.1, 0)
        expect(line.fragments[0]).toMatchObject({
          fontFamily: 'Calibri',
          fontSizePt: 11,
        })
      }
      expect(lines[2].fragments[0].text).toBe('4.')
      expect(lines[2].fragments[1].xPt).toBeCloseTo(126.1, 0)
    }
  })

  it('numbers legacy header and footer stories from their stored starts', () => {
    for (const [index, page] of legacyHeaderFooterLists.pages.entries()) {
      const lines = pageLines(page)
      expect(lines[0].text).toBe('\u2022Header bullet one')
      expect(lines[2].text).toBe('4. Header number four')
      expect(lines[3].text).toBe('5. Header number five')
      expect(lines[6].text).toBe('b. Footer letter b')
      expect(lines[7].text).toBe('c. Footer letter c')
      expect(lines[2].fragments[0].text).toBe('4.')
      expect(lines[3].fragments[0].text).toBe('5.')
      expect(lines[8].text).toBe(`Footer list note - Page ${index + 1} of 2`)
    }
  })

  it('keeps legacy page layout unchanged around header and footer lists', () => {
    expect(legacyHeaderFooterLists.pages).toHaveLength(2)
    expect(legacyHeaderFooterLists.notices).toEqual([])
    expect(comparePages(legacyHeaderFooterLists.pages, legacyHeaderFooterListsRef)).toEqual([])
    expect(compareImages(legacyHeaderFooterLists.pages, legacyHeaderFooterListsRef)).toEqual([])
    for (const [index, page] of legacyHeaderFooterLists.pages.entries()) {
      expect(pageLines(page).map((line) => line.text)).toEqual([
        '\u2022Header bullet one',
        '\u2022Header bullet two',
        '4. Header number four',
        '5. Header number five',
        `Header list note - Page ${index + 1}`,
        index === 0
          ? 'First page with header and footer lists.'
          : 'Second page repeats header and footer lists.',
        'b. Footer letter b',
        'c. Footer letter c',
        `Footer list note - Page ${index + 1} of 2`,
      ])
    }
  })
})

describe('legacy Word table row layout against the reference', () => {
  it('splits legacy table rows across pages as stored', () => {
    expect(legacyTableRowLayout.pages).toHaveLength(4)
    expect(legacyTableRowLayout.notices).toEqual([])
    expect(comparePages(legacyTableRowLayout.pages, legacyTableRowLayoutRef)).toEqual([])
    expect(
      pageLines(legacyTableRowLayout.pages[0]).some((line) => line.text === 'Split cell line 2.'),
    ).toBe(true)
    expect(
      pageLines(legacyTableRowLayout.pages[0]).some((line) => line.text === 'Split cell line 3.'),
    ).toBe(false)
    expect(
      pageLines(legacyTableRowLayout.pages[1]).some((line) => line.text === 'Split cell line 3.'),
    ).toBe(true)
    expect(
      pageLines(legacyTableRowLayout.pages[1]).some((line) => line.text === 'Split cell line 29.'),
    ).toBe(true)
    expect(
      pageLines(legacyTableRowLayout.pages[1]).some((line) => line.text === 'Split cell line 30.'),
    ).toBe(false)
    expect(
      pageLines(legacyTableRowLayout.pages[2]).some((line) => line.text === 'Split cell line 30.'),
    ).toBe(true)
    expect(
      pageLines(legacyTableRowLayout.pages[2]).some((line) => line.text === 'Split cell line 56.'),
    ).toBe(true)
    const page1Shade = rectsOf(legacyTableRowLayout, 0, '#fff2cc')
    const page2Shade = rectsOf(legacyTableRowLayout, 1, '#fff2cc')
    expect(page1Shade).toHaveLength(1)
    expect(page1Shade[0].heightPt).toBeGreaterThan(40)
    expect(page2Shade).toHaveLength(1)
    expect(page2Shade[0].heightPt).toBeGreaterThan(590)
    expect(
      linesOf(legacyTableRowLayout, 1).some(
        (line) => Math.abs(line.y1Pt - line.y2Pt) < 0.01 && Math.abs(line.y1Pt - 699.2) < 0.05,
      ),
    ).toBe(true)
    expect(
      linesOf(legacyTableRowLayout, 2).some(
        (line) => Math.abs(line.y1Pt - line.y2Pt) < 0.01 && Math.abs(line.y1Pt - 699.15) < 0.05,
      ),
    ).toBe(true)
  })

  it('keeps non-splitting legacy table rows whole', () => {
    const page4 = pageLines(legacyTableRowLayout.pages[3])
    expect(page4[0].text).toBe('Centered header A Centered header B')
    expect(page4[1].text).toBe('Whole cell line 1. Whole B')
    expect(page4[6].text).toBe('Whole cell line 6.')
    expect(page4[7].text).toBe('After centered table.')
    expect(page4.filter((line) => line.text.startsWith('Whole cell line'))).toHaveLength(6)
    expect(
      pageLines(legacyTableRowLayout.pages[2]).some((line) =>
        line.text.startsWith('Whole cell line'),
      ),
    ).toBe(false)
    expect(
      linesOf(legacyTableRowLayout, 3).some(
        (line) => Math.abs(line.y1Pt - line.y2Pt) < 0.01 && Math.abs(line.y1Pt - 229.45) < 0.05,
      ),
    ).toBe(true)
  })

  it('applies stored exact-height rules to legacy table rows', () => {
    const horizontal = linesOf(legacyTableRowLayout, 0).filter(
      (line) => Math.abs(line.y1Pt - line.y2Pt) < 0.01 && line.color === '#808080',
    )
    const exactTop = horizontal.find(
      (line) => Math.abs(line.y1Pt - 608.85) < 0.05 && line.x1Pt < 115 && line.x2Pt > 354,
    )
    const exactBottom = horizontal.find(
      (line) => Math.abs(line.y1Pt - 668.85) < 0.05 && line.x1Pt < 115 && line.x2Pt > 354,
    )
    expect(exactTop).toBeDefined()
    expect(exactBottom).toBeDefined()
    expect(exactBottom!.y1Pt - exactTop!.y1Pt).toBeCloseTo(60, 2)
    const exact = pageLines(legacyTableRowLayout.pages[0]).find(
      (line) => line.text === 'Exact short A Exact B',
    )!
    expect(exact.baselinePt).toBeGreaterThan(exactTop!.y1Pt)
    expect(exact.baselinePt).toBeLessThan(exactBottom!.y1Pt)
  })

  it('aligns legacy tables as stored', () => {
    const page1 = pageLines(legacyTableRowLayout.pages[0])
    const page4 = pageLines(legacyTableRowLayout.pages[3])
    const center = page1.find((line) => line.text === 'Centered header A Centered header B')!
    const right = page4.find((line) => line.text === 'Right A Right B')!
    const left = page4.find((line) => line.text === 'Left A Left B')!
    expect(center.xPt).toBeCloseTo(120.5, 0)
    expect(right.xPt).toBeCloseTo(245.5, 0)
    expect(left.xPt).toBeCloseTo(95.25, 0)
    const topEdges = (pageIndex: number, yPt: number) =>
      linesOf(legacyTableRowLayout, pageIndex).filter(
        (line) => Math.abs(line.y1Pt - line.y2Pt) < 0.01 && Math.abs(line.y1Pt - yPt) < 0.05,
      )
    const assertTableEdges = (pageIndex: number, yPt: number, leftPt: number, rightPt: number) => {
      const edges = topEdges(pageIndex, yPt)
      expect(edges.length).toBeGreaterThan(0)
      expect(Math.min(...edges.map((line) => Math.min(line.x1Pt, line.x2Pt)))).toBeCloseTo(
        leftPt,
        2,
      )
      expect(Math.max(...edges.map((line) => Math.max(line.x1Pt, line.x2Pt)))).toBeCloseTo(
        rightPt,
        2,
      )
    }
    assertTableEdges(0, 586.05, 114.75, 514.75)
    assertTableEdges(3, 252.3, 239.75, 539.75)
    assertTableEdges(3, 297.95, 89.75, 339.75)
  })

  it('repeats legacy header rows on continuation pages', () => {
    for (const pageIndex of [1, 2, 3]) {
      const first = pageLines(legacyTableRowLayout.pages[pageIndex])[0]
      expect(first.text).toBe('Centered header A Centered header B')
      expect(first.baselinePt).toBeCloseTo(83.2, 1)
      expect(first.fragments.every((fragment) => fragment.bold)).toBe(true)
      const headerShading = rectsOf(legacyTableRowLayout, pageIndex, '#d9e2f3').filter(
        (rect) => Math.abs(rect.yPt - 72) < 0.05,
      )
      expect(headerShading).toHaveLength(2)
    }
  })
})

describe('legacy Word character style layout against the reference', () => {
  it('keeps legacy text layout unchanged around named character styles', () => {
    expect(legacyCharacterStyles.pages).toHaveLength(1)
    expect(legacyCharacterStyles.notices).toEqual([])
    expect(comparePages(legacyCharacterStyles.pages, legacyCharacterStylesRef)).toEqual([])
    expect(pageLines(legacyCharacterStyles.pages[0]).map((line) => line.text)).toEqual(
      legacyCharacterStylesRef.pages[0].lines.map((line) => line.text),
    )
  })

  it('paints legacy named character styles and direct overrides on fragments', () => {
    const lines = pageLines(legacyCharacterStyles.pages[0])
    const styled = lines.find((line) => line.text.startsWith('Strong style text'))!
    expect(
      styled.fragments.find((fragment) => fragment.text === 'Strong style text'),
    ).toMatchObject({
      fontFamily: 'Calibri',
      fontSizePt: 11,
      bold: true,
      italic: false,
      color: '#c00000',
    })
    expect(
      styled.fragments.find(
        (fragment) => fragment.text === 'Emphasis inherits bold colour and adds italic',
      ),
    ).toMatchObject({ bold: true, italic: true, color: '#c00000' })
    expect(
      styled.fragments.find((fragment) => fragment.text === 'direct blue regular override'),
    ).toMatchObject({ bold: false, italic: false, color: '#0000ff' })
    const tableLine = lines.find((line) => line.text.includes('Strong table cell'))!
    expect(
      tableLine.fragments.find((fragment) => fragment.text === 'Strong table cell'),
    ).toMatchObject({ bold: true, color: '#c00000' })
    expect(
      tableLine.fragments.find((fragment) => fragment.text === 'Emphasis table cell'),
    ).toMatchObject({ bold: true, italic: true, color: '#c00000' })
    expect(
      lines.find((line) => line.text === 'After styled character runs.')!.fragments[0].color,
    ).toBeUndefined()
  })
})

describe('legacy Word decimal tab layout against the reference', () => {
  const page = () => pageLines(legacyDecimalTabs.pages[0])

  it('aligns legacy numbers on their decimal point at stored decimal tab stops', () => {
    expect(legacyDecimalTabs.notices).toEqual([])
    const lines = page()
    const decimal = lines.find((line) => line.text === 'Decimal: 123.45 tail')!
    const reference = legacyDecimalTabsRef.pages[0].lines.find(
      (line) => line.text === 'Decimal: 123.45 tail',
    )!
    expect(decimal.fragments).toHaveLength(2)
    expect(decimal.fragments[0]).toMatchObject({ text: 'Decimal:', xPt: 90 })
    expect(decimal.fragments[1].text).toBe('123.45 tail')
    expect(Math.abs(decimal.fragments[1].xPt - reference.spans[1].xPt)).toBeLessThanOrEqual(0.5)
    const long = lines.find((line) => line.text === 'Long: 1234.5 tail')!
    const longRef = legacyDecimalTabsRef.pages[0].lines.find(
      (line) => line.text === 'Long: 1234.5 tail',
    )!
    expect(Math.abs(long.fragments[1].xPt - longRef.spans[1].xPt)).toBeLessThanOrEqual(0.5)
  })

  it('aligns legacy whole numbers at stored decimal tab stops', () => {
    const whole = page().find((line) => line.text === 'Whole: 42')!
    expect(whole.fragments).toHaveLength(2)
    expect(whole.fragments[1].text).toBe('42')
    const reference = legacyDecimalTabsRef.pages[0].lines.find((line) => line.text === 'Whole: 42')!
    expect(Math.abs(whole.fragments[1].xPt - reference.spans[1].xPt)).toBeLessThanOrEqual(0.5)
    expect(whole.fragments[1].xPt + whole.fragments[1].widthPt).toBeCloseTo(234, 1)
  })

  it('advances several legacy tabs across stored decimal and other custom stops', () => {
    const mixed = page().find((line) => line.text === 'Mixed: 12.5 right end')!
    expect(mixed.fragments.map((fragment) => fragment.text)).toEqual([
      'Mixed:',
      '12.5',
      'right end',
    ])
    const reference = legacyDecimalTabsRef.pages[0].lines.find(
      (line) => line.text === 'Mixed: 12.5 right end',
    )!
    expect(Math.abs(mixed.fragments[1].xPt - reference.spans[1].xPt)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(mixed.fragments[2].xPt - reference.spans[2].xPt)).toBeLessThanOrEqual(0.5)
    expect(mixed.fragments[2].xPt + mixed.fragments[2].widthPt).toBeCloseTo(378, 1)
  })

  it('keeps legacy text layout unchanged around decimal tab stops', () => {
    expect(legacyDecimalTabs.pages).toHaveLength(1)
    expect(legacyDecimalTabs.notices).toEqual([])
    expect(comparePages(legacyDecimalTabs.pages, legacyDecimalTabsRef)).toEqual([])
    expect(page().map((line) => line.text)).toEqual(
      legacyDecimalTabsRef.pages[0].lines.map((line) => line.text),
    )
  })
})

describe('legacy Word tab leader layout against the reference', () => {
  const page = () => pageLines(legacyTabLeaders.pages[0])
  const patchedLeader = (needle: number[], value: number) => {
    const bytes = loadFixture('legacy-tab-leaders.doc').slice()
    let at = -1
    outer: for (let index = 0; index + needle.length <= bytes.length; index += 1) {
      for (let offset = 0; offset < needle.length; offset += 1) {
        if (bytes[index + offset] !== needle[offset]) continue outer
      }
      at = index
      break
    }
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at + 4] = value
    return bytes
  }

  it('fills legacy tab gaps with stored heavy leaders', async () => {
    const result = await layoutDocument(patchedLeader([0x00, 0x01, 0x40, 0x0b, 0x08], 0x20), fonts)
    expect(result.notices).toEqual([])
    const line = pageLines(result.pages[0]).find((candidate) => candidate.text.startsWith('Dots'))!
    expect(line.text).toMatch(/^Dots_+value$/)
    expect(line.fragments).toHaveLength(2)
    expect(line.fragments[0].text).toMatch(/^Dots_+$/)
    expect(line.fragments[1]).toMatchObject({ text: 'value' })
    expect(line.fragments[1].xPt).toBeCloseTo(234, 1)
  })

  it('fills legacy tab gaps with stored middle-dot leaders', async () => {
    const result = await layoutDocument(patchedLeader([0x00, 0x01, 0x40, 0x0b, 0x00], 0x28), fonts)
    expect(result.notices).toEqual([])
    const line = pageLines(result.pages[0]).find((candidate) => candidate.text.startsWith('Plain'))!
    expect(line.text).toMatch(/^Plain\u00b7+value$/)
    expect(line.fragments).toHaveLength(2)
    expect(line.fragments[0].text).toMatch(/^Plain\u00b7+$/)
    expect(line.fragments[1]).toMatchObject({ text: 'value' })
    expect(line.fragments[1].xPt).toBeCloseTo(234, 1)
  })

  it('fills legacy tab gaps with stored dot leaders', () => {
    expect(legacyTabLeaders.notices).toEqual([])
    const line = page().find((candidate) => candidate.text.startsWith('Dots'))!
    expect(line.text).toBe(`Dots${'.'.repeat(44)}value`)
    expect(line.fragments).toHaveLength(2)
    expect(line.fragments[0]).toMatchObject({ text: `Dots${'.'.repeat(44)}` })
    expect(line.fragments[0].xPt).toBeCloseTo(90, 1)
    expect(line.fragments[0].xPt + line.fragments[0].widthPt).toBeCloseTo(234, 1)
    expect(line.fragments[1]).toMatchObject({ text: 'value' })
    expect(line.fragments[1].xPt).toBeCloseTo(234, 1)
  })

  it('fills legacy tab gaps with stored hyphen leaders', () => {
    const line = page().find((candidate) => candidate.text.startsWith('Hyphens'))!
    expect(line.text).toBe(`Hyphens${'-'.repeat(67)}value`)
    expect(line.fragments).toHaveLength(2)
    expect(line.fragments[0]).toMatchObject({ text: `Hyphens${'-'.repeat(67)}` })
    expect(line.fragments[0].xPt).toBeCloseTo(90, 1)
    expect(line.fragments[0].xPt + line.fragments[0].widthPt).toBeCloseTo(354, 1)
    expect(line.fragments[1]).toMatchObject({ text: 'value' })
    expect(line.fragments[1].xPt).toBeCloseTo(354, 1)
    expect(line.fragments[1].xPt + line.fragments[1].widthPt).toBeCloseTo(378, 1)
  })

  it('fills legacy tab gaps with stored underscore leaders', () => {
    const line = page().find((candidate) => candidate.text.startsWith('Underscore'))!
    expect(line.text).toBe(`Underscore${'_'.repeat(24)}value`)
    expect(line.fragments).toHaveLength(2)
    expect(line.fragments[0]).toMatchObject({ text: `Underscore${'_'.repeat(24)}` })
    expect(line.fragments[0].xPt).toBeCloseTo(90, 1)
    expect(line.fragments[0].xPt + line.fragments[0].widthPt).toBeCloseTo(272, 1)
    expect(line.fragments[1]).toMatchObject({ text: 'value' })
    expect(line.fragments[1].xPt).toBeCloseTo(272, 1)
  })

  it('keeps legacy text layout unchanged around tab leaders', () => {
    expect(legacyTabLeaders.pages).toHaveLength(1)
    expect(legacyTabLeaders.notices).toEqual([])
    expect(comparePages(legacyTabLeaders.pages, legacyTabLeadersRef)).toEqual([])
    expect(compareImages(legacyTabLeaders.pages, legacyTabLeadersRef)).toEqual([])
    expect(page().map((line) => line.text)).toEqual(
      legacyTabLeadersRef.pages[0].lines.map((line) => line.text),
    )
    const plain = page().find((line) => line.text === 'Plain value')!
    expect(plain.fragments).toHaveLength(2)
    expect(plain.fragments[0]).toMatchObject({ text: 'Plain' })
    expect(plain.fragments[1]).toMatchObject({ text: 'value' })
    expect(plain.fragments[1].xPt).toBeCloseTo(234, 1)
    expect(page().find((line) => line.text === 'After tab leaders.')!.baselinePt).toBeCloseTo(
      194.45,
      1,
    )
  })
})

describe('legacy Word wrapped rotated anchored picture layout against the reference', () => {
  const pages = () => legacyAnchoredPictureWrappedRotation.pages
  const linesOn = (index: number) => pageLines(pages()[index])

  it('draws legacy square-wrapped rotated anchored pictures and wraps lines beside the reference image box', () => {
    expect(pages()).toHaveLength(3)
    expect(legacyAnchoredPictureWrappedRotation.notices).toEqual([])
    const page1 = pages()[0]
    const page2 = pages()[1]
    expect(page1.images).toHaveLength(1)
    expect(page2.images).toHaveLength(1)
    expect(page1.images[0].rotation).toBe(90)
    expect(page2.images[0].rotation).toBe(45)
    expect(page1.images[0].xPt).toBeCloseTo(72, 1)
    expect(page1.images[0].topPt).toBeCloseTo(81, 1)
    expect(page1.images[0].widthPt).toBeCloseTo(54, 1)
    expect(page1.images[0].heightPt).toBeCloseTo(108, 1)
    const wrappedLine = linesOn(0)[0]
    expect(wrappedLine.text.startsWith('Word1 sample text')).toBe(true)
    expect(wrappedLine.xPt).toBeCloseTo(135.1, 1)
    expect(linesOn(1)[4].text).toBe(legacyAnchoredPictureWrappedRotationRef.pages[1].lines[4].text)
    expect(linesOn(1)[4].xPt).toBeCloseTo(72, 1)
  })

  it('draws legacy top-and-bottom wrapped rotated anchored pictures and moves overlapping lines below the reference image box', () => {
    const page3 = pages()[2]
    expect(page3.images).toHaveLength(1)
    const image = page3.images[0]
    expect(image.rotation).toBe(90)
    expect(image.topPt).toBeCloseTo(135, 1)
    expect(Math.abs(image.topPt + image.heightPt - 243)).toBeLessThanOrEqual(0.1)
    const lines = linesOn(2)
    for (const line of lines.slice(0, 4)) expect(line.xPt).toBeCloseTo(72, 1)
    expect(lines[4].xPt).toBeCloseTo(72, 1)
    expect(Math.abs(lines[4].baselinePt - 253.7)).toBeLessThanOrEqual(0.1)
  })

  it('aligns legacy wrapped rotated anchored pictures at stored margins', () => {
    const leftAligned = pages()[0].images[0]
    const rightAligned = pages()[1].images[0]
    expect(leftAligned.xPt).toBeCloseTo(72, 1)
    expect(rightAligned.xPt + rightAligned.widthPt).toBeCloseTo(523.3, 1)
    expect(Math.abs(rightAligned.xPt - 408.75)).toBeLessThanOrEqual(0.1)
  })

  it('uses LibreOffice default wrap distances for rotated wrapped legacy anchors without stored distances', () => {
    const image = pages()[0].images[0]
    const wrappedLine = linesOn(0)[0]
    const imageRight = image.xPt + image.widthPt
    expect(wrappedLine.xPt - imageRight).toBeCloseTo(9.05, 1)
    const movedLine = linesOn(2)[4]
    const topBottomImage = pages()[2].images[0]
    const bandBottom = topBottomImage.topPt + topBottomImage.heightPt
    expect(movedLine.baselinePt - bandBottom).toBeCloseTo(10.7, 1)
  })

  it('keeps legacy page layout unchanged around wrapped rotated anchored pictures', () => {
    expect(comparePages(pages(), legacyAnchoredPictureWrappedRotationRef)).toEqual([])
    expect(compareImages(pages(), legacyAnchoredPictureWrappedRotationRef)).toEqual([])
    expect(pages().map((page) => pageLines(page).map((line) => line.text))).toEqual(
      legacyAnchoredPictureWrappedRotationRef.pages.map((page) =>
        page.lines.map((line) => line.text),
      ),
    )
  })
})

describe('legacy Word cropped rotated anchored picture layout against the reference', () => {
  const pages = () => legacyAnchoredPictureCropRotation.pages
  const linesOn = (index: number) => pageLines(pages()[index])
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('draws legacy rotated anchored pictures with stored crops', () => {
    expect(pages()).toHaveLength(3)
    expect(legacyAnchoredPictureCropRotation.notices).toEqual([])
    const page1Images = pages()[0].images
    expect(page1Images).toHaveLength(2)
    expect(page1Images.map((image) => image.rotation)).toEqual([90, 45])
    expect(page1Images[0].crop!.left).toBeCloseTo(0.25, 2)
    expect(page1Images[0].crop!.right).toBeCloseTo(0.25, 2)
    expect(page1Images[0].crop!.top).toBe(0)
    expect(page1Images[0].crop!.bottom).toBe(0)
    expect(page1Images[1].crop!.left).toBeCloseTo(0.25, 2)
    expect(page1Images[1].crop!.right).toBeCloseTo(0.25, 2)
    expect(page1Images[1].crop!.top).toBeCloseTo(0.25, 2)
    expect(page1Images[1].crop!.bottom).toBeCloseTo(0.25, 2)
    expectNear(page1Images[0].xPt, 45)
    expectNear(page1Images[0].topPt, 45)
    expectNear(page1Images[0].widthPt, 108)
    expectNear(page1Images[0].heightPt, 108)
    expectNear(page1Images[1].xPt, 351.4)
    expectNear(page1Images[1].topPt, 74.3)
    expectNear(page1Images[1].widthPt, 229.25)
    expectNear(page1Images[1].heightPt, 229.25)
  })

  it('keeps legacy ordering and wrap layout with rotated anchored picture crops', () => {
    const page1Images = pages()[0].images
    expect(page1Images.map((image) => image.front)).toEqual([undefined, true])
    const page2Image = pages()[1].images[0]
    expect(page2Image.rotation).toBe(90)
    expect(page2Image.crop).toMatchObject({ right: 0, top: 0, bottom: 0 })
    expectNear(page2Image.xPt, 54.05)
    expectNear(page2Image.topPt, 81)
    expectNear(page2Image.widthPt, 72)
    expectNear(page2Image.heightPt, 108)
    const wrappedLine = linesOn(1)[0]
    expect(wrappedLine.text.startsWith('Word1 sample text')).toBe(true)
    expectNear(wrappedLine.xPt, 135.1)
    const page3Image = pages()[2].images[0]
    expect(page3Image.rotation).toBe(90)
    expectNear(page3Image.xPt, 45)
    expectNear(page3Image.topPt, 80.9)
    expectNear(page3Image.widthPt, 108)
    expectNear(page3Image.heightPt, 216.1)
    const topBottomLines = linesOn(2)
    for (const line of topBottomLines.slice(0, 4)) expectNear(line.xPt, 72)
    expectNear(topBottomLines[4].baselinePt, 253.7, 0.2)
  })

  it('keeps legacy page layout unchanged around cropped rotated anchored pictures', () => {
    expect(comparePages(pages(), legacyAnchoredPictureCropRotationRef)).toEqual([])
    expect(compareImages(pages(), legacyAnchoredPictureCropRotationRef)).toEqual([])
    expect(pages().map((page) => pageLines(page).map((line) => line.text))).toEqual(
      legacyAnchoredPictureCropRotationRef.pages.map((page) => page.lines.map((line) => line.text)),
    )
  })
})

describe('legacy Word tracked changes layout against the reference', () => {
  it('keeps legacy page layout unchanged around tracked insertions and deletions', () => {
    expect(legacyTrackedChanges.pages).toHaveLength(1)
    expect(legacyTrackedChanges.notices).toEqual([])
    expect(comparePages(legacyTrackedChanges.pages, legacyTrackedChangesRef)).toEqual([])
    expect(compareImages(legacyTrackedChanges.pages, legacyTrackedChangesRef)).toEqual([])
    const lines = pageLines(legacyTrackedChanges.pages[0])
    expect(lines.map((line) => line.text)).toEqual(
      legacyTrackedChangesRef.pages[0].lines.map((line) => line.text),
    )
    const revisedLine = lines[1]
    expect(revisedLine.fragments.map((fragment) => fragment.text)).toEqual([
      'Start ',
      'AliceInsert',
      ' mid ',
      'AliceDelete',
      ' then ',
      'BobInsert',
      ' end ',
      'BobDelete',
      '.',
    ])
    expect(revisedLine.fragments.find((fragment) => fragment.text === 'AliceInsert')).toMatchObject(
      {
        color: '#0646a2',
        underline: true,
        strike: false,
      },
    )
    expect(revisedLine.fragments.find((fragment) => fragment.text === 'AliceDelete')).toMatchObject(
      {
        color: '#0646a2',
        underline: false,
        strike: true,
      },
    )
    expect(revisedLine.fragments.find((fragment) => fragment.text === 'BobInsert')).toMatchObject({
      color: '#579d1c',
      underline: true,
      strike: false,
    })
    expect(revisedLine.fragments.find((fragment) => fragment.text === 'BobDelete')).toMatchObject({
      color: '#579d1c',
      underline: false,
      strike: true,
    })
  })
})

describe('legacy Word inline rotated picture layout against the reference', () => {
  const page = () => legacyInlinePictureRotation.pages[0]
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('draws legacy inline rotated pictures at stored rotation angles', () => {
    expect(legacyInlinePictureRotation.pages).toHaveLength(1)
    expect(legacyInlinePictureRotation.notices).toEqual([])
    const images = page().images
    expect(images).toHaveLength(4)
    expect(images.map((image) => image.rotation)).toEqual([90, 180, 45, 270])
    const boxes = [
      [139, 105.05, 54.05, 108.05],
      [144.6, 232.65, 108.05, 54.05],
      [139, 306.25, 114.6, 114.6],
      [90, 429.7, 54.05, 108.05],
    ]
    for (const [index, image] of images.entries()) {
      const [x, y, width, height] = boxes[index]!
      expectNear(image.xPt, x)
      expectNear(image.topPt, y)
      expectNear(image.widthPt, width)
      expectNear(image.heightPt, height)
    }
  })

  it('expands legacy line height around inline rotated pictures', () => {
    const lines = pageLines(page())
    expect(lines.map((line) => line.text)).toEqual(
      legacyInlinePictureRotationRef.pages[0].lines.map((line) => line.text),
    )
    expectNear(lines[0].baselinePt, 82.7)
    expectNear(lines[1].baselinePt, 105.05)
    expectNear(lines[2].baselinePt, 232.65)
    expectNear(lines[3].baselinePt, 306.25)
    expectNear(lines[4].baselinePt, 557.3)
    const images = page().images
    expectNear(images[0].topPt, lines[1].baselinePt)
    expectNear(images[1].topPt, lines[2].baselinePt)
    expectNear(images[2].topPt, lines[3].baselinePt)
    expectNear(images[3].topPt, 429.7)
    const afterNinety = lines[1].fragments.find((fragment) =>
      fragment.text.startsWith(' after 90'),
    )!
    expectNear(afterNinety.xPt, 193.05)
  })

  it('keeps legacy page layout unchanged around inline rotated pictures', () => {
    expect(comparePages(legacyInlinePictureRotation.pages, legacyInlinePictureRotationRef)).toEqual(
      [],
    )
    expect(
      compareImages(legacyInlinePictureRotation.pages, legacyInlinePictureRotationRef),
    ).toEqual([])
  })
})

describe('legacy Word cropped rotated inline picture layout against the reference', () => {
  const page = () => legacyInlinePictureCropRotation.pages[0]
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('draws legacy inline rotated pictures with stored crops', () => {
    expect(legacyInlinePictureCropRotation.pages).toHaveLength(1)
    expect(legacyInlinePictureCropRotation.notices).toEqual([])
    const images = page().images
    expect(images).toHaveLength(4)
    expect(images.map((image) => image.rotation)).toEqual([90, 45, 180, 270])
    expect(images[0].crop!.left).toBeCloseTo(0.25, 2)
    expect(images[0].crop!.right).toBeCloseTo(0.25, 2)
    expect(images[1].crop!.top).toBeCloseTo(0.25, 2)
    expect(images[1].crop!.bottom).toBeCloseTo(0.25, 2)
    expect(images[2].crop!.top).toBeCloseTo(0.25, 2)
    expect(images[2].crop!.bottom).toBeCloseTo(0.25, 2)
    expect(images[3].crop!.top).toBeCloseTo(0.25, 2)
    const boxes = [
      [111.9, 105.05, 108.25, 108.05],
      [81.55, 175.2, 229.55, 229.55],
      [144.6, 339.7, 108.05, 108.25],
      [90, 393.6, 54.05, 144.15],
    ]
    for (const [index, image] of images.entries()) {
      const [x, y, width, height] = boxes[index]!
      expectNear(image.xPt, x)
      expectNear(image.topPt, y)
      expectNear(image.widthPt, width)
      expectNear(image.heightPt, height)
    }
  })

  it('keeps legacy text flow and line height with cropped inline rotated pictures', () => {
    const lines = pageLines(page())
    expect(lines.map((line) => line.text)).toEqual(
      legacyInlinePictureCropRotationRef.pages[0].lines.map((line) => line.text),
    )
    expectNear(lines[0].baselinePt, 82.7)
    expectNear(lines[1].baselinePt, 105.05)
    expectNear(lines[2].baselinePt, 232.65)
    expectNear(lines[3].baselinePt, 366.8)
    expectNear(lines[4].baselinePt, 557.3)
    expectNear(
      lines[1].fragments.find((fragment) => fragment.text.startsWith(' after 90'))!.xPt,
      193.05,
    )
    expectNear(
      lines[2].fragments.find((fragment) => fragment.text.startsWith(' after 45'))!.xPt,
      253.6,
    )
    expectNear(
      lines[3].fragments.find((fragment) => fragment.text.startsWith(' after 180'))!.xPt,
      252.65,
    )
  })

  it('keeps legacy page layout unchanged around cropped rotated inline pictures', () => {
    expect(
      comparePages(legacyInlinePictureCropRotation.pages, legacyInlinePictureCropRotationRef),
    ).toEqual([])
    expect(
      compareImages(legacyInlinePictureCropRotation.pages, legacyInlinePictureCropRotationRef),
    ).toEqual([])
  })
})

describe('legacy Word rotated header and footer picture layout against the reference', () => {
  const pages = () => legacyHeaderFooterRotatedPictures.pages
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('draws legacy rotated inline header pictures and shifts body text below the header', () => {
    expect(pages()).toHaveLength(2)
    expect(legacyHeaderFooterRotatedPictures.notices).toEqual([])
    for (const [index, page] of pages().entries()) {
      expect(page.images).toHaveLength(2)
      const headerImage = page.images[0]
      expect(headerImage.rotation).toBe(90)
      expectNear(headerImage.xPt, 157.4)
      expectNear(headerImage.topPt, 39.05)
      expectNear(headerImage.widthPt, 36.05)
      expectNear(headerImage.heightPt, 72.05)
      const lines = pageLines(page)
      expectNear(lines[0].baselinePt, 39.05)
      expectNear(lines[1].baselinePt, 130.6)
      expectNear(lines[2].baselinePt, 737.9)
      expect(lines[1].text).toBe(
        index === 0
          ? 'First page with rotated header and footer pictures.'
          : 'Second page repeats rotated header and footer pictures.',
      )
    }
  })

  it('draws legacy rotated anchored footer pictures with stored crops on every page', () => {
    for (const [index, page] of pages().entries()) {
      const footerImage = page.images[1]
      expect(footerImage.rotation).toBe(90)
      expect(footerImage.crop!.left).toBeCloseTo(0.25, 2)
      expect(footerImage.crop!.right).toBe(0)
      expect(footerImage.crop!.top).toBe(0)
      expect(footerImage.crop!.bottom).toBe(0)
      expectNear(footerImage.xPt, 504.05)
      expectNear(footerImage.topPt, 706.5)
      expectNear(footerImage.widthPt, 36.05)
      expectNear(footerImage.heightPt, 54.05)
      expect(pageLines(page)[2].text).toBe(`Footer note - Page ${index + 1} of 2`)
    }
  })

  it('keeps legacy page layout unchanged around rotated header and footer pictures', () => {
    expect(comparePages(pages(), legacyHeaderFooterRotatedPicturesRef)).toEqual([])
    expect(compareImages(pages(), legacyHeaderFooterRotatedPicturesRef)).toEqual([])
    expect(pages().map((page) => pageLines(page).map((line) => line.text))).toEqual(
      legacyHeaderFooterRotatedPicturesRef.pages.map((page) => page.lines.map((line) => line.text)),
    )
  })
})

describe('legacy Word inline rotated cropped header and footer picture layout against the reference', () => {
  const pages = () => legacyHeaderFooterInlineRotatedCrops.pages
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('keeps legacy header and footer inline rotated crops at reference positions', () => {
    expect(pages()).toHaveLength(2)
    expect(legacyHeaderFooterInlineRotatedCrops.notices).toEqual([])
    expect(comparePages(pages(), legacyHeaderFooterInlineRotatedCropsRef)).toEqual([])
    expect(compareImages(pages(), legacyHeaderFooterInlineRotatedCropsRef)).toEqual([])
    for (const [index, page] of pages().entries()) {
      expect(page.images).toHaveLength(2)
      const [header, footer] = page.images
      expect(header).toMatchObject({ rotation: 90 })
      expect(header.crop).toMatchObject({ top: 0, bottom: 0 })
      expect(header.crop!.left).toBeCloseTo(0.25, 2)
      expect(header.crop!.right).toBeCloseTo(0.25, 2)
      expectNear(header.widthPt, 72.2)
      expectNear(header.heightPt, 72.05)
      expect(footer).toMatchObject({ rotation: 180 })
      expect(footer.crop).toMatchObject({ left: 0, right: 0 })
      expect(footer.crop!.top).toBeCloseTo(0.25, 2)
      expect(footer.crop!.bottom).toBeCloseTo(0.25, 2)
      expectNear(footer.widthPt, 72.05)
      expectNear(footer.heightPt, 72.25)
      expect(pageLines(page).map((line) => line.text)).toEqual([
        'Header before after header.',
        index === 0 ? 'First page body text.' : 'Second page body text.',
        'Footer before after footer.',
      ])
    }
  })
})

describe('legacy Word picture flips layout against the reference', () => {
  const page = () => legacyPictureFlips.pages[0]
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }
  const imageAt = (topPt: number, widthPt: number) =>
    page().images.find(
      (image) => Math.abs(image.topPt - topPt) <= 1 && Math.abs(image.widthPt - widthPt) <= 1,
    )!

  it('draws legacy inline pictures with stored horizontal and vertical flips', () => {
    expect(legacyPictureFlips.pages).toHaveLength(1)
    expect(legacyPictureFlips.notices).toEqual([])
    const horizontal = imageAt(105.7, 108)
    expect(horizontal).toMatchObject({ flipH: true })
    expect(horizontal.flipV).toBeUndefined()
    expectNear(horizontal.xPt, 120.9)
    expectNear(horizontal.topPt, 105.7)
    expectNear(horizontal.widthPt, 108)
    expectNear(horizontal.heightPt, 54)
    const vertical = imageAt(182.05, 72)
    expect(vertical).toMatchObject({ rotation: 180 })
    expect(vertical.flipV).toBeUndefined()
    expectNear(vertical.xPt, 108.65)
    expectNear(vertical.heightPt, 36)
    const both = imageAt(237.65, 72)
    expect(both).toMatchObject({ rotation: 180 })
    expectNear(both.xPt, 95.75)
    const plain = imageAt(282.55, 72)
    expect(plain.flipH).toBeUndefined()
    expect(plain.flipV).toBeUndefined()
    expect(plain.rotation).toBeUndefined()
    expectNear(plain.xPt, 96.3)
    const lines = pageLines(page()).map((line) => line.text)
    expect(lines).toContain('Horizontal after.')
    expect(lines).toContain('Vertical after.')
    expect(lines).toContain('Both after.')
    expect(lines).toContain('Plain after.')
  })

  it('draws legacy anchored and header or footer pictures with stored flips', () => {
    const anchored = imageAt(72, 144)
    expect(anchored).toMatchObject({ flipH: true })
    expect(anchored.flipV).toBeUndefined()
    expectNear(anchored.xPt, 72)
    expectNear(anchored.heightPt, 72)
    const header = imageAt(46.1, 56.7)
    expect(header).toMatchObject({ rotation: 180 })
    expectNear(header.xPt, 107.15)
    const footer = page().images.find((image) => image.topPt > 700)!
    expect(footer).toMatchObject({ flipH: true })
    expect(footer.flipV).toBeUndefined()
    expectNear(footer.xPt, 104.1)
    expectNear(footer.topPt, 716.6)
  })

  it('draws legacy table-cell pictures with stored horizontal and vertical flips', () => {
    const cells = page()
      .images.filter((image) => Math.abs(image.topPt - 389.25) <= 1)
      .sort((a, b) => a.xPt - b.xPt)
    expect(cells).toHaveLength(4)
    expect(cells[0]).toMatchObject({ flipH: true })
    expect(cells[0].flipV).toBeUndefined()
    expectNear(cells[0].xPt, 77.45)
    expect(cells[1]).toMatchObject({ rotation: 180 })
    expectNear(cells[1].xPt, 152.45)
    expect(cells[2]).toMatchObject({ rotation: 180 })
    expectNear(cells[2].xPt, 227.45)
    expect(cells[3].flipH).toBeUndefined()
    expect(cells[3].flipV).toBeUndefined()
    expect(cells[3].rotation).toBeUndefined()
    expectNear(cells[3].xPt, 302.45)
    for (const cell of cells) {
      expectNear(cell.widthPt, 56.6)
      expectNear(cell.heightPt, 28.25)
    }
    const lines = pageLines(page())
    const cellLine = lines.find((line) => line.text === 'Cell H Cell V Cell B Cell P')!
    expectNear(cellLine.xPt, 77.45)
    expectNear(cellLine.baselinePt, 385.6)
    expect(
      lines.find((line) => line.text === 'After table cell pictures.')!.baselinePt,
    ).toBeCloseTo(437.3, 1)
  })

  it('keeps legacy page layout unchanged around flipped pictures', () => {
    expect(comparePages(legacyPictureFlips.pages, legacyPictureFlipsRef)).toEqual([])
    const actual = [...page().images].sort(
      (a, b) => Math.round(a.topPt) - Math.round(b.topPt) || a.xPt - b.xPt,
    )
    const expected = [...legacyPictureFlipsRef.pages[0].images!].sort(
      (a, b) => Math.round(a.yPt) - Math.round(b.yPt) || a.xPt - b.xPt,
    )
    expect(actual).toHaveLength(expected.length)
    for (const [index, image] of actual.entries()) {
      expectNear(image.xPt, expected[index].xPt)
      expectNear(image.topPt, expected[index].yPt)
      expectNear(image.widthPt, expected[index].widthPt)
      expectNear(image.heightPt, expected[index].heightPt)
    }
    expect(pageLines(page()).map((line) => line.text)).toEqual(
      legacyPictureFlipsRef.pages[0].lines.map((line) => line.text),
    )
    const plain = imageAt(282.55, 72)
    expect(plain.flipH).toBeUndefined()
    expect(plain.flipV).toBeUndefined()
    expect(plain.rotation).toBeUndefined()
  })

  it('draws supported legacy picture flips without a skipped-content notice', () => {
    expect(legacyPictureFlips.pages).toHaveLength(1)
    expect(legacyPictureFlips.notices).toEqual([])
  })
})

describe('docx more image formats layout against the reference', () => {
  const page = () => moreImageFormats.pages[0]
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('draws GIF, BMP and WebP story pictures without a skipped notice', () => {
    expect(moreImageFormats.pages).toHaveLength(1)
    expect(moreImageFormats.notices).toEqual([])
    expect(moreImageFormats.assets.map((asset) => asset.mediaType)).toEqual([
      'image/gif',
      'image/bmp',
      'image/webp',
      'image/gif',
      'image/bmp',
      'image/webp',
    ])
    expect(page().images).toHaveLength(9)
    expect(page().images.map((image) => image.alt)).toEqual([
      'Body GIF',
      'Body BMP',
      'Body WebP',
      'Anchored GIF',
      'Anchored BMP',
      'Anchored WebP',
      'Header GIF',
      'Header BMP',
      'Header WebP',
    ])
    const headerLine = pageLines(page()).find((line) => line.text === 'Header formats')
    expect(headerLine).toBeDefined()
    expectNear(headerLine!.xPt, 72.1)
    expectNear(headerLine!.baselinePt, 49.55)
  })

  it('keeps .docx layout unchanged around GIF, BMP and WebP pictures', () => {
    expect(comparePages(moreImageFormats.pages, moreImageFormatsRef)).toEqual([])
    expect(compareImages(moreImageFormats.pages, moreImageFormatsRef)).toEqual([])
    expect(pageLines(page()).map((line) => line.text)).toEqual(
      moreImageFormatsRef.pages[0].lines.map((line) => line.text),
    )
  })
})

describe('docx block smartTag wrappers layout', () => {
  const smart = (content: string) =>
    `<w:smartTag w:uri="urn:opendoc:test" w:element="block">` +
    '<w:smartTagPr><w:attr w:name="kind" w:val="block"/></w:smartTagPr>' +
    `${content}</w:smartTag>`
  const table = (wrapped: boolean) => {
    const row = `<w:tr>${tableCell(textParagraph('Table wrapped.'))}${tableCell(textParagraph('Table plain.'))}</w:tr>`
    return tableXml([wrapped ? smart(row) : row], {
      grid: [3000, 3000],
      tblPr: '<w:tblW w:w="6000" w:type="dxa"/><w:tblLayout w:type="fixed"/>',
    })
  }
  const body = (wrapped: boolean) =>
    textParagraph('Before wrappers.') +
    (wrapped ? smart(textParagraph('Body wrapped.')) : textParagraph('Body wrapped.')) +
    table(wrapped) +
    textParagraph('After wrappers.')
  const header = (wrapped: boolean) =>
    headerFooterXml(
      'header',
      wrapped ? smart(textParagraph('Head wrapped.')) : textParagraph('Head wrapped.'),
    )

  it('keeps .docx layout unchanged around block smartTag wrappers', async () => {
    const wrapped = await layoutDocument(
      buildDocx({ body: body(true), headerXml: header(true) }),
      fonts,
    )
    const plain = await layoutDocument(
      buildDocx({ body: body(false), headerXml: header(false) }),
      fonts,
    )
    expect(wrapped.notices).toEqual([])
    expect(plain.notices).toEqual([])
    expect(wrapped.pages).toEqual(plain.pages)
  })

  it('handles supported .docx block smartTag wrappers without a skipped-content notice', async () => {
    const result = await layoutDocument(
      buildDocx({ body: body(true), headerXml: header(true) }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const text = result.pages[0].fragments.map((fragment) => fragment.text).join(' ')
    expect(text).toContain('Body wrapped.')
    expect(text).toContain('Table wrapped.')
    expect(text).toContain('Head wrapped.')
  })
})

describe('docx bullet marker fallbacks', () => {
  it('draws a standard bullet marker for an empty stored marker', async () => {
    const numberingXml = listNumberingXml({
      abstracts: [
        {
          id: 0,
          levels: [{ format: 'bullet', text: '', left: 720, hanging: 360 }],
        },
      ],
      nums: [{ id: 1, abstractId: 0 }],
    })
    const result = await layoutDocument(
      buildDocx({ body: listParagraph('Empty marker item', { numId: 1 }), numberingXml }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments.map((fragment) => fragment.text)
    expect(fragments).toContain('•')
    expect(fragments).toContain('Empty marker item')
  })

  it('draws a standard bullet marker for picture bullets', async () => {
    const numberingXml = listNumberingXml({
      abstracts: [
        {
          id: 0,
          levels: [{ format: 'bullet', text: '', pictureBullet: true, left: 720, hanging: 360 }],
        },
      ],
      nums: [{ id: 1, abstractId: 0 }],
    })
    const result = await layoutDocument(
      buildDocx({ body: listParagraph('Picture bullet item', { numId: 1 }), numberingXml }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments.map((fragment) => fragment.text)
    expect(fragments).toContain('•')
    expect(fragments).toContain('Picture bullet item')
  })

  it('draws readable custom bullet markers as stored', async () => {
    const numberingXml = listNumberingXml({
      abstracts: [
        {
          id: 0,
          levels: [{ format: 'bullet', text: '?', left: 720, hanging: 360 }],
        },
      ],
      nums: [{ id: 1, abstractId: 0 }],
    })
    const result = await layoutDocument(
      buildDocx({ body: listParagraph('Custom bullet item', { numId: 1 }), numberingXml }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments.map((fragment) => fragment.text)
    expect(fragments).toContain('?')
    expect(fragments).toContain('Custom bullet item')
    expect(fragments).not.toContain('\u2022')
  })

  it('draws a standard bullet marker for Symbol and Wingdings bullets', async () => {
    const numberingXml = listNumberingXml({
      abstracts: [
        {
          id: 0,
          levels: [
            {
              format: 'bullet',
              text: '\uF0B7',
              rPr: '<w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/>',
              left: 720,
              hanging: 360,
            },
          ],
        },
        {
          id: 1,
          levels: [
            {
              format: 'bullet',
              text: '\uF0A7',
              rPr: '<w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings"/>',
              left: 720,
              hanging: 360,
            },
          ],
        },
      ],
      nums: [
        { id: 1, abstractId: 0 },
        { id: 2, abstractId: 1 },
      ],
    })
    const result = await layoutDocument(
      buildDocx({
        body:
          listParagraph('Symbol bullet item', { numId: 1 }) +
          listParagraph('Wingdings bullet item', { numId: 2 }),
        numberingXml,
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments.map((fragment) => fragment.text)
    expect(fragments.filter((text) => text === '•')).toHaveLength(2)
    expect(fragments).toContain('Symbol bullet item')
    expect(fragments).toContain('Wingdings bullet item')
  })
})

describe('docx fitText run scaling', () => {
  it('scales .docx fitText runs to their stored width', async () => {
    const result = await layoutDocument(
      buildDocx({ body: textParagraph('Fit me', '', '<w:fitText w:val="1440"/>') }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const fragment = result.pages[0].fragments.find((candidate) => candidate.text === 'Fit me')!
    expect(fragment).toBeDefined()
    expect(fragment.widthPt).toBeCloseTo(72, 1)
    expect(fragment.fontSizePt).toBeGreaterThan(11)
  })

  it('adjusts .docx line height around scaled fitText runs', async () => {
    const plain = await layoutDocument(buildDocx({ body: textParagraph('Fit me') }), fonts)
    const fit = await layoutDocument(
      buildDocx({ body: textParagraph('Fit me', '', '<w:fitText w:val="1440"/>') }),
      fonts,
    )
    const plainLine = pageLines(plain.pages[0]).find((line) => line.text === 'Fit me')!
    const fitLine = pageLines(fit.pages[0]).find((line) => line.text === 'Fit me')!
    expect(fitLine.fragments[0].lineHeightPt).toBeGreaterThan(plainLine.fragments[0].lineHeightPt)
  })

  it('draws supported .docx fitText runs in table cells and stories without a skipped-content notice', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: tableXml(
          [tableRow([tableCell(`<w:p>${textRun('Cell fit', '<w:fitText w:val="1440"/>')}</w:p>`)])],
          { grid: [6000] },
        ),
        headerXml: headerFooterXml(
          'header',
          `<w:p>${textRun('Head fit', '<w:fitText w:val="720"/>')}</w:p>`,
        ),
        footerXml: headerFooterXml(
          'footer',
          `<w:p>${textRun('Foot fit', '<w:fitText w:val="1080"/>')}</w:p>`,
        ),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments.find((fragment) => fragment.text === 'Cell fit')?.widthPt).toBeCloseTo(72, 1)
    expect(fragments.find((fragment) => fragment.text === 'Head fit')?.widthPt).toBeCloseTo(36, 1)
    expect(fragments.find((fragment) => fragment.text === 'Foot fit')?.widthPt).toBeCloseTo(54, 1)
  })
})

describe('docx tight and through wrap contour fallback', () => {
  const imageLeft = 207.65
  const imageRight = 387.65
  const triangle = [
    { x: 10800, y: 0 },
    { x: 21600, y: 21600 },
    { x: 0, y: 21600 },
    { x: 10800, y: 0 },
  ]
  const words = Array.from({ length: 45 }, (_, index) => `Contour${index + 1}`).join(' ')
  const picture = (
    wrap: 'tight' | 'through',
    options: Parameters<typeof anchoredPictureXml>[1] = {},
  ) =>
    anchoredPictureXml('rId5', {
      cx: 2286000,
      cy: 2286000,
      wrap,
      hRelative: 'margin',
      hAlign: 'center',
      vRelative: 'page',
      vOffset: 914400,
      wrapPolygon: triangle,
      ...options,
    })
  const firstLine = (result: LayoutResult) => pageLines(result.pages[0])[0]
  const rightEdge = (fragments: Array<{ xPt: number; widthPt: number }>) =>
    Math.max(...fragments.map((fragment) => fragment.xPt + fragment.widthPt))

  it('narrows .docx tight and through wrap spans using non-rectangular wrap contours', async () => {
    for (const wrap of ['tight', 'through'] as const) {
      const result = await layoutDocument(
        buildDocx({
          body: `<w:p>${picture(wrap)}${textRun(words)}</w:p>`,
          images: [{ id: 'rId5', bytes: pngStub() }],
        }),
        fonts,
      )
      expect(result.notices).toEqual([])
      const line = firstLine(result)
      expect(line.fragments).toHaveLength(2)
      expect(rightEdge([line.fragments[0]])).toBeGreaterThan(imageLeft + 20)
      expect(line.fragments[1].xPt).toBeLessThan(imageRight - 20)
    }
  })

  it('keeps .docx tight and through wrap text clear of the contour and picture', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: `<w:p>${picture('tight')}${textRun(words)}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    const line = firstLine(result)
    const left = line.fragments[0]
    const right = line.fragments[1]
    expect(left.xPt + left.widthPt).toBeLessThanOrEqual(292)
    expect(right.xPt).toBeGreaterThanOrEqual(303)
    expect(left.xPt + left.widthPt).toBeGreaterThan(imageLeft)
    expect(right.xPt).toBeLessThan(imageRight)
  })

  it('applies stored wrap distances and wrap side selection to .docx contour spans', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: `<w:p>${picture('tight', { squareWrapText: 'left', distL: 127000 })}${textRun(words)}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const line = firstLine(result)
    expect(line.fragments).toHaveLength(1)
    expect(rightEdge(line.fragments)).toBeLessThanOrEqual(292 - 10)
    expect(rightEdge(line.fragments)).toBeGreaterThan(imageLeft)
  })

  it('falls back to rectangular .docx tight and through wrap when contour points are malformed', async () => {
    for (const wrap of ['tight', 'through'] as const) {
      const result = await layoutDocument(
        buildDocx({
          body: `<w:p>${picture(wrap, {
            wrapPolygon: [
              { x: 0, y: 0 },
              { x: 30000, y: 0 },
              { x: 0, y: 21600 },
              { x: 0, y: 0 },
            ],
          })}${textRun(words)}</w:p>`,
          images: [{ id: 'rId5', bytes: pngStub() }],
        }),
        fonts,
      )
      expect(result.notices).toEqual([])
      const line = firstLine(result)
      expect(line.fragments).toHaveLength(2)
      expect(rightEdge([line.fragments[0]])).toBeLessThanOrEqual(imageLeft)
      expect(line.fragments[1].xPt).toBeGreaterThanOrEqual(imageRight)
    }
  })

  it('draws supported .docx tight and through contour pictures without a skipped-content notice', async () => {
    for (const wrap of ['tight', 'through'] as const) {
      const result = await layoutDocument(
        buildDocx({
          body: `<w:p>${picture(wrap)}${textRun(words)}</w:p>`,
          images: [{ id: 'rId5', bytes: pngStub() }],
        }),
        fonts,
      )
      expect(result.notices).toEqual([])
      expect(result.pages[0].images).toHaveLength(1)
    }
  })
})

describe('docx header and footer drawing fallback', () => {
  it('draws text from .docx header and footer text boxes in story order', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: textParagraph('Body'),
        headerXml: headerFooterXml(
          'header',
          `<w:p>${drawingTextBoxXml('Header box', { bold: true })}${textRun(' after')}</w:p>`,
        ),
        footerXml: headerFooterXml('footer', `<w:p>${vmlTextBoxXml('Footer VML')}</w:p>`),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const lines = pageLines(result.pages[0])
    const header = lines.find((line) => line.text === 'Header box after')!
    expect(header).toBeDefined()
    expect(header.fragments.find((fragment) => fragment.text === 'Header box')?.bold).toBe(true)
    expect(lines.some((line) => line.text === 'Footer VML')).toBe(true)
  })

  it('ignores decorative .docx header and footer drawings without text', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: textParagraph('Body'),
        headerXml: headerFooterXml(
          'header',
          `<w:p>${drawingTextBoxXml()}${textRun('Header only')}</w:p>`,
        ),
        footerXml: headerFooterXml(
          'footer',
          `<w:p>${vmlTextBoxXml()}${textRun('Footer only')}</w:p>`,
        ),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const lines = pageLines(result.pages[0]).map((line) => line.text)
    expect(lines).toContain('Header only')
    expect(lines).toContain('Footer only')
    expect(lines).toContain('Body')
  })

  it('draws supported .docx header and footer drawings without a skipped-content notice', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: textParagraph('Body'),
        headerXml: headerFooterXml('header', `<w:p>${drawingTextBoxXml('Header')}</w:p>`),
        footerXml: headerFooterXml('footer', `<w:p>${vmlTextBoxXml('Footer')}</w:p>`),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const lines = pageLines(result.pages[0]).map((line) => line.text)
    expect(lines).toContain('Header')
    expect(lines).toContain('Footer')
  })
})

describe('docx static SVG pictures', () => {
  const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
  const svgBytes = (body: string) =>
    new TextEncoder().encode(
      `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 10 10">${body}</svg>`,
    )
  const safeSvg = () =>
    svgBytes(
      '<defs><rect id="box" width="10" height="10" fill="#336699"/></defs><use href="#box"/>',
    )
  const imageRels = () =>
    new TextEncoder().encode(
      XML +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/rId5.svg"/>' +
        '</Relationships>',
    )

  it('draws .docx static SVG pictures at their stored extents', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: `<w:p>${inlinePictureXml('rId5', { cx: 914400, cy: 457200 })}</w:p>`,
        images: [{ id: 'rId5', bytes: safeSvg(), extension: 'svg' }],
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.assets.map((asset) => asset.mediaType)).toEqual(['image/svg+xml'])
    expect(result.pages[0].images[0]).toMatchObject({ widthPt: 72, heightPt: 36 })
  })

  it('draws .docx static SVG pictures in inline, anchored, table-cell and header or footer positions', async () => {
    const result = await layoutDocument(
      buildDocx({
        body:
          `<w:p>${textRun('Inline ')}${inlinePictureXml('rId5', { id: 1 })}</w:p>` +
          `<w:p>${anchoredPictureXml('rId5', { id: 2, hOffset: 914400, vOffset: 914400 })}${textRun('Anchored')}</w:p>` +
          tableXml([tableRow([tableCell(`<w:p>${inlinePictureXml('rId5', { id: 3 })}</w:p>`)])], {
            grid: [3000],
          }),
        headerXml: headerFooterXml('header', `<w:p>${inlinePictureXml('rId5', { id: 4 })}</w:p>`),
        footerXml: headerFooterXml('footer', `<w:p>${inlinePictureXml('rId5', { id: 5 })}</w:p>`),
        images: [{ id: 'rId5', bytes: safeSvg(), extension: 'svg' }],
        extraEntries: [
          { name: 'word/_rels/header1.xml.rels', data: imageRels() },
          { name: 'word/_rels/footer1.xml.rels', data: imageRels() },
        ],
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.assets.length).toBeGreaterThanOrEqual(1)
    expect(result.assets.every((asset) => asset.mediaType === 'image/svg+xml')).toBe(true)
    expect(result.pages[0].images.length).toBeGreaterThanOrEqual(5)
  })

  it('preserves .docx static SVG picture crops, rotations and flips', async () => {
    const result = await layoutDocument(
      buildDocx({
        body:
          `<w:p>${inlinePictureXml('rId5', {
            id: 1,
            cx: 914400,
            cy: 457200,
            crop: { left: 10000, right: 0, top: 0, bottom: 0 },
          })}</w:p>` +
          `<w:p>${inlinePictureXml('rId5', {
            id: 2,
            cx: 914400,
            cy: 457200,
            rotation: 90,
            flipH: true,
            flipV: true,
          })}</w:p>`,
        images: [{ id: 'rId5', bytes: safeSvg(), extension: 'svg' }],
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.pages[0].images[0]).toMatchObject({
      crop: { left: 0.1, right: 0, top: 0, bottom: 0 },
    })
    expect(result.pages[0].images[1]).toMatchObject({
      rotation: 90,
      flipH: true,
      flipV: true,
    })
  })

  it('draws supported .docx static SVG pictures without a skipped-content notice', async () => {
    const result = await layoutDocument(
      buildDocx({
        body:
          `<w:p>${inlinePictureXml('rId5', { id: 1 })}</w:p>` +
          `<w:p>${anchoredPictureXml('rId5', { id: 2 })}${textRun('SVG body')}</w:p>`,
        images: [{ id: 'rId5', bytes: safeSvg(), extension: 'svg' }],
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.pages[0].images).toHaveLength(2)
  })

  it('reports unsafe or malformed .docx SVG pictures in a skipped-content notice', async () => {
    const unsafeSvgs = [
      '<svg xmlns="http://www.w3.org/2000/svg"><script>alert(1)</script></svg>',
      '<svg xmlns="http://www.w3.org/2000/svg"><rect onclick="alert(1)"/></svg>',
      '<svg xmlns="http://www.w3.org/2000/svg"><foreignObject><div>html</div></foreignObject></svg>',
      '<svg xmlns="http://www.w3.org/2000/svg"><image href="https://example.com/a.png"/></svg>',
      '<svg xmlns="http://www.w3.org/2000/svg"><image href="data:image/png;base64,AAAA"/></svg>',
      '<!DOCTYPE svg [<!ENTITY xxe SYSTEM "file:///etc/passwd">]><svg xmlns="http://www.w3.org/2000/svg"/>',
      '<svg xmlns="http://www.w3.org/2000/svg"><style>rect{fill:url(https://example.com/a)}</style><rect/></svg>',
      '<svg xmlns="http://www.w3.org/2000/svg"><rect',
    ]
    for (const svg of unsafeSvgs) {
      const result = await layoutDocument(
        buildDocx({
          body: `<w:p>${inlinePictureXml('rId5')}${textRun('Visible')}</w:p>`,
          images: [{ id: 'rId5', bytes: new TextEncoder().encode(svg), extension: 'svg' }],
        }),
        fonts,
      )
      expect(result.notices).toMatchObject([{ kind: 'drawing', count: 1 }])
      expect(result.assets).toEqual([])
      expect(pageLines(result.pages[0]).some((line) => line.text === 'Visible')).toBe(true)
    }
  })
})

describe('docx autofit table fit', () => {
  const table = (layout: 'autofit' | 'fixed') =>
    tableXml(
      [tableRow([tableCell(textParagraph('Left cell')), tableCell(textParagraph('Right cell'))])],
      {
        grid: [6000, 6000],
        tblPr: `<w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="${layout}"/>`,
      },
    )
  const cellFragments = (result: LayoutResult) => {
    const fragments = result.pages[0].fragments
    return {
      left: fragments.find((fragment) => fragment.text === 'Left cell')!,
      right: fragments.find((fragment) => fragment.text === 'Right cell')!,
    }
  }

  it('scales .docx autofit table columns to fit the text width', async () => {
    const result = await layoutDocument(buildDocx({ body: table('autofit') }), fonts)
    expect(result.notices).toEqual([])
    const { left, right } = cellFragments(result)
    expect(left.xPt).toBeCloseTo(77.4, 1)
    expect(right.xPt).toBeCloseTo(303.05, 1)
    expect(right.xPt + right.widthPt).toBeLessThanOrEqual(523.3)
  })

  it('keeps fixed-layout .docx table columns as stored', async () => {
    const result = await layoutDocument(buildDocx({ body: table('fixed') }), fonts)
    expect(result.notices).toEqual([])
    const { right } = cellFragments(result)
    expect(right.xPt).toBeCloseTo(377.4, 1)
  })

  it('draws supported .docx autofit tables without a skipped-content notice', async () => {
    const result = await layoutDocument(buildDocx({ body: table('autofit') }), fonts)
    expect(result.notices).toEqual([])
    const { left, right } = cellFragments(result)
    expect(left.text).toBe('Left cell')
    expect(right.text).toBe('Right cell')
  })
})

describe('docx multi-column section fallback', () => {
  it('draws .docx multi-column sections in single-column flow', async () => {
    const body =
      textParagraph(
        'Single column flow keeps this long paragraph on the full text width instead of splitting into narrow columns.',
      ) + textParagraph('Second paragraph follows in document order.')
    const plain = await layoutDocument(buildDocx({ body }), fonts)
    const columns = await layoutDocument(
      buildDocx({ body, sectExtra: '<w:cols w:num="2" w:space="720"/>' }),
      fonts,
    )
    expect(columns.notices).toEqual([])
    expect(columns.pages[0].fragments).toEqual(plain.pages[0].fragments)
  })

  it('draws .docx multi-column sections beside stored geometry and stories', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: textParagraph('Body in columns'),
        margins: { top: 1080, right: 1440, bottom: 1080, left: 1800 },
        headerXml: headerFooterXml('header', `<w:p>${textRun('Column header')}</w:p>`),
        footerXml: headerFooterXml(
          'footer',
          `<w:p>${textRun('Page ')}${simpleField('PAGE', '1')}</w:p>`,
        ),
        sectExtra: '<w:cols w:num="2" w:space="720"/>',
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const lines = pageLines(result.pages[0])
    expect(lines.some((line) => line.text === 'Column header')).toBe(true)
    expect(lines.some((line) => line.text === 'Page 1')).toBe(true)
    const bodyLine = lines.find((line) => line.text === 'Body in columns')!
    expect(bodyLine.xPt).toBeCloseTo(90, 1)
  })

  it('draws supported .docx multi-column sections without a skipped-content notice', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: textParagraph('Three column fallback'),
        sectExtra: '<w:cols w:num="3" w:space="720"/>',
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(pageLines(result.pages[0]).some((line) => line.text === 'Three column fallback')).toBe(
      true,
    )
  })
})

describe('docx split-line tabs, inline pictures and list markers', () => {
  const splitAnchor = (id = 1) =>
    anchoredPictureXml('rId5', {
      id,
      cx: 2286000,
      cy: 685800,
      wrap: 'square',
      hRelative: 'margin',
      hAlign: 'center',
      vRelative: 'page',
      vOffset: 914400,
    })
  const imageLeft = 207.65
  const imageRight = 387.65

  it('advances tabs inside split lines within available picture-free slots', async () => {
    const result = await layoutDocument(
      buildDocx({
        body:
          `<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="3000"/></w:tabs></w:pPr>` +
          `${splitAnchor()}${textRun('A')}<w:r><w:tab/></w:r>${textRun('B')}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const line = pageLines(result.pages[0]).find((candidate) =>
      candidate.fragments.some((fragment) => fragment.text === 'A'),
    )!
    const a = line.fragments.find((fragment) => fragment.text === 'A')!
    const b = line.fragments.find((fragment) => fragment.text === 'B')!
    expect(a.xPt).toBeCloseTo(72, 1)
    expect(b.xPt).toBeCloseTo(72 + (9 * 708.66) / 20, 1)
    expect(b.xPt).toBeGreaterThan(imageRight)
    expect(b.xPt + b.widthPt).toBeLessThanOrEqual(523.3)
  })

  it('moves split-line tabs to a new line when no free slot remains', async () => {
    const words = 'alpha beta gamma delta epsilon zeta eta theta iota'
    const result = await layoutDocument(
      buildDocx({
        body: `<w:p>${splitAnchor()}${textRun(words)}<w:r><w:tab/></w:r>${textRun('RIGHTMOST')}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const lines = pageLines(result.pages[0])
    const firstBaseline = lines.find((candidate) =>
      candidate.fragments.some((fragment) => fragment.text.startsWith('alpha')),
    )!.baselinePt
    const line = lines.find((candidate) =>
      candidate.fragments.some((fragment) => fragment.text === 'RIGHTMOST'),
    )!
    const rightmost = line.fragments.find((fragment) => fragment.text === 'RIGHTMOST')!
    expect(line.baselinePt).toBeGreaterThan(firstBaseline)
    expect(rightmost.xPt).toBeCloseTo(72 + 708.66 / 20, 1)
    expect(rightmost.xPt + rightmost.widthPt).toBeLessThanOrEqual(imageLeft)
  })

  it('draws inline pictures inside split lines within available picture-free slots', async () => {
    const result = await layoutDocument(
      buildDocx({
        body:
          `<w:p>${splitAnchor()}${textRun('alpha beta gamma delta')}` +
          `${inlinePictureXml('rId5', { id: 2 })}${textRun('After')}</w:p>`,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const inline = result.pages[0].images.find((image) => image.widthPt < 100)!
    expect(inline.xPt).toBeCloseTo(imageRight, 1)
    expect(inline.xPt + inline.widthPt).toBeLessThanOrEqual(523.3)
    const line = pageLines(result.pages[0]).find((candidate) =>
      candidate.fragments.some((fragment) => fragment.text === 'After'),
    )!
    const after = line.fragments.find((fragment) => fragment.text === 'After')!
    expect(after.xPt).toBeCloseTo(inline.xPt + inline.widthPt, 1)
    expect(line.fragments.some((fragment) => fragment.text.startsWith('alpha'))).toBe(true)
  })

  it('draws list markers before split paragraph text inside split lines', async () => {
    const numberingXml = listNumberingXml({
      abstracts: [
        {
          id: 0,
          levels: [
            {
              format: 'bullet',
              text: '\u2022',
              suff: 'tab',
              left: 720,
              hanging: 360,
            },
          ],
        },
      ],
      nums: [{ id: 1, abstractId: 0 }],
    })
    const words = 'alpha beta gamma delta epsilon zeta eta theta iota'
    const result = await layoutDocument(
      buildDocx({
        body:
          '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>' +
          `${splitAnchor()}${textRun(words)}</w:p>`,
        numberingXml,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const line = pageLines(result.pages[0]).find((candidate) =>
      candidate.fragments.some((fragment) => fragment.text === '\u2022'),
    )!
    const marker = line.fragments.find((fragment) => fragment.text === '\u2022')!
    expect(marker.xPt).toBeCloseTo(90, 1)
    const textFragments = line.fragments.filter((fragment) => fragment !== marker)
    expect(textFragments).toHaveLength(2)
    expect(textFragments[0].xPt).toBeCloseTo(108, 1)
    expect(textFragments[0].text.startsWith('alpha')).toBe(true)
    expect(textFragments[1].xPt).toBeCloseTo(imageRight, 1)
  })

  it('draws supported split-line tabs, inline pictures and list markers without a skipped-content notice', async () => {
    const numberingXml = listNumberingXml({
      abstracts: [
        {
          id: 0,
          levels: [{ format: 'bullet', text: '\u2022', suff: 'tab', left: 720, hanging: 360 }],
        },
      ],
      nums: [{ id: 1, abstractId: 0 }],
    })
    const result = await layoutDocument(
      buildDocx({
        body:
          `<w:p>${splitAnchor(1)}${textRun('alpha beta gamma delta')}${inlinePictureXml('rId5', { id: 2 })}${textRun('After')}</w:p>` +
          '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>' +
          `${splitAnchor(3)}${textRun('alpha beta gamma delta epsilon zeta eta theta iota')}</w:p>`,
        numberingXml,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.pages[0].images.length).toBeGreaterThanOrEqual(3)
  })
})

describe('docx symbol run layout', () => {
  const symbolRun = (font: string, char: string, rPr = '') =>
    `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:sym w:font="${font}" w:char="${char}"/></w:r>`

  it('draws .docx Symbol and Wingdings symbol runs with mapped or fallback glyphs', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: `<w:p>${textRun('Before ')}${symbolRun('Symbol', 'F061')}${symbolRun('Wingdings', 'F0FC')}${symbolRun('Symbol', 'F0FF', '<w:b/>')}${textRun(' after')}</w:p>`,
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.pages[0].fragments.map((fragment) => fragment.text).join('')).toBe(
      'Before \u03B1\u2713\u25A1 after',
    )
    const fallback = result.pages[0].fragments.find((fragment) => fragment.text === '\u25A1')
    expect(fallback?.bold).toBe(true)
  })

  it('draws .docx Symbol and Wingdings symbol runs in table cells and stories', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: tableXml(
          [tableRow([tableCell(`<w:p>${textRun('Cell ')}${symbolRun('Symbol', 'F061')}</w:p>`)])],
          { grid: [3000] },
        ),
        headerXml: headerFooterXml(
          'header',
          `<w:p>${textRun('Head ')}${symbolRun('Symbol', 'F062')}</w:p>`,
        ),
        footerXml: headerFooterXml(
          'footer',
          `<w:p>${textRun('Foot ')}${symbolRun('Wingdings', 'F0FC')}</w:p>`,
        ),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const lines = pageLines(result.pages[0]).map((line) => line.text)
    expect(lines).toContain('Cell \u03B1')
    expect(lines).toContain('Head \u03B2')
    expect(lines).toContain('Foot \u2713')
  })

  it('draws supported .docx symbol runs without a skipped-content notice', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: `<w:p>${symbolRun('Symbol', 'F0B7')}${symbolRun('Wingdings', 'F0A7')}${symbolRun('Symbol', 'F0FE')}</w:p>`,
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.pages[0].fragments.map((fragment) => fragment.text).join('')).toContain(
      '\u2022\u25AA\u25A1',
    )
  })
})

describe('docx numbering style links', () => {
  const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
  const styles = DEFAULT_STYLES.replace(
    '</w:styles>',
    '<w:style w:type="numbering" w:styleId="NumberingStyle">' +
      '<w:name w:val="Numbering Style"/><w:pPr><w:numPr><w:numId w:val="2"/></w:numPr></w:pPr>' +
      '</w:style></w:styles>',
  )
  const numberingXml = (overrideStart?: number) =>
    XML +
    '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>' +
    '<w:numFmt w:val="upperRoman"/><w:suff w:val="tab"/><w:lvlText w:val="%1."/>' +
    '<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>' +
    '</w:lvl></w:abstractNum>' +
    '<w:abstractNum w:abstractNumId="1"><w:numStyleLink w:val="NumberingStyle"/></w:abstractNum>' +
    '<w:num w:numId="1"><w:abstractNumId w:val="1"/>' +
    (overrideStart !== undefined
      ? `<w:lvlOverride w:ilvl="0"><w:startOverride w:val="${overrideStart}"/></w:lvlOverride>`
      : '') +
    '</w:num>' +
    '<w:num w:numId="2"><w:abstractNumId w:val="0"/></w:num>' +
    '</w:numbering>'

  it('draws .docx list paragraphs that reference a numbering style link', async () => {
    const result = await layoutDocument(
      buildDocx({
        styles,
        body: listParagraph('Styled item', { numId: 1 }),
        numberingXml: numberingXml(),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(pageLines(result.pages[0]).map((line) => line.text)).toEqual(['I. Styled item'])
  })

  it('keeps .docx numbering style list overrides and formatting', async () => {
    const result = await layoutDocument(
      buildDocx({
        styles,
        body: listParagraph('Override item', {
          numId: 1,
          pPr: '<w:ind w:left="1080" w:hanging="360"/>',
        }),
        numberingXml: numberingXml(4),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const text = result.pages[0].fragments.find(
      (fragment) => fragment.text.trim() === 'Override item',
    )!
    expect(text.xPt).toBeCloseTo(126, 0)
    expect(pageLines(result.pages[0]).map((line) => line.text)).toEqual(['IV. Override item'])
  })

  it('draws supported .docx numbering styles without a skipped-content notice', async () => {
    const result = await layoutDocument(
      buildDocx({
        styles,
        body: listParagraph('Notice style item', { numId: 1 }),
        numberingXml: numberingXml(),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(pageLines(result.pages[0]).map((line) => line.text)).toEqual(['I. Notice style item'])
  })
})

describe('docx picture-bullet image markers', () => {
  const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
  const pictureNumberingXml = (options: { bulletId?: string; relId?: string } = {}) =>
    XML +
    '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
    'xmlns:v="urn:schemas-microsoft-com:vml">' +
    `<w:numPicBullet w:numPicBulletId="${options.bulletId ?? '0'}"><w:pict>` +
    '<v:shape style="width:12pt;height:12pt">' +
    `<v:imagedata r:id="${options.relId ?? 'rId1'}"/></v:shape></w:pict></w:numPicBullet>` +
    '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>' +
    '<w:numFmt w:val="bullet"/><w:lvlPicBulletId w:val="0"/><w:suff w:val="tab"/>' +
    '<w:lvlText w:val=""/><w:lvlJc w:val="left"/>' +
    '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>' +
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'
  const numberingRels =
    XML +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/bullet.png"/>' +
    '</Relationships>'
  const bulletEntries = [
    { name: 'word/_rels/numbering.xml.rels', data: numberingRels },
    { name: 'word/media/bullet.png', data: pngStub() },
  ]

  it('draws .docx picture-bullet images at their stored extents', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: listParagraph('Picture bullet item', { numId: 1 }),
        numberingXml: pictureNumberingXml(),
        extraEntries: bulletEntries,
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.pages[0].images).toHaveLength(1)
    expect(result.pages[0].images[0]).toMatchObject({
      widthPt: 12,
      heightPt: 12,
      assetId: 'image-1',
    })
    expect(result.assets.map((asset) => asset.mediaType)).toEqual(['image/png'])
    const fragments = result.pages[0].fragments.map((fragment) => fragment.text)
    expect(fragments).toContain('Picture bullet item')
    expect(fragments).not.toContain('\u2022')
  })

  it('draws .docx picture-bullet images in table cells and stories', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: tableXml(
          [tableRow([tableCell(listParagraph('Cell picture bullet', { numId: 1 }))])],
          { grid: [5000] },
        ),
        headerXml: headerFooterXml('header', listParagraph('Header picture bullet', { numId: 1 })),
        footerXml: headerFooterXml('footer', listParagraph('Footer picture bullet', { numId: 1 })),
        numberingXml: pictureNumberingXml(),
        extraEntries: bulletEntries,
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.pages[0].images).toHaveLength(3)
    for (const image of result.pages[0].images) {
      expect(image.widthPt).toBe(12)
      expect(image.heightPt).toBe(12)
    }
    const fragments = result.pages[0].fragments.map((fragment) => fragment.text)
    expect(fragments).toContain('Cell picture bullet')
    expect(fragments).toContain('Header picture bullet')
    expect(fragments).toContain('Footer picture bullet')
  })

  it('falls back to a standard bullet when a .docx picture-bullet image is missing or unreadable', async () => {
    const missingDefinition = await layoutDocument(
      buildDocx({
        body: listParagraph('Missing picture bullet', { numId: 1 }),
        numberingXml: listNumberingXml({
          abstracts: [
            {
              id: 0,
              levels: [
                { format: 'bullet', text: '', pictureBullet: true, left: 720, hanging: 360 },
              ],
            },
          ],
          nums: [{ id: 1, abstractId: 0 }],
        }),
      }),
      fonts,
    )
    expect(missingDefinition.notices).toEqual([])
    expect(missingDefinition.pages[0].fragments.map((fragment) => fragment.text)).toContain(
      '\u2022',
    )
    expect(missingDefinition.pages[0].fragments.map((fragment) => fragment.text)).toContain(
      'Missing picture bullet',
    )

    const missingImage = await layoutDocument(
      buildDocx({
        body: listParagraph('Broken picture bullet', { numId: 1 }),
        numberingXml: pictureNumberingXml({ relId: 'rId9' }),
        extraEntries: bulletEntries,
      }),
      fonts,
    )
    expect(missingImage.notices).toEqual([])
    expect(missingImage.pages[0].images).toHaveLength(0)
    expect(missingImage.pages[0].fragments.map((fragment) => fragment.text)).toContain('\u2022')
    expect(missingImage.pages[0].fragments.map((fragment) => fragment.text)).toContain(
      'Broken picture bullet',
    )
  })

  it('keeps .docx list text alignment after picture-bullet images', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: listParagraph('Aligned picture bullet', { numId: 1 }),
        numberingXml: pictureNumberingXml(),
        extraEntries: bulletEntries,
      }),
      fonts,
    )
    const text = result.pages[0].fragments.find(
      (fragment) => fragment.text.trim() === 'Aligned picture bullet',
    )!
    expect(text.xPt).toBeCloseTo(108, 0)
    expect(result.pages[0].images[0].xPt).toBeLessThan(text.xPt)
  })

  it('draws supported .docx picture-bullet images without a skipped-content notice', async () => {
    const result = await layoutDocument(
      buildDocx({
        body: listParagraph('Supported picture bullet', { numId: 1 }),
        numberingXml: pictureNumberingXml(),
        extraEntries: bulletEntries,
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.pages[0].images).toHaveLength(1)
    expect(result.pages[0].fragments.map((fragment) => fragment.text)).toContain(
      'Supported picture bullet',
    )
  })
})

describe('legacy Word keep and contextual layout against the reference', () => {
  it('keeps legacy keep-with-next paragraphs with following content', async () => {
    const result = await layoutDocument(loadFixture('legacy-keep-with-next-and-lines.doc'), fonts)
    const reference = loadReference('legacy-keep-with-next-and-lines.doc')
    expect(result.notices).toEqual([])
    expect(result.pages).toHaveLength(4)
    expect(comparePages(result.pages, reference)).toEqual([])
    const secondPage = pageLines(result.pages[1])
    expect(secondPage[0].text).toBe('Keep next heading.')
    expect(secondPage[0].baselinePt).toBeCloseTo(82.7, 1)
    const thirdPage = pageLines(result.pages[2])
    expect(thirdPage[0].text).toBe('Chain one keeps next.')
    expect(thirdPage[0].baselinePt).toBeCloseTo(82.7, 1)
  })

  it('keeps legacy keep-lines paragraphs together', async () => {
    const result = await layoutDocument(loadFixture('legacy-keep-with-next-and-lines.doc'), fonts)
    const reference = loadReference('legacy-keep-with-next-and-lines.doc')
    expect(comparePages(result.pages, reference)).toEqual([])
    const fourthPage = pageLines(result.pages[3])
    expect(fourthPage[0].text.startsWith('Keep lines paragraph')).toBe(true)
    expect(fourthPage[0].baselinePt).toBeCloseTo(82.7, 1)
    expect(fourthPage[4].text.startsWith('word')).toBe(true)
    expect(fourthPage[5].text).toBe('After keep lines.')
  })

  it('suppresses legacy contextual spacing between matching style paragraphs', async () => {
    const result = await layoutDocument(loadFixture('legacy-contextual-spacing.doc'), fonts)
    const reference = loadReference('legacy-contextual-spacing.doc')
    expect(result.notices).toEqual([])
    expect(comparePages(result.pages, reference)).toEqual([])
    const lines = pageLines(result.pages[0])
    const line = (text: string) => lines.find((candidate) => candidate.text === text)!
    expect(
      line('Context before and after.').baselinePt - line('Context after only.').baselinePt,
    ).toBeCloseTo(14.35, 1)
    expect(line('Tight style two.').baselinePt - line('Tight style one.').baselinePt).toBeCloseTo(
      14.35,
      1,
    )
    expect(
      line('Normal after tight.').baselinePt - line('Tight style cleared.').baselinePt,
    ).toBeCloseTo(30.35, 1)
  })

  it('draws supported legacy keep and contextual flags without a skipped-content notice', async () => {
    const keep = await layoutDocument(loadFixture('legacy-keep-with-next-and-lines.doc'), fonts)
    const contextual = await layoutDocument(loadFixture('legacy-contextual-spacing.doc'), fonts)
    expect(keep.notices).toEqual([])
    expect(contextual.notices).toEqual([])
  })
})

describe('docx decorative border fallbacks layout against the reference', () => {
  const linesOf = (result: LayoutResult, color: string) =>
    result.pages[0].shapes.filter(
      (shape): shape is Extract<typeof shape, { kind: 'line' }> =>
        shape.kind === 'line' && shape.color === color,
    )
  const expectNear = (value: number, expected: number, tolerance = 0.5) => {
    expect(Math.abs(value - expected)).toBeLessThanOrEqual(tolerance)
  }

  it('draws .docx wavy art and dash paragraph borders, and draws .docx wavy and decorative paragraph borders', async () => {
    expect(decorativeBorders.pages).toHaveLength(1)
    expect(decorativeBorders.notices).toEqual([])
    const wavy = linesOf(decorativeBorders, '#ff0000').filter(
      (line) => line.x1Pt === line.x2Pt && line.x1Pt > 50 && line.x1Pt < 550,
    )
    expect(wavy).toHaveLength(2)
    expect(wavy.every((line) => line.dash === undefined && line.widthPt === 2)).toBe(true)
    const values = [
      ['wave', '112233'],
      ['art', '445566'],
      ['dotDash', '778899'],
      ['dotDotDash', 'aabbcc'],
      ['dashSmallGap', 'ddeeff'],
      ['dashDotStroked', '123456'],
    ] as const
    const body = values
      .map(
        ([value, color], index) =>
          `<w:p><w:pPr><w:pBdr>` +
          `<w:left w:val="${value}" w:sz="16" w:space="4" w:color="${color}"/>` +
          `</w:pBdr></w:pPr><w:r><w:t>Row ${index}</w:t></w:r></w:p>`,
      )
      .join('')
    const result = await layoutDocument(buildDocx({ body }), fonts)
    expect(result.notices).toEqual([])
    const lines = result.pages[0].shapes.filter(
      (shape): shape is Extract<typeof shape, { kind: 'line' }> => shape.kind === 'line',
    )
    for (const [value, color] of values) {
      const matching = lines.filter((line) => line.color === `#${color}`)
      expect(matching).toHaveLength(1)
      expect(matching[0].widthPt).toBe(2)
      if (value === 'wave' || value === 'art') expect(matching[0].dash).toBeUndefined()
      else expect(matching[0].dash).toBe('dashed')
    }
  })

  it('draws .docx double-line decorative paragraph borders', async () => {
    const doubleWave = linesOf(decorativeBorders, '#00b050')
    expect(doubleWave).toHaveLength(4)
    expect(doubleWave.every((line) => line.dash === undefined && line.widthPt === 2)).toBe(true)
    expect(doubleWave.map((line) => line.x1Pt).sort((a, b) => a - b)).toEqual([63, 67, 545, 549])
    const triple = linesOf(decorativeBorders, '#0000ff')
    expect(triple).toHaveLength(4)
    expect(triple.every((line) => line.dash === undefined && line.widthPt === 2)).toBe(true)
    const values = [
      ['thinThickSmallGap', '112233'],
      ['thickThinSmallGap', '223344'],
      ['thinThickThinSmallGap', '334455'],
      ['thinThickMixed', '445566'],
      ['thickThinMixed', '556677'],
      ['thinThickThinMixed', '667788'],
      ['inset', '778899'],
      ['outset', '8899aa'],
      ['threeDEngrave', '99aabb'],
    ] as const
    const body = values
      .map(
        ([value, color], index) =>
          `<w:p><w:pPr><w:pBdr>` +
          `<w:left w:val="${value}" w:sz="16" w:space="4" w:color="${color}"/>` +
          `</w:pBdr></w:pPr><w:r><w:t>Double ${index}</w:t></w:r></w:p>`,
      )
      .join('')
    const result = await layoutDocument(buildDocx({ body }), fonts)
    expect(result.notices).toEqual([])
    const lines = result.pages[0].shapes.filter(
      (shape): shape is Extract<typeof shape, { kind: 'line' }> => shape.kind === 'line',
    )
    for (const [, color] of values) {
      const matching = lines.filter((line) => line.color === `#${color}`)
      expect(matching).toHaveLength(2)
      expect(matching.every((line) => line.dash === undefined && line.widthPt === 2)).toBe(true)
    }
  })

  it('draws .docx threeDEmboss paragraph borders as three shaded lines', () => {
    const emboss = decorativeBorders.pages[0].shapes.filter(
      (shape): shape is Extract<typeof shape, { kind: 'line' }> =>
        shape.kind === 'line' &&
        shape.x1Pt === shape.x2Pt &&
        shape.y1Pt >= 161 &&
        shape.y2Pt <= 176,
    )
    expect(emboss).toHaveLength(6)
    expect(emboss.filter((line) => line.widthPt === 2)).toHaveLength(2)
    expect(emboss.filter((line) => line.widthPt === 1)).toHaveLength(4)
    expect(new Set(emboss.map((line) => line.color))).toEqual(
      new Set(['#552b00', '#ab5600', '#ff8306']),
    )
    expect(Math.min(...emboss.map((line) => line.x1Pt))).toBeCloseTo(64.5, 1)
    expect(Math.max(...emboss.map((line) => line.x1Pt))).toBeCloseTo(547.5, 1)
  })

  it('draws .docx wavy art double-wave and threeDEmboss table and page borders, and draws .docx wavy and decorative table and page borders', async () => {
    const table = linesOf(decorativeBorders, '#008000')
    expect(table).toHaveLength(8)
    expect(table.every((line) => line.dash === undefined && line.widthPt === 1)).toBe(true)
    expectNear(Math.min(...table.map((line) => Math.min(line.y1Pt, line.y2Pt))), 207.5)
    const page = linesOf(decorativeBorders, '#ff0000').filter(
      (line) => Math.min(line.x1Pt, line.x2Pt) < 50 || Math.min(line.y1Pt, line.y2Pt) < 50,
    )
    expect(page).toHaveLength(4)
    expect(page.every((line) => line.dash === undefined && line.widthPt === 1)).toBe(true)
    expectNear(Math.min(...page.map((line) => Math.min(line.x1Pt, line.x2Pt))), 24.5)
    expectNear(Math.max(...page.map((line) => Math.max(line.x1Pt, line.x2Pt))), 587.5)
    expectNear(Math.min(...page.map((line) => Math.min(line.y1Pt, line.y2Pt))), 24.5)
    expectNear(Math.max(...page.map((line) => Math.max(line.y1Pt, line.y2Pt))), 767.5)
    const body =
      '<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/>' +
      '<w:tblLayout w:type="fixed"/><w:tblBorders>' +
      '<w:top w:val="doubleWave" w:sz="8" w:space="0" w:color="112233"/>' +
      '<w:bottom w:val="art" w:sz="8" w:space="0" w:color="223344"/>' +
      '</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>' +
      '<w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>' +
      '<w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    const sectExtra =
      '<w:pgBorders w:offsetFrom="page">' +
      '<w:top w:val="threeDEmboss" w:sz="8" w:space="24" w:color="334455"/>' +
      '<w:bottom w:val="doubleWave" w:sz="8" w:space="24" w:color="778899"/>' +
      '<w:left w:val="art" w:sz="8" w:space="24" w:color="556677"/>' +
      '</w:pgBorders>'
    const result = await layoutDocument(buildDocx({ body, sectExtra }), fonts)
    expect(result.notices).toEqual([])
    const lines = result.pages[0].shapes.filter(
      (shape): shape is Extract<typeof shape, { kind: 'line' }> => shape.kind === 'line',
    )
    const expectSolid = (color: string, count: number, widthPt = 1) => {
      const matching = lines.filter((line) => line.color === color)
      expect(matching).toHaveLength(count)
      expect(matching.every((line) => line.dash === undefined && line.widthPt === widthPt)).toBe(
        true,
      )
      return matching
    }
    expectSolid('#112233', 2)
    expectSolid('#223344', 1)
    expectSolid('#556677', 1)
    expectSolid('#778899', 2)
    const emboss = lines.filter(
      (line) =>
        line.dash === undefined &&
        line.y1Pt === line.y2Pt &&
        line.y1Pt < 30 &&
        line.color !== '#ff0000',
    )
    expect(emboss).toHaveLength(3)
    expect(emboss.map((line) => line.widthPt).sort((a, b) => a - b)).toEqual([0.5, 0.5, 1])
    expect(new Set(emboss.map((line) => line.color)).size).toBe(3)
  })

  it('draws unlisted .docx decorative paragraph borders as one solid line', async () => {
    const body =
      '<w:p><w:pPr><w:pBdr>' +
      '<w:left w:val="thinThickLargeGap" w:sz="8" w:space="4" w:color="123456"/>' +
      '</w:pBdr></w:pPr><w:r><w:t>Unlisted border.</w:t></w:r></w:p>'
    const result = await layoutDocument(buildDocx({ body }), fonts)
    expect(result.notices).toEqual([])
    const lines = result.pages[0].shapes.filter(
      (shape): shape is Extract<typeof shape, { kind: 'line' }> =>
        shape.kind === 'line' && shape.color === '#123456',
    )
    expect(lines).toHaveLength(1)
    expect(lines[0]).toMatchObject({ widthPt: 1 })
    expect(lines[0].dash).toBeUndefined()
  })

  it('keeps ordinary .docx single dashed dotted and double paragraph borders unchanged', async () => {
    const body =
      '<w:p><w:pPr><w:pBdr>' +
      '<w:top w:val="dotted" w:sz="8" w:space="4" w:color="333333"/>' +
      '<w:left w:val="single" w:sz="8" w:space="4" w:color="111111"/>' +
      '<w:bottom w:val="double" w:sz="8" w:space="4" w:color="444444"/>' +
      '<w:right w:val="dashed" w:sz="8" w:space="4" w:color="222222"/>' +
      '</w:pBdr></w:pPr><w:r><w:t>Ordinary borders.</w:t></w:r></w:p>'
    const result = await layoutDocument(buildDocx({ body }), fonts)
    expect(result.notices).toEqual([])
    const lines = result.pages[0].shapes.filter(
      (shape): shape is Extract<typeof shape, { kind: 'line' }> => shape.kind === 'line',
    )
    const single = lines.filter((line) => line.color === '#111111')
    expect(single).toHaveLength(1)
    expect(single[0]).toMatchObject({ widthPt: 1 })
    expect(single[0].dash).toBeUndefined()
    const dashed = lines.filter((line) => line.color === '#222222')
    expect(dashed).toHaveLength(1)
    expect(dashed[0]).toMatchObject({ widthPt: 1, dash: 'dashed' })
    const dotted = lines.filter((line) => line.color === '#333333')
    expect(dotted).toHaveLength(1)
    expect(dotted[0]).toMatchObject({ widthPt: 1, dash: 'dotted' })
    const double = lines.filter((line) => line.color === '#444444')
    expect(double).toHaveLength(2)
    expect(double.every((line) => line.dash === undefined && line.widthPt === 1)).toBe(true)
  })

  it('keeps .docx layout unchanged around decorative borders', () => {
    expect(comparePages(decorativeBorders.pages, decorativeBordersRef)).toEqual([])
    const lines = pageLines(decorativeBorders.pages[0])
    expect(lines.map((line) => line.text)).toEqual(
      decorativeBordersRef.pages[0].lines.map((line) => line.text),
    )
    expectNear(lines[0].baselinePt, 82.7)
    expectNear(lines[5].baselinePt, 195.2)
    expectNear(lines[6].baselinePt, 218.7)
    expectNear(lines[7].baselinePt, 242.15)
  })

  it('draws supported .docx decorative borders without a skipped-content notice', () => {
    expect(decorativeBorders.pages).toHaveLength(1)
    expect(decorativeBorders.notices).toEqual([])
  })
})

describe('docx content control fallback layout', () => {
  const placeholderPr =
    '<w:showingPlcHdr/><w:placeholder><w:docPart w:val="DefaultPlaceholder_1"/></w:placeholder>'
  const bindingPr = `<w:dataBinding w:storeItemID="{11111111-1111-1111-1111-111111111111}" w:xpath="/ns0:root/ns0:item" w:prefixMappings="xmlns:ns0='urn:test'"/>`

  it('keeps .docx layout unchanged around resolved placeholders and data bindings', async () => {
    const body =
      textParagraph('Before.') +
      emptyContentControl(placeholderPr) +
      `<w:p>${textRun('Inline: ')}${emptyContentControl(placeholderPr)}${textRun(' after.')}</w:p>` +
      tableXml(
        [tableRow([tableCell(emptyContentControl(bindingPr), '<w:tcW w:w="5000" w:type="dxa"/>')])],
        { grid: [5000] },
      ) +
      textParagraph('After.')
    const baselineBody =
      textParagraph('Before.') +
      textParagraph('Glossary placeholder text.') +
      `<w:p>${textRun('Inline: ')}${textRun('Glossary placeholder text.')}${textRun(' after.')}</w:p>` +
      tableXml(
        [
          tableRow([
            tableCell(textParagraph('Bound body value.'), '<w:tcW w:w="5000" w:type="dxa"/>'),
          ]),
        ],
        { grid: [5000] },
      ) +
      textParagraph('After.')
    const result = await layoutDocument(
      buildDocx({
        body,
        headerXml: headerFooterXml('header', emptyContentControl(placeholderPr)),
        footerXml: headerFooterXml('footer', emptyContentControl(bindingPr)),
        extraEntries: contentControlFallbackEntries(),
      }),
      fonts,
    )
    const baseline = await layoutDocument(
      buildDocx({
        body: baselineBody,
        headerXml: headerFooterXml('header', textParagraph('Glossary placeholder text.')),
        footerXml: headerFooterXml('footer', textParagraph('Bound body value.')),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.pages).toHaveLength(baseline.pages.length)
    const position = (page: LayoutResult['pages'][number]) =>
      pageLines(page).map((line) => ({
        text: line.text,
        xPt: line.xPt,
        baselinePt: line.baselinePt,
      }))
    expect(position(result.pages[0])).toEqual(position(baseline.pages[0]))
  })
})

describe('docx cell, story and continuous-section keep flags', () => {
  const filler = (count: number) =>
    Array.from({ length: count }, (_, index) => textParagraph(`Filler ${index + 1}.`)).join('')

  it('keeps .docx table-cell keep-lines paragraphs together', async () => {
    const cell = tableCell(
      textParagraph(
        'Keep lines start ' + Array.from({ length: 24 }, () => 'word').join(' '),
        '<w:keepLines/>',
      ),
      '<w:tcW w:w="5000" w:type="dxa"/>',
    )
    const result = await layoutDocument(
      buildDocx({
        widthTwips: 12240,
        heightTwips: 15840,
        body: filler(27) + tableXml([tableRow([cell])], { grid: [5000] }) + textParagraph('After.'),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const page1 = pageLines(result.pages[0]).map((line) => line.text)
    expect(page1).toHaveLength(27)
    expect(page1.some((text) => text.startsWith('Keep lines start'))).toBe(false)
    const page2 = pageLines(result.pages[1]).map((line) => line.text)
    expect(page2[0].startsWith('Keep lines start')).toBe(true)
    expect(page2).toContain('After.')
  })

  it('keeps .docx table-cell keep-with-next paragraphs with the next paragraph in the cell', async () => {
    const cell = tableCell(
      textParagraph('Keep next first.', '<w:keepNext/>') + textParagraph('Keep next second.'),
      '<w:tcW w:w="5000" w:type="dxa"/>',
    )
    const result = await layoutDocument(
      buildDocx({
        widthTwips: 12240,
        heightTwips: 15840,
        body: filler(27) + tableXml([tableRow([cell])], { grid: [5000] }) + textParagraph('After.'),
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const page1 = pageLines(result.pages[0]).map((line) => line.text)
    expect(page1).toHaveLength(27)
    expect(page1).not.toContain('Keep next first.')
    const page2 = pageLines(result.pages[1]).map((line) => line.text)
    expect(page2.slice(0, 2)).toEqual(['Keep next first.', 'Keep next second.'])
    expect(page2).toContain('After.')
  })

  it('draws .docx header and footer keep flags at reference positions without a skipped-content notice', async () => {
    const header = headerFooterXml(
      'header',
      textParagraph('Header one.', '<w:keepNext/>') +
        textParagraph('Header two.', '<w:keepLines/>'),
    )
    const footer = headerFooterXml(
      'footer',
      textParagraph('Footer one.', '<w:keepNext/>') +
        textParagraph('Footer two.', '<w:keepLines/>'),
    )
    const baselineHeader = headerFooterXml(
      'header',
      textParagraph('Header one.') + textParagraph('Header two.'),
    )
    const baselineFooter = headerFooterXml(
      'footer',
      textParagraph('Footer one.') + textParagraph('Footer two.'),
    )
    const result = await layoutDocument(
      buildDocx({
        widthTwips: 12240,
        heightTwips: 15840,
        body: textParagraph('Body.'),
        headerXml: header,
        footerXml: footer,
      }),
      fonts,
    )
    const baseline = await layoutDocument(
      buildDocx({
        widthTwips: 12240,
        heightTwips: 15840,
        body: textParagraph('Body.'),
        headerXml: baselineHeader,
        footerXml: baselineFooter,
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const position = (page: LayoutResult['pages'][number]) =>
      pageLines(page).map((line) => ({
        text: line.text,
        xPt: line.xPt,
        baselinePt: line.baselinePt,
      }))
    expect(position(result.pages[0])).toEqual(position(baseline.pages[0]))
  })

  it('keeps .docx keep-with-next paragraphs with the next continuous section', async () => {
    const result = await layoutDocument(
      buildDocx({
        sections: [
          {
            blocks: filler(27),
            widthTwips: 12240,
            heightTwips: 15840,
            sectionBreakPPr: '<w:keepNext/>',
            sectionBreakText: 'Keep across.',
          },
          {
            widthTwips: 12240,
            heightTwips: 15840,
            breakType: 'continuous',
            blocks: textParagraph('Next section first.') + textParagraph('After continuous.'),
          },
        ],
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.pages).toHaveLength(2)
    const page1 = pageLines(result.pages[0]).map((line) => line.text)
    expect(page1).toHaveLength(27)
    expect(page1).not.toContain('Keep across.')
    const page2 = pageLines(result.pages[1]).map((line) => line.text)
    expect(page2.slice(0, 3)).toEqual(['Keep across.', 'Next section first.', 'After continuous.'])
  })

  it('keeps .docx layout unchanged around continuous-section keep-with-next', async () => {
    const result = await layoutDocument(
      buildDocx({
        sections: [
          {
            blocks: filler(27),
            widthTwips: 12240,
            heightTwips: 15840,
            sectionBreakPPr: '<w:keepNext/>',
            sectionBreakText: 'Keep across.',
          },
          {
            widthTwips: 12240,
            heightTwips: 15840,
            breakType: 'continuous',
            blocks: textParagraph('Next section first.') + textParagraph('After continuous.'),
          },
        ],
      }),
      fonts,
    )
    const page1 = pageLines(result.pages[0])
    expect(page1.map((line) => line.text)).toEqual(
      Array.from({ length: 27 }, (_, index) => `Filler ${index + 1}.`),
    )
    expect(page1[0].baselinePt).toBeCloseTo(82.7, 1)
    expect(page1[26].baselinePt).toBeCloseTo(667.7, 1)
    const page2 = pageLines(result.pages[1])
    expect(page2.slice(0, 3).map((line) => line.baselinePt)).toEqual([
      expect.closeTo(82.7, 1),
      expect.closeTo(105.2, 1),
      expect.closeTo(127.7, 1),
    ])
  })
})

describe('docx arbitrary stored-result field layout', () => {
  it('keeps .docx story page fields dynamic beside arbitrary stored-result fields', async () => {
    const footer = headerFooterXml(
      'footer',
      `<w:p>${textRun('Footer: ')}${simpleField('PRIVATE', 'Private result')}${textRun(' / Page ')}${simpleField('PAGE', '1')}${textRun(' of ')}${simpleField('NUMPAGES', '1')}</w:p>`,
    )
    const result = await layoutDocument(
      buildDocx({
        widthTwips: 12240,
        heightTwips: 15840,
        body: textParagraph('Page one.') + textParagraph('Page two.', '<w:pageBreakBefore/>'),
        footerXml: footer,
      }),
      fonts,
    )
    expect(result.notices).toEqual([])
    expect(result.pages).toHaveLength(2)
    expect(
      result.pages.map((page) => {
        const lines = pageLines(page)
        return lines[lines.length - 1].text
      }),
    ).toEqual(['Footer: Private result / Page 1 of 2', 'Footer: Private result / Page 2 of 2'])
  })

  it('keeps .docx layout unchanged around arbitrary stored-result fields', async () => {
    const body =
      textParagraph('Before.') +
      `<w:p>${simpleField('PRIVATE', 'Private result')}</w:p>` +
      `<w:p>${complexField('UNKNOWN', 'Complex result')}</w:p>` +
      textParagraph('After.')
    const baselineBody =
      textParagraph('Before.') +
      textParagraph('Private result') +
      textParagraph('Complex result') +
      textParagraph('After.')
    const result = await layoutDocument(
      buildDocx({ widthTwips: 12240, heightTwips: 15840, body }),
      fonts,
    )
    const baseline = await layoutDocument(
      buildDocx({ widthTwips: 12240, heightTwips: 15840, body: baselineBody }),
      fonts,
    )
    expect(result.notices).toEqual([])
    const position = (page: LayoutResult['pages'][number]) =>
      pageLines(page).map((line) => ({
        text: line.text,
        xPt: line.xPt,
        baselinePt: line.baselinePt,
      }))
    expect(position(result.pages[0])).toEqual(position(baseline.pages[0]))
  })
})

describe('legacy Word bar tab stop layout', () => {
  const patchedBar = () => {
    const bytes = loadFixture('legacy-custom-tabs.doc').slice()
    const plainTab = new Uint8Array([0x00, 0x01, 0x40, 0x0b, 0x00])
    let at = -1
    outer: for (let index = 0; index + plainTab.length <= bytes.length; index += 1) {
      for (let offset = 0; offset < plainTab.length; offset += 1) {
        if (bytes[index + offset] !== plainTab[offset]) continue outer
      }
      at = index
      break
    }
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at + 4] = 0x04
    return bytes
  }

  it('draws legacy bar tab stops at stored positions', async () => {
    const result = await layoutDocument(patchedBar(), fonts)
    expect(result.notices).toEqual([])
    const left = pageLines(result.pages[0])[1]
    expect(left.fragments).toHaveLength(2)
    expect(left.fragments[0]).toMatchObject({ text: 'Left tab:', xPt: 90 })
    expect(left.fragments[1].text).toBe('value starts at the left tab stop.')
    expect(left.fragments[1].xPt).toBeCloseTo(234, 2)
  })

  it('keeps legacy text layout unchanged around bar tab stops', async () => {
    const result = await layoutDocument(patchedBar(), fonts)
    expect(result.pages).toHaveLength(1)
    const lines = pageLines(result.pages[0])
    expect(lines.map((line) => line.text)).toEqual([
      'Before custom tabs.',
      'Left tab: value starts at the left tab stop.',
      'Centred: centred label',
      'Right: right label',
      'One Two Three',
      'Default: default tab value',
      'After custom tabs.',
    ])
    expect(lines.map((line) => line.baselinePt)).toEqual([
      82.7, 105.05, 127.4, 149.75, 172.1, 194.45, 216.8,
    ])
  })
})

describe('legacy Word extended page number format layout', () => {
  const patchedFormats = (formats: number[]) => {
    const bytes = loadFixture('legacy-page-number-formats.doc').slice()
    const occurrences: number[] = []
    for (let index = 0; index + 2 < bytes.length; index += 1) {
      if (bytes[index] === 0x0e && bytes[index + 1] === 0x30) occurrences.push(index)
    }
    expect(occurrences).toHaveLength(formats.length)
    occurrences.forEach((at, index) => {
      bytes[at + 2] = formats[index]
    })
    return bytes
  }
  const footerTexts = (result: LayoutResult) =>
    result.pages.map(
      (page) =>
        pageLines(page).find((line) => line.text.startsWith('Formatted footer - Page '))?.text ??
        '',
    )

  it('draws legacy page fields in ordinal and text formats', async () => {
    const result = await layoutDocument(patchedFormats([0, 5, 6, 7, 4]), fonts)
    expect(result.notices).toEqual([])
    expect(footerTexts(result)).toEqual([
      'Formatted footer - Page 1 of 5',
      'Formatted footer - Page 2nd of 5',
      'Formatted footer - Page Three of 5',
      'Formatted footer - Page Fourth of 5',
      'Formatted footer - Page e of 5',
    ])
  })

  it('draws legacy page fields in decimal-zero and enclosed-circle formats', async () => {
    const result = await layoutDocument(patchedFormats([0, 22, 18, 3, 4]), fonts)
    expect(result.notices).toEqual([])
    expect(footerTexts(result)).toEqual([
      'Formatted footer - Page 1 of 5',
      'Formatted footer - Page 02 of 5',
      'Formatted footer - Page \u2462 of 5',
      'Formatted footer - Page D of 5',
      'Formatted footer - Page e of 5',
    ])
  })

  it('draws legacy page fields in other stored formats as decimal fallback', async () => {
    const result = await layoutDocument(patchedFormats([0, 8, 2, 3, 4]), fonts)
    expect(result.notices).toEqual([])
    expect(footerTexts(result)).toEqual([
      'Formatted footer - Page 1 of 5',
      'Formatted footer - Page 2 of 5',
      'Formatted footer - Page iii of 5',
      'Formatted footer - Page D of 5',
      'Formatted footer - Page e of 5',
    ])
  })

  it('continues legacy page numbering across sections with extended formats', async () => {
    const result = await layoutDocument(patchedFormats([0, 5, 6, 7, 22]), fonts)
    expect(result.notices).toEqual([])
    expect(footerTexts(result)).toEqual([
      'Formatted footer - Page 1 of 5',
      'Formatted footer - Page 2nd of 5',
      'Formatted footer - Page Three of 5',
      'Formatted footer - Page Fourth of 5',
      'Formatted footer - Page 05 of 5',
    ])
  })

  it('keeps legacy NUMPAGES decimal with extended page number formats', async () => {
    const result = await layoutDocument(patchedFormats([0, 5, 6, 7, 22]), fonts)
    expect(result.notices).toEqual([])
    for (const footer of footerTexts(result)) expect(footer.endsWith(' of 5')).toBe(true)
  })

  it('keeps legacy page layout unchanged around extended page number formats', async () => {
    const result = await layoutDocument(patchedFormats([0, 5, 6, 7, 22]), fonts)
    expect(result.pages).toHaveLength(5)
    expect(result.notices).toEqual([])
    for (const [pageIndex, page] of result.pages.entries()) {
      expect(pageLines(page).map((line) => line.baselinePt)).toEqual(
        pageLines(legacyPageNumberFormats.pages[pageIndex]).map((line) => line.baselinePt),
      )
    }
  })
})
