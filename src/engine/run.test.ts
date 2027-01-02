// @vitest-environment node
import { describe, expect, it } from 'vite-plus/test'
import { buildDocx, tableCell, tableRow, tableXml, textParagraph } from '../test/docx-builder'
import { loadFixture, loadFonts, pageLines } from '../test/reference'
import { layoutDocument } from './run'

describe('engine', () => {
  it('lays out docx header and footer pictures with their stories without skipped-content notices', async () => {
    const result = await layoutDocument(loadFixture('header-footer-images.docx'), loadFonts())
    expect(result.pages).toHaveLength(2)
    expect(result.notices).toEqual([])
    expect(result.pages.map((page) => page.images.length)).toEqual([3, 3])
    for (const [index, page] of result.pages.entries()) {
      const text = page.fragments.map((fragment) => fragment.text).join(' ')
      expect(text).toContain('Header logo')
      expect(text).toContain(`${index === 0 ? 'First' : 'Second'} page body text.`)
      expect(text).toContain(`Footer page ${index + 1} of 2`)
    }
  })

  it('returns pages and no notices for a supported fixture', async () => {
    const result = await layoutDocument(loadFixture('paragraphs-a4.docx'), loadFonts())
    expect(result.pages).toHaveLength(5)
    expect(result.notices).toEqual([])
  })

  it('refuses a document whose font family was not supplied', async () => {
    await expect(layoutDocument(loadFixture('paragraphs-a4.docx'), [])).rejects.toThrow(
      /This document uses the font "Calibri", which was not supplied/,
    )
  })

  it('refuses a font variant that was not supplied', async () => {
    const regular = loadFonts().filter((font) => !font.bold && !font.italic)
    await expect(layoutDocument(loadFixture('paragraphs-a4.docx'), regular)).rejects.toThrow(
      /Calibri.*bold/,
    )
  })

  it('returns notices for skipped content and still returns pages', async () => {
    const nested = tableXml([tableRow([tableCell(textParagraph('nested cell'))])], {
      grid: [2000],
    })
    const outer = tableXml([tableRow([tableCell(textParagraph('outer cell') + nested)])], {
      grid: [4000],
    })
    const bytes = buildDocx({
      body: textParagraph('Before the table') + outer + textParagraph('After the table'),
    })
    const result = await layoutDocument(bytes, loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices.map((notice) => notice.text)).toContain('Skipped content: 1 table.')
    const text = result.pages[0].fragments.map((fragment) => fragment.text).join('')
    expect(text).toContain('Before the table')
    expect(text).toContain('outer cell')
    expect(text).toContain('After the table')
    expect(text).not.toContain('nested cell')
  })

  it('refuses a document over the page limit', async () => {
    const body = Array.from(
      { length: 2001 },
      (_, index) =>
        `<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>page ${index}</w:t></w:r></w:p>`,
    ).join('')
    await expect(layoutDocument(buildDocx({ body }), loadFonts())).rejects.toThrow(
      /page count limit of 2,000/,
    )
  })

  it('opens legacy .doc documents and reports their notices', async () => {
    const basic = await layoutDocument(loadFixture('legacy-basic.doc'), loadFonts())
    expect(basic.pages).toHaveLength(4)
    expect(basic.notices).toEqual([])
    const legacyTable = await layoutDocument(loadFixture('legacy-table.doc'), loadFonts())
    expect(legacyTable.pages).toHaveLength(1)
    expect(legacyTable.notices).toEqual([])
    const legacyLists = await layoutDocument(loadFixture('legacy-lists.doc'), loadFonts())
    expect(legacyLists.pages).toHaveLength(1)
    expect(legacyLists.notices).toEqual([])
    const legacyListLevels = await layoutDocument(
      loadFixture('legacy-list-levels.doc'),
      loadFonts(),
    )
    expect(legacyListLevels.pages).toHaveLength(1)
    expect(legacyListLevels.notices).toEqual([])
    const unsupported = await layoutDocument(loadFixture('legacy-unsupported.doc'), loadFonts())
    expect(unsupported.pages).toHaveLength(1)
    expect(unsupported.notices).toEqual([])
  })

  it('lays out legacy list suffixes and legal numbering without skipped-content notices', async () => {
    const result = await layoutDocument(loadFixture('legacy-list-labels.doc'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const text = result.pages[0].fragments.map((fragment) => fragment.text).join(' ')
    expect(text).toContain('a. Space suffix item')
    expect(text).toContain('b. Space suffix wraps onto following lines')
    expect(text).toContain('b.aNothing suffix item')
    expect(text).toContain('1.1.')
    expect(text).toContain('Legal nested one')
    expect(text).toContain('2.1.')
    expect(text).toContain('Legal nested under second')
  })

  it('lays out legacy ordinal and text list markers without skipped-content notices', async () => {
    const result = await layoutDocument(loadFixture('legacy-list-text-formats.doc'), loadFonts())
    expect(result.pages).toHaveLength(2)
    expect(result.notices).toEqual([])
    const text = result.pages
      .flatMap((page) => page.fragments)
      .map((fragment) => fragment.text)
      .join(' ')
    expect(text).toContain('1st First ordinal item')
    expect(text).toContain('21st Twenty-first ordinal item')
    expect(text).toContain('One thousand One thousand item')
    expect(text).toContain('Twenty-first Twenty-first word item')
    expect(text).toContain('One thousandth One thousandth word item')
  })

  it('keeps supported legacy next-page sections out of the skipped notice', async () => {
    const result = await layoutDocument(loadFixture('legacy-sections.doc'), loadFonts())
    expect(result.pages).toHaveLength(4)
    expect(result.notices).toEqual([])
    const text = result.pages
      .flatMap((page) => page.fragments)
      .map((fragment) => fragment.text)
      .join(' ')
    expect(text).toContain('Legacy section one page.')
    expect(text).toContain('Legacy section two page two.')
    expect(text).toContain('Legacy section three page.')
    expect(text).toContain('Section one footer - Page 1 of 4')
    expect(text).toContain('Section two first footer - Page 2 of 4')
    expect(text).toContain('Section two default footer - Page 4 of 4')
  })

  it('keeps legacy inline pictures out of the skipped notice', async () => {
    const result = await layoutDocument(loadFixture('legacy-pictures.doc'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    expect(result.pages[0].images).toHaveLength(3)
    expect(result.assets.map((asset) => asset.mediaType)).toEqual([
      'image/png',
      'image/png',
      'image/jpeg',
    ])
    expect(Array.from(result.assets[2].bytes.slice(0, 3))).toEqual([0xff, 0xd8, 0xff])
    const text = result.pages[0].fragments.map((fragment) => fragment.text).join(' ')
    expect(text).toContain('Legacy figures follow.')
    expect(text).toContain('right of the picture.')
    expect(text).toContain('After the pictures.')
  })

  it('lays out cropped legacy inline pictures with cropped frame flow', async () => {
    const result = await layoutDocument(
      loadFixture('legacy-inline-picture-cropping.doc'),
      loadFonts(),
    )
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const images = result.pages[0].images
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
    const text = result.pages[0].fragments.map((fragment) => fragment.text).join(' ')
    expect(text).toContain('Horizontal crop:')
    expect(text).toContain('after horizontal crop.')
    expect(text).toContain('after vertical crop.')
    expect(text).toContain('after combined crop.')
  })

  it('lays out rotated legacy inline pictures inside text flow', async () => {
    const result = await layoutDocument(
      loadFixture('legacy-inline-picture-rotation.doc'),
      loadFonts(),
    )
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const images = result.pages[0].images
    expect(images).toHaveLength(4)
    expect(images.map((image) => image.rotation)).toEqual([90, 180, 45, 270])
    expect(images.map((image) => image.front)).toEqual([undefined, undefined, undefined, undefined])
    const fragments = result.pages[0].fragments
    expect(fragments.find((fragment) => fragment.text === 'Before 90: ')?.baselinePt).toBeCloseTo(
      105.05,
      1,
    )
    expect(fragments.find((fragment) => fragment.text.startsWith(' after 90'))?.xPt).toBeCloseTo(
      193.05,
      1,
    )
    expect(fragments.find((fragment) => fragment.text === 'Before 180: ')?.baselinePt).toBeCloseTo(
      232.65,
      1,
    )
    expect(fragments.find((fragment) => fragment.text === 'Before 45: ')?.baselinePt).toBeCloseTo(
      306.25,
      1,
    )
    const text = fragments.map((fragment) => fragment.text).join(' ')
    expect(text).toContain('Before inline rotated pictures.')
    expect(text).toContain('after 90.')
    expect(text).toContain('after 180.')
    expect(text).toContain('after 45.')
    expect(text).toContain('After inline rotated pictures.')
    expect(
      fragments.find((fragment) => fragment.text === 'After inline rotated pictures.')?.baselinePt,
    ).toBeCloseTo(557.3, 1)
  })

  it('lays out cropped rotated legacy inline pictures inside text flow', async () => {
    const result = await layoutDocument(
      loadFixture('legacy-inline-picture-crop-rotation.doc'),
      loadFonts(),
    )
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const images = result.pages[0].images
    expect(images).toHaveLength(4)
    expect(images.map((image) => image.rotation)).toEqual([90, 45, 180, 270])
    expect(images[0].crop!.left).toBeCloseTo(0.25, 2)
    expect(images[1].crop!.bottom).toBeCloseTo(0.25, 2)
    expect(images[2].crop!.top).toBeCloseTo(0.25, 2)
    expect(images[3].crop!.top).toBeCloseTo(0.25, 2)
    const fragments = result.pages[0].fragments
    expect(fragments.find((fragment) => fragment.text === 'Before 90: ')?.baselinePt).toBeCloseTo(
      105.05,
      1,
    )
    expect(fragments.find((fragment) => fragment.text.startsWith(' after 90'))?.xPt).toBeCloseTo(
      193.05,
      1,
    )
    expect(fragments.find((fragment) => fragment.text.startsWith(' after 45'))?.xPt).toBeCloseTo(
      253.6,
      1,
    )
    expect(fragments.find((fragment) => fragment.text.startsWith(' after 180'))?.xPt).toBeCloseTo(
      252.65,
      1,
    )
    expect(
      fragments.find((fragment) => fragment.text === 'After inline cropped rotated pictures.')
        ?.baselinePt,
    ).toBeCloseTo(557.3, 1)
    const text = fragments.map((fragment) => fragment.text).join(' ')
    expect(text).toContain('Before inline cropped rotated pictures.')
    expect(text).toContain('After inline cropped rotated pictures.')
  })

  it('keeps legacy table cell properties out of the skipped notice', async () => {
    const result = await layoutDocument(loadFixture('legacy-table-properties.doc'), loadFonts())
    expect(result.pages).toHaveLength(2)
    expect(result.notices).toEqual([])
    const text = result.pages
      .flatMap((page) => page.fragments)
      .map((fragment) => fragment.text)
      .join(' ')
    expect(text).toContain('Legacy formatted table follows.')
    expect(text).toContain('Item')
    expect(text).toContain('Stock note: deliveries')
    expect(text).toContain('Bottom aligned')
    expect(text).toContain('Subtotal for the spring order')
    expect(text).toContain('After the formatted table.')
    expect(
      result.pages[0].shapes.filter((shape) => shape.kind === 'rect' && shape.color === '#d9e2f3'),
    ).toHaveLength(4)
    expect(
      result.pages[0].shapes.some((shape) => shape.kind === 'line' && shape.color === '#404040'),
    ).toBe(true)
  })

  it('lays out rotated legacy anchored pictures at their anchor centers', async () => {
    const result = await layoutDocument(
      loadFixture('legacy-anchored-picture-rotation.doc'),
      loadFonts(),
    )
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const images = result.pages[0].images
    expect(images).toHaveLength(3)
    expect(images.map((image) => image.rotation)).toEqual([90, 180, 45])
    expect(images.map((image) => image.front)).toEqual([undefined, true, true])
    const text = result.pages[0].fragments.map((fragment) => fragment.text).join(' ')
    expect(text).toContain('Legacy anchored rotation behind this text.')
    expect(text).toContain('After rotated anchored pictures.')
  })

  it('lays out wrapped rotated legacy anchored pictures on three pages', async () => {
    const result = await layoutDocument(
      loadFixture('legacy-anchored-picture-wrapped-rotation.doc'),
      loadFonts(),
    )
    expect(result.pages).toHaveLength(3)
    expect(result.notices).toEqual([])
    expect(result.pages.map((page) => page.images.length)).toEqual([1, 1, 1])
    expect(result.pages.map((page) => page.images[0].rotation)).toEqual([90, 45, 90])
    expect(result.pages.map((page) => page.images[0].front)).toEqual([true, true, true])
    expect(result.pages[0].fragments[0].xPt).toBeCloseTo(135.1, 1)
    const text = result.pages
      .flatMap((page) => page.fragments)
      .map((fragment) => fragment.text)
      .join(' ')
    expect(text).toContain('After rounded 90 square wrap.')
    expect(text).toContain('After angled square wrap.')
    expect(text).toContain('After rotated top and bottom wrap.')
  })

  it('lays out cropped rotated legacy anchored pictures with wrapped text', async () => {
    const result = await layoutDocument(
      loadFixture('legacy-anchored-picture-crop-rotation.doc'),
      loadFonts(),
    )
    expect(result.pages).toHaveLength(3)
    expect(result.notices).toEqual([])
    expect(result.pages.map((page) => page.images.length)).toEqual([2, 1, 1])
    expect(result.pages[0].images.map((image) => image.rotation)).toEqual([90, 45])
    expect(result.pages[0].images.map((image) => image.front)).toEqual([undefined, true])
    expect(result.pages[0].images[0].crop!.left).toBeCloseTo(0.25, 2)
    expect(result.pages[0].images[1].crop!.bottom).toBeCloseTo(0.25, 2)
    expect(result.pages[1].images[0]).toMatchObject({
      rotation: 90,
      front: true,
      crop: { right: 0, top: 0, bottom: 0 },
    })
    expect(result.pages[1].fragments[0].xPt).toBeCloseTo(135.1, 1)
    expect(
      result.pages[2].fragments.some((fragment) => Math.abs(fragment.topPt - 243) <= 0.1),
    ).toBe(true)
    const text = result.pages
      .flatMap((page) => page.fragments)
      .map((fragment) => fragment.text)
      .join(' ')
    expect(text).toContain('After cropped rotated pictures.')
    expect(text).toContain('Following paragraph after wrapped cropped rotation.')
    expect(text).toContain('Following paragraph after top and bottom cropped rotation.')
  })

  it('lays out cropped legacy anchored pictures with anchored frame flow', async () => {
    const result = await layoutDocument(
      loadFixture('legacy-anchored-picture-cropping.doc'),
      loadFonts(),
    )
    expect(result.pages).toHaveLength(2)
    expect(result.notices).toEqual([])
    expect(result.pages[0].images).toHaveLength(2)
    expect(result.pages[1].images).toHaveLength(1)
    expect(result.pages[0].images[0]).toMatchObject({
      crop: { left: 0.25, right: 0.25, top: 0, bottom: 0 },
    })
    expect(result.pages[0].images[1]).toMatchObject({
      crop: { left: 0, right: 0, top: 0.25, bottom: 0.25 },
      front: true,
    })
    expect(result.pages[1].images[0]).toMatchObject({
      crop: { left: 0.25, right: 0.25, top: 0.25, bottom: 0.25 },
      front: true,
    })
    const text = result.pages
      .flatMap((page) => page.fragments)
      .map((fragment) => fragment.text)
      .join(' ')
    expect(text).toContain('Legacy anchored crop behind this text.')
    expect(text).toContain('Following paragraph after wrapped cropped anchor.')
  })

  it('keeps supported legacy anchored pictures out of the skipped notice', async () => {
    const result = await layoutDocument(loadFixture('legacy-anchored-pictures.doc'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    expect(result.assets.map((asset) => asset.mediaType)).toEqual(['image/png', 'image/jpeg'])
    expect(result.pages[0].images).toHaveLength(2)
    expect(result.pages[0].images.map((image) => image.front)).toEqual([undefined, true])
    const text = result.pages[0].fragments.map((fragment) => fragment.text).join(' ')
    expect(text).toContain('Legacy anchored logo sits behind this text.')
    expect(text).toContain('A legacy badge overlaps this paragraph text')
    expect(text).toContain('After the anchored pictures.')
  })

  it('keeps supported legacy top-and-bottom wrapped pictures out of the skipped notice', async () => {
    const result = await layoutDocument(loadFixture('legacy-top-bottom-wrap.doc'), loadFonts())
    expect(result.pages).toHaveLength(2)
    expect(result.notices).toEqual([])
    expect(result.assets.map((asset) => asset.mediaType)).toEqual(['image/png'])
    expect(result.pages[0].images).toHaveLength(1)
    expect(result.pages[0].images[0]).toMatchObject({
      assetId: 'image-1',
      topPt: 150,
      widthPt: 180,
      heightPt: 54,
    })
    const text = result.pages
      .flatMap((page) => page.fragments)
      .map((fragment) => fragment.text)
      .join(' ')
    expect(text).toContain('Word1 sample text fills')
    expect(text).toContain('Following paragraph below the wrapped image.')
    expect(text).toContain('Second page starts normally.')
  })

  it('keeps supported legacy square-wrapped pictures out of the skipped notice', async () => {
    const square = await layoutDocument(loadFixture('legacy-square-wrap.doc'), loadFonts())
    expect(square.pages).toHaveLength(3)
    expect(square.notices).toEqual([])
    expect(square.assets.map((asset) => asset.mediaType)).toEqual(['image/png', 'image/png'])
    expect(square.pages.map((page) => page.images.length)).toEqual([1, 1, 0])
    expect(square.pages[0].images[0]).toMatchObject({ xPt: 343.3, topPt: 150 })
    expect(square.pages[1].images[0]).toMatchObject({ xPt: 72, topPt: 150 })

    const midColumn = await layoutDocument(loadFixture('legacy-mid-column-wrap.doc'), loadFonts())
    expect(midColumn.pages).toHaveLength(4)
    expect(midColumn.notices).toEqual([])
    expect(midColumn.assets.map((asset) => asset.mediaType)).toEqual(['image/png'])
    expect(midColumn.pages.map((page) => page.images.length)).toEqual([1, 1, 1, 1])
    for (const page of midColumn.pages) {
      expect(page.images[0]).toMatchObject({ xPt: 207.65, topPt: 150 })
    }
  })

  it('lays out legacy tight and through wrapped pictures with wrapped text and no skipped notices', async () => {
    const result = await layoutDocument(loadFixture('legacy-tight-through-wrap.doc'), loadFonts())
    expect(result.pages).toHaveLength(2)
    expect(result.notices).toEqual([])
    expect(result.assets.map((asset) => asset.mediaType)).toEqual(['image/png', 'image/png'])
    expect(result.pages.map((page) => page.images.length)).toEqual([1, 1])
    expect(result.pages[0].images[0]).toMatchObject({ xPt: 343.3, topPt: 150 })
    expect(result.pages[1].images[0]).toMatchObject({ xPt: 72, topPt: 150 })
    const text = result.pages
      .flatMap((page) => page.fragments)
      .map((fragment) => fragment.text)
      .join(' ')
    expect(text).toContain('Tight1')
    expect(text).toContain('Follow1')
    expect(text).toContain('Through1')
    expect(text).toContain('After tight and through wrap.')
  })

  it('draws supported legacy coloured runs without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('legacy-text-colours.doc'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments.find((fragment) => fragment.text === 'red alert')?.color).toBe('#ff0000')
    expect(fragments.find((fragment) => fragment.text === 'green note')?.color).toBe('#00b050')
    expect(fragments.find((fragment) => fragment.text === 'blue link')?.color).toBe('#0000ff')
    expect(fragments.find((fragment) => fragment.text === 'Bold orange')).toMatchObject({
      color: '#ed7d31',
      bold: true,
    })
    const text = fragments.map((fragment) => fragment.text).join(' ')
    expect(text).toContain('Legacy run colours follow.')
    expect(text).toContain('After the coloured text.')
  })

  it('draws supported legacy custom tab stops without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('legacy-custom-tabs.doc'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(
      fragments.find((fragment) => fragment.text === 'value starts at the left tab stop.'),
    ).toMatchObject({ xPt: 234 })
    const rightLabel = fragments.find((fragment) => fragment.text === 'right label')!
    expect(rightLabel.xPt + rightLabel.widthPt).toBeCloseTo(540, 1)
    const text = fragments.map((fragment) => fragment.text).join(' ')
    expect(text).toContain('Before custom tabs.')
    expect(text).toContain('After custom tabs.')
  })

  it('lays out legacy tab leaders with stored leader characters and no notices', async () => {
    const result = await layoutDocument(loadFixture('legacy-tab-leaders.doc'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments.some((fragment) => fragment.text === `Dots${'.'.repeat(44)}`)).toBe(true)
    expect(fragments.some((fragment) => fragment.text === `Hyphens${'-'.repeat(67)}`)).toBe(true)
    expect(fragments.some((fragment) => fragment.text === `Underscore${'_'.repeat(24)}`)).toBe(true)
    expect(fragments.some((fragment) => fragment.text === 'Plain')).toBe(true)
    expect(fragments.filter((fragment) => fragment.text === 'value')).toHaveLength(4)
  })

  it('draws supported legacy named paragraph styles without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('legacy-paragraph-styles.doc'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(
      fragments.find(
        (fragment) =>
          fragment.text === 'Notice style paragraph with stored centre alignment and spacing.',
      ),
    ).toMatchObject({ fontSizePt: 14, bold: true, color: '#1f4e79' })
    expect(
      fragments.find(
        (fragment) => fragment.text === 'Direct overrides keep style size but use red regular text',
      ),
    ).toMatchObject({ fontSizePt: 14, bold: false, color: '#ff0000' })
    const text = fragments.map((fragment) => fragment.text).join(' ')
    expect(text).toContain('Before styled paragraphs.')
    expect(text).toContain('After styled paragraphs.')
  })

  it('draws supported legacy tracked insertions and deletions without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('legacy-tracked-changes.doc'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments.find((fragment) => fragment.text === 'AliceInsert')).toMatchObject({
      color: '#0646a2',
      underline: true,
      strike: false,
    })
    expect(fragments.find((fragment) => fragment.text === 'AliceDelete')).toMatchObject({
      color: '#0646a2',
      underline: false,
      strike: true,
    })
    expect(fragments.find((fragment) => fragment.text === 'BobInsert')).toMatchObject({
      color: '#579d1c',
      underline: true,
      strike: false,
    })
    expect(fragments.find((fragment) => fragment.text === 'BobDelete')).toMatchObject({
      color: '#579d1c',
      underline: false,
      strike: true,
    })
    const text = fragments.map((fragment) => fragment.text).join('')
    expect(text).toContain('Start AliceInsert mid AliceDelete then BobInsert end BobDelete.')
    expect(text).toContain('Before legacy tracked changes.')
    expect(text).toContain('After legacy tracked changes.')
  })

  it('lays out supported legacy body fields without skipped-content notices', async () => {
    const result = await layoutDocument(loadFixture('legacy-body-fields.doc'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments.find((fragment) => fragment.text === 'Example link')).toMatchObject({
      italic: true,
      color: '#0000ff',
    })
    expect(fragments.find((fragment) => fragment.text === 'Quoted body result')).toMatchObject({
      underline: true,
    })
    const text = fragments.map((fragment) => fragment.text).join(' ')
    expect(text).toContain('Before legacy body fields.')
    expect(text).toContain('IF true result middle')
    expect(text).toContain('Example link')
    expect(text).toContain('Quoted body result')
    expect(text).toContain('After legacy body fields.')
    expect(text).not.toContain('FORMULA')
    expect(text).not.toContain('example.com')
  })

  it('lays out supported legacy body page fields without skipped-content notices', async () => {
    const result = await layoutDocument(loadFixture('legacy-body-page-fields.doc'), loadFonts())
    expect(result.pages).toHaveLength(3)
    expect(result.notices).toEqual([])
    expect(
      result.pages.map((page) => page.fragments.map((fragment) => fragment.text).join('')),
    ).toEqual([
      'First page body field: 1 of 3.',
      'Second page body field: 2 of 3.',
      'Third page body field: 3 of 3.',
    ])
  })

  it('lays out supported legacy body reference fields without skipped-content notices', async () => {
    const result = await layoutDocument(
      loadFixture('legacy-body-reference-fields.doc'),
      loadFonts(),
    )
    expect(result.pages).toHaveLength(2)
    expect(result.notices).toEqual([])
    expect(
      result.pages.map((page) => page.fragments.map((fragment) => fragment.text).join('')),
    ).toEqual([
      'Reference target text.Body references: Reference target text. / 1.',
      'Repeated references: Reference target text. / 1.',
    ])
  })

  it('lays out supported legacy stored-result fields in body and footer without skipped-content notices', async () => {
    const result = await layoutDocument(loadFixture('legacy-stored-result-fields.doc'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const text = result.pages[0].fragments.map((fragment) => fragment.text).join(' ')
    expect(text).toContain('Merge and user: Merge value / User value.')
    expect(text).toContain('Created and saved: 1/2/2026 3:04:05 AM / 1/2/2026 3:04:05 AM.')
    expect(text).toContain('Variable and object: Variable value / Embed result / Control result.')
    expect(text).toContain('Footer: Story variable / 1.')
  })

  it('lays out supported legacy body form text fields without skipped-content notices', async () => {
    const result = await layoutDocument(
      loadFixture('legacy-body-form-text-fields.doc'),
      loadFonts(),
    )
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    expect(result.pages[0].fragments.map((fragment) => fragment.text).join('')).toBe(
      'Form text: Filled form text end.Second field: Another value.',
    )
    expect(
      result.pages[0].fragments.find((fragment) => fragment.text === 'Filled form text'),
    ).toMatchObject({ bold: true })
  })

  it('lays out supported legacy body document-information fields without skipped-content notices', async () => {
    const result = await layoutDocument(
      loadFixture('legacy-body-document-info-fields.doc'),
      loadFonts(),
    )
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const text = result.pages[0].fragments.map((fragment) => fragment.text).join(' ')
    expect(text).toContain('Title and subject: Fixture Info Title / Fixture Info Subject.')
    expect(text).toContain('Author and editor: Fixture Info Author / Fixture Info Editor.')
    expect(text).toContain(
      'File and properties: legacy-body-document-info-fields.doc / Fixture Info Title / Fixture Info Company.',
    )
  })

  it('lays out supported legacy header and footer document-information fields without skipped-content notices', async () => {
    const result = await layoutDocument(
      loadFixture('legacy-header-footer-document-info-fields.doc'),
      loadFonts(),
    )
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const text = result.pages[0].fragments.map((fragment) => fragment.text).join(' ')
    expect(text).toContain(
      'Header: Fixture Info Title / legacy-header-footer-document-info-fields.doc.',
    )
    expect(text).toContain('Header and footer document-information fields.')
    expect(text).toContain('Footer info: Fixture Info Subject / Fixture Info Author.')
    expect(text).toContain('Footer details: Fixture Info Editor / Fixture Info Title.')
  })

  it('lays out supported legacy header and footer reference fields without skipped-content notices', async () => {
    const result = await layoutDocument(
      loadFixture('legacy-header-footer-reference-fields.doc'),
      loadFonts(),
    )
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const text = result.pages[0].fragments.map((fragment) => fragment.text).join('')
    expect(text).toContain('Header: Example link / Reference target text. / 1.')
    expect(text).toContain('Footer: 1 / Reference target text. / Example link.')
    expect(text).not.toContain('PAGEREF')
    expect(text).not.toContain('example.com')
  })

  it('keeps supported legacy headers and footers out of the skipped notice', async () => {
    const defaultResult = await layoutDocument(loadFixture('legacy-header-footer.doc'), loadFonts())
    expect(defaultResult.pages).toHaveLength(2)
    expect(defaultResult.notices).toEqual([])
    const defaultText = defaultResult.pages
      .flatMap((page) => page.fragments)
      .map((fragment) => fragment.text)
      .join(' ')
    expect(defaultText).toContain('Legacy header')
    expect(defaultText).toContain('Page 1 of 2')
    expect(defaultText).toContain('Page 2 of 2')
    const variantsResult = await layoutDocument(
      loadFixture('legacy-header-variants.doc'),
      loadFonts(),
    )
    expect(variantsResult.pages).toHaveLength(3)
    expect(variantsResult.notices).toEqual([])
    const variantsText = variantsResult.pages
      .flatMap((page) => page.fragments)
      .map((fragment) => fragment.text)
      .join(' ')
    expect(variantsText).toContain('First legacy header')
    expect(variantsText).toContain('Even footer - Page 2 of 3')
    expect(variantsText).toContain('Default footer - Page 3 of 3')
  })

  it('lays out supported legacy header and footer pictures on both pages', async () => {
    const result = await layoutDocument(
      loadFixture('legacy-header-footer-pictures.doc'),
      loadFonts(),
    )
    expect(result.pages).toHaveLength(2)
    expect(result.notices).toEqual([])
    expect(result.assets.map((asset) => asset.mediaType)).toEqual(['image/png', 'image/jpeg'])
    for (const page of result.pages) {
      expect(page.images).toHaveLength(2)
      expect(page.images.map((image) => image.assetId)).toEqual(['image-1', 'image-2'])
    }
    const text = result.pages
      .flatMap((page) => page.fragments)
      .map((fragment) => fragment.text)
      .join(' ')
    expect(text).toContain('Legacy header text')
    expect(text).toContain('Footer note - Page 1 of 2')
    expect(text).toContain('Footer note - Page 2 of 2')
  })

  it('lays out rotated legacy header and footer pictures on both pages', async () => {
    const result = await layoutDocument(
      loadFixture('legacy-header-footer-rotated-pictures.doc'),
      loadFonts(),
    )
    expect(result.pages).toHaveLength(2)
    expect(result.notices).toEqual([])
    expect(result.assets.map((asset) => asset.mediaType)).toEqual(['image/png', 'image/png'])
    for (const page of result.pages) {
      expect(page.images).toHaveLength(2)
      expect(page.images.map((image) => image.rotation)).toEqual([90, 90])
      expect(page.images[1].crop!.left).toBeCloseTo(0.25, 2)
    }
    const text = result.pages
      .flatMap((page) => page.fragments)
      .map((fragment) => fragment.text)
      .join(' ')
    expect(text).toContain('First page with rotated header and footer pictures.')
    expect(text).toContain('Second page repeats rotated header and footer pictures.')
    expect(text).toContain('Header before')
    expect(text).toContain('after header.')
    expect(text).toContain('Footer note - Page 1 of 2')
    expect(text).toContain('Footer note - Page 2 of 2')
  })

  it('lays out supported legacy wrapped header and footer pictures on both pages', async () => {
    const result = await layoutDocument(
      loadFixture('legacy-header-footer-wrapped-pictures.doc'),
      loadFonts(),
    )
    expect(result.pages).toHaveLength(2)
    expect(result.notices).toEqual([])
    expect(result.assets.map((asset) => asset.mediaType)).toEqual([
      'image/png',
      'image/png',
      'image/png',
      'image/jpeg',
    ])
    for (const page of result.pages) {
      expect(page.images).toHaveLength(4)
    }
    const text = result.pages
      .flatMap((page) => page.fragments)
      .map((fragment) => fragment.text)
      .join(' ')
    expect(text).toContain('Wrapped header text - Page 1')
    expect(text).toContain('Wrapped header text - Page 2')
    expect(text).toContain('Wrapped footer note - Page 1 of 2')
    expect(text).toContain('Wrapped footer note - Page 2 of 2')
  })

  it('lays out supported legacy header and footer lists on both pages', async () => {
    const result = await layoutDocument(loadFixture('legacy-header-footer-lists.doc'), loadFonts())
    expect(result.pages).toHaveLength(2)
    expect(result.notices).toEqual([])
    const text = result.pages
      .flatMap((page) => page.fragments)
      .map((fragment) => fragment.text)
      .join(' ')
    expect(text).toContain('•Header bullet one')
    expect(text).toContain('4. Header number four')
    expect(text).toContain('b. Footer letter b')
    expect(text).toContain('Footer list note - Page 1 of 2')
    expect(text).toContain('Footer list note - Page 2 of 2')
  })

  it('lays out restarted page numbers in legacy section headers and footers', async () => {
    const result = await layoutDocument(loadFixture('legacy-page-number-restarts.doc'), loadFonts())
    expect(result.pages).toHaveLength(4)
    expect(result.notices).toEqual([])
    const pagesText = result.pages.map((page) =>
      page.fragments.map((fragment) => fragment.text).join(' '),
    )
    expect(pagesText[0]).toContain('Odd restart header')
    expect(pagesText[0]).toContain('Restart footer - Page 1')
    expect(pagesText[1]).toContain('Restart footer - Page 5')
    expect(pagesText[2]).toContain('Even restart header')
    expect(pagesText[2]).toContain('Even restart footer - Page 6')
    expect(pagesText[3]).toContain('Restart footer - Page 7')
  })

  it('lays out formatted page fields in legacy section headers and footers', async () => {
    const result = await layoutDocument(loadFixture('legacy-page-number-formats.doc'), loadFonts())
    expect(result.pages).toHaveLength(5)
    expect(result.notices).toEqual([])
    const pagesText = result.pages.map((page) =>
      page.fragments.map((fragment) => fragment.text).join(' '),
    )
    expect(pagesText[0]).toContain('Formatted footer - Page 1 of 5')
    expect(pagesText[1]).toContain('Formatted footer - Page II of 5')
    expect(pagesText[2]).toContain('Formatted footer - Page iii of 5')
    expect(pagesText[3]).toContain('Formatted footer - Page D of 5')
    expect(pagesText[4]).toContain('Formatted footer - Page e of 5')
  })

  it('draws decimal fallback for an unsupported legacy page number format', async () => {
    const bytes = loadFixture('legacy-page-number-formats.doc').slice()
    const needle = [0x0e, 0x30, 0x01]
    let at = -1
    outer: for (let index = 0; index + needle.length <= bytes.length; index += 1) {
      for (let offset = 0; offset < needle.length; offset += 1) {
        if (bytes[index + offset] !== needle[offset]) continue outer
      }
      at = index
      break
    }
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at + 2] = 0x08
    const result = await layoutDocument(bytes, loadFonts())
    expect(result.pages).toHaveLength(5)
    expect(result.notices).toEqual([])
    const text = result.pages[1].fragments.map((fragment) => fragment.text).join(' ')
    expect(text).toContain('Formatted footer - Page 2 of 5')
  })

  it('lays out legacy table rows split across pages with stored alignment', async () => {
    const result = await layoutDocument(loadFixture('legacy-table-row-layout.doc'), loadFonts())
    expect(result.pages).toHaveLength(4)
    expect(result.notices).toEqual([])
    const pagesText = result.pages.map((page) =>
      page.fragments.map((fragment) => fragment.text).join(' '),
    )
    expect(pagesText[0]).toContain('Split cell line 2.')
    expect(pagesText[0]).not.toContain('Split cell line 3.')
    expect(pagesText[1]).toContain('Split cell line 3.')
    expect(pagesText[2]).toContain('Split cell line 56.')
    expect(pagesText[3]).toContain('Whole cell line 1.')
    expect(pagesText[3]).toContain('Right A')
    expect(pagesText[3]).toContain('Left A')
    expect(result.pages[3].shapes.length).toBeGreaterThan(0)
  })

  it('draws supported legacy vertically merged split rows without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('legacy-table-merge-split.doc'), loadFonts())
    expect(result.pages).toHaveLength(3)
    expect(result.notices).toEqual([])
    const pagesText = result.pages.map((page) =>
      page.fragments.map((fragment) => fragment.text).join(' '),
    )
    expect(pagesText[0]).toContain('Merged top')
    expect(pagesText[0]).toContain('Split line 27.')
    expect(pagesText[1]).toContain('Split line 28.')
    expect(pagesText[1]).toContain('Split line 55.')
    expect(pagesText[2]).toContain('Split line 56.')
    expect(pagesText[2]).toContain('Second right')
    expect(pagesText[2]).toContain('After merge left')
  })

  it('lays out legacy named character styles on runs and table cells', async () => {
    const result = await layoutDocument(loadFixture('legacy-character-styles.doc'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments.find((fragment) => fragment.text === 'Strong style text')).toMatchObject({
      bold: true,
      italic: false,
      color: '#c00000',
    })
    expect(
      fragments.find(
        (fragment) => fragment.text === 'Emphasis inherits bold colour and adds italic',
      ),
    ).toMatchObject({ bold: true, italic: true, color: '#c00000' })
    expect(
      fragments.find((fragment) => fragment.text === 'direct blue regular override'),
    ).toMatchObject({ bold: false, color: '#0000ff' })
    expect(fragments.find((fragment) => fragment.text === 'Strong table cell')).toMatchObject({
      bold: true,
      color: '#c00000',
    })
  })

  it('lays out legacy decimal tab stops at stored positions', async () => {
    const result = await layoutDocument(loadFixture('legacy-decimal-tabs.doc'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    const decimal = fragments.find((fragment) => fragment.text === '123.45 tail')!
    expect(decimal.xPt).toBeCloseTo(217.4, 0)
    const whole = fragments.find((fragment) => fragment.text === '42')!
    expect(whole.xPt + whole.widthPt).toBeCloseTo(234, 1)
    const right = fragments.find((fragment) => fragment.text === 'right end')!
    expect(right.xPt + right.widthPt).toBeCloseTo(378, 1)
  })

  it('refuses an empty file, plain text and a compound file with readable messages', async () => {
    await expect(layoutDocument(new Uint8Array(), loadFonts())).rejects.toThrow(
      /This file is empty, not a Word document/,
    )
    await expect(layoutDocument(new TextEncoder().encode('hello'), loadFonts())).rejects.toThrow(
      /not a zip package/,
    )
    const cfb = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0, 0, 0])
    await expect(layoutDocument(cfb, loadFonts())).rejects.toThrow(/compound file/)
  })
})

describe('engine docx stored-result fields', () => {
  it('draws supported .docx stored-result fields without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('stored-result-fields.docx'), loadFonts())
    expect(result.pages).toHaveLength(2)
    expect(result.notices).toEqual([])
    const text = result.pages.map((page) =>
      page.fragments.map((fragment) => fragment.text).join(' '),
    )
    expect(text[0]).toContain('Body merge: Acme Corp / Fixture User')
    expect(text[0]).toContain('Body variables: North / Embedded result / Control result')
    expect(text[0]).toContain('Header field: Fixture Report / Fixture Author')
    expect(text[0]).toContain('Footer field: North - Page 1 of 2')
    expect(text[1]).toContain('Second page field: Fixture Report / stored-result-fields.docx')
    expect(text[1]).toContain('Second page number: 2 of 2')
    expect(text[1]).toContain('Footer field: North - Page 2 of 2')
    expect(text.join(' ')).not.toMatch(/MERGEFIELD|DOCVARIABLE|instrText/)
  })
})

describe('engine docx page numbering', () => {
  it('draws supported .docx page numbering without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('page-numbering.docx'), loadFonts())
    expect(result.pages).toHaveLength(5)
    expect(result.notices).toEqual([])
    expect(result.pages.map((page) => pageLines(page).map((line) => line.text))).toEqual([
      ['Odd header - Page v', 'Format section one page.', 'Odd footer - Page v'],
      ['Even header - Page VI', 'Format section two page one.', 'Even footer - Page VI'],
      ['Odd header - Page VII', 'Format section two page two.', 'Odd footer - Page VII'],
      ['Odd header - Page E', 'Format section three page one.', 'Odd footer - Page E'],
      ['Even header - Page F', 'Format section three page two.', 'Even footer - Page F'],
    ])
  })
})

describe('engine docx list labels', () => {
  it('draws supported .docx list suffixes and legal numbering without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('list-labels.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const text = pageLines(result.pages[0]).map((line) => line.text)
    expect(text).toContain('a. Space suffix item')
    expect(text).toContain('b.aNothing suffix item')
    expect(text).toContain('1.1. Legal nested one')
    expect(text).toContain('2.1. Legal nested under second')
    expect(text).toContain('After label lists.')
  })
})

describe('engine docx tab stop aliases', () => {
  it('handles supported .docx tab stop aliases without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('tab-stop-aliases.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const lines = pageLines(result.pages[0])
    const at = (predicate: (text: string) => boolean) => lines.find((line) => predicate(line.text))!
    expect(
      Math.abs(at((text) => text === 'Start alias: start value').fragments[1].xPt - 216.0),
    ).toBeLessThanOrEqual(0.5)
    expect(
      Math.abs(at((text) => text === 'End alias: end value').fragments[1].xPt - 316.47),
    ).toBeLessThanOrEqual(0.5)
    const dots = at((text) => text.startsWith('Start dots:'))
    expect(dots.fragments[0].text).toContain('...')
    expect(Math.abs(dots.fragments[1].xPt - 216.0)).toBeLessThanOrEqual(0.5)
    const hyphens = at((text) => text.startsWith('End hyphens:'))
    expect(hyphens.fragments[0].text).toContain('---')
    expect(Math.abs(hyphens.fragments[1].xPt - 322.13)).toBeLessThanOrEqual(0.5)
  })
})

describe('engine docx tab stops and leaders', () => {
  it('draws supported .docx tab stops and leaders without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('tab-stops.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const text = pageLines(result.pages[0]).map((line) => line.text)
    expect(text).toContain('Decimal: 123.45 tail')
    expect(text).toContain('Whole: 42')
    expect(text.some((line) => /^Dots\.{10,}value$/.test(line))).toBe(true)
    expect(text.some((line) => /^Hyphens-{10,}value$/.test(line))).toBe(true)
    expect(text.some((line) => /^Underscore_{10,}value$/.test(line))).toBe(true)
    expect(text).toContain('After custom tabs.')
  })
})

describe('engine docx default tab stops', () => {
  it('draws supported .docx default tab stops without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('default-tab-stops.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const lines = pageLines(result.pages[0])
    const body = lines.find((line) => line.text === 'Body: One Two')!
    expect(body.fragments.map((fragment) => fragment.text)).toEqual(['Body:', 'One', 'Two'])
    expect(body.fragments[1].xPt).toBeCloseTo(144.1, 0)
    expect(body.fragments[2].xPt).toBeCloseTo(216.1, 0)
    const cell = lines.find((line) => line.text === 'Cell: Value')!
    expect(cell.fragments[1].xPt).toBeCloseTo(149.25, 0)
    expect(lines.map((line) => line.text)).toContain('Header: Top')
    expect(lines.map((line) => line.text)).toContain('Footer: Bottom')
  })
})

describe('engine docx table row splitting', () => {
  it('draws supported .docx split table rows without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('table-row-splitting.docx'), loadFonts())
    expect(result.pages).toHaveLength(3)
    expect(result.notices).toEqual([])
    const pages = result.pages.map((page) => pageLines(page).map((line) => line.text))
    expect(pages[0]).toContain('Split cell line 1. Split B')
    expect(pages[1]).toContain('Split cell line 25.')
    expect(pages[2]).toContain('Split cell line 56.')
    expect(pages[1][0]).toBe('Split header A Split header B')
    expect(pages[2][0]).toBe('Split header A Split header B')
    expect(pages[2]).toContain('Whole cell line 1. Whole B')
    expect(pages[2]).toContain('After split table.')
  })
})

describe('engine docx hidden runs', () => {
  it('omits supported .docx hidden runs without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('hidden-runs.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const text = result.pages[0].fragments.map((fragment) => fragment.text).join(' ')
    expect(text).toContain('Before hidden text.')
    expect(text).toContain('Body: visible')
    expect(text).toContain('Header: visible')
    expect(text).toContain('Footer: visible')
    expect(text).toContain('Cell: visible')
    expect(text).not.toContain('hidden body words')
    expect(text).not.toContain('hidden cell words')
    expect(text).not.toContain('hidden head words')
    expect(text).not.toContain('hidden foot words')
    const lines = pageLines(result.pages[0]).map((line) => line.text)
    expect(lines).toContain(
      'Wrapping: visible text continues across enough words to wrap onto a second line at the reference layout',
    )
    expect(lines).toContain('positions and spacing.')
  })
})

describe('engine docx cell border clearing', () => {
  it('handles supported .docx cleared table cell borders without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('cell-border-clearing.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const lines = result.pages[0].shapes.flatMap((shape) => (shape.kind === 'line' ? [shape] : []))
    const firstTable = lines.filter((line) => Math.max(line.y1Pt, line.y2Pt) < 120)
    expect(
      firstTable.some(
        (line) =>
          Math.abs(line.y1Pt - line.y2Pt) < 0.01 &&
          Math.abs(line.y1Pt - 85.45) < 0.5 &&
          line.x1Pt < 200,
      ),
    ).toBe(false)
    expect(
      firstTable.some(
        (line) =>
          Math.abs(line.y1Pt - line.y2Pt) < 0.01 &&
          Math.abs(line.y1Pt - 85.45) < 0.5 &&
          Math.abs(line.x2Pt - 372) < 0.5,
      ),
    ).toBe(true)
    expect(
      firstTable.some(
        (line) =>
          Math.abs(line.x1Pt - line.x2Pt) < 0.01 &&
          Math.abs(line.x1Pt - 72) < 0.5 &&
          line.y1Pt < 95,
      ),
    ).toBe(false)
    const texts = pageLines(result.pages[0]).map((line) => line.text)
    expect(texts).toContain('Cleared A. Cell B.')
    expect(texts).toContain('Control A. Control B.')
  })
})

describe('engine docx row table property exceptions', () => {
  it('handles supported .docx row table property exceptions without a skipped-content notice', async () => {
    const result = await layoutDocument(
      loadFixture('row-table-property-exceptions.docx'),
      loadFonts(),
    )
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const lines = result.pages[0].shapes.flatMap((shape) => (shape.kind === 'line' ? [shape] : []))
    expect(lines.filter((line) => line.color === '#0000ff')).toHaveLength(4)
    expect(lines.filter((line) => line.color === '#7030a0')).toHaveLength(1)
    expect(lines.filter((line) => line.color === '#ed7d31')).toHaveLength(2)
    const texts = pageLines(result.pages[0]).map((line) => line.text)
    expect(texts).toContain('Base one. Base two.')
    expect(texts).toContain('Except one. Except two.')
    expect(texts).toContain('Last one. Last two.')
  })
})

describe('engine docx line numbering', () => {
  it('handles supported .docx line numbering without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('line-numbering.docx'), loadFonts())
    expect(result.pages).toHaveLength(2)
    expect(result.notices).toEqual([])
    const first = result.pages[0].fragments.filter(
      (fragment) => fragment.text === '2' || fragment.text === '4',
    )
    expect(first.map((fragment) => fragment.text)).toEqual(['2', '4'])
    expect(Math.abs(first[0].xPt - 30.55)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(first[0].baselinePt - 82.7)).toBeLessThanOrEqual(0.5)
    expect(
      result.pages[1].fragments.some(
        (fragment) => fragment.text === '6' && Math.abs(fragment.baselinePt - 82.7) <= 0.5,
      ),
    ).toBe(true)
    const restarted = await layoutDocument(loadFixture('line-numbering-new-page.docx'), loadFonts())
    expect(restarted.pages).toHaveLength(2)
    expect(restarted.notices).toEqual([])
    expect(
      restarted.pages[1].fragments.some(
        (fragment) => fragment.text === '2' && Math.abs(fragment.baselinePt - 96.15) <= 0.5,
      ),
    ).toBe(true)
  })
})

describe('engine docx suppressed line numbers', () => {
  it('handles supported .docx suppressed line numbers without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('suppress-line-numbers.docx'), loadFonts())
    expect(result.pages).toHaveLength(2)
    expect(result.notices).toEqual([])
    const pageOneNumbers = result.pages[0].fragments.filter((fragment) =>
      /^[0-9]+$/.test(fragment.text),
    )
    expect(pageOneNumbers.map((fragment) => fragment.text)).toEqual(['1', '2'])
    expect(Math.abs(pageOneNumbers[0].xPt - 48.55)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(pageOneNumbers[0].baselinePt - 82.7)).toBeLessThanOrEqual(0.5)
    const pageTwoNumbers = result.pages[1].fragments.filter((fragment) =>
      /^[0-9]+$/.test(fragment.text),
    )
    expect(pageTwoNumbers.map((fragment) => fragment.text)).toEqual(['3'])
    expect(Math.abs(pageTwoNumbers[0].baselinePt - 96.15)).toBeLessThanOrEqual(0.5)
  })
})

describe('engine docx theme fonts', () => {
  it('handles supported .docx theme fonts without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('theme-fonts.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    expect(result.pages[0].fragments.map((fragment) => fragment.fontFamily)).toEqual([
      'Carlito',
      'Calibri',
      'Calibri',
      'Carlito',
    ])
    expect(result.pages[0].fragments.map((fragment) => fragment.text)).toEqual([
      'Default theme major.',
      'Minor theme style.',
      'Direct minor theme.',
      'Explicit major font.',
    ])
    expect(Math.abs(result.pages[0].fragments[0].xPt - 72.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(result.pages[0].fragments[3].baselinePt - 123.05)).toBeLessThanOrEqual(0.5)
  })
})

describe('engine docx zero and circled page numbers', () => {
  it('handles supported .docx zero and circled page numbers without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('page-number-zero-circle.docx'), loadFonts())
    expect(result.pages).toHaveLength(2)
    expect(result.notices).toEqual([])
    const lines = result.pages.map((page) => pageLines(page).map((line) => line.text))
    expect(lines[0]).toEqual(['Header page 01', 'Section one body.', 'Footer page 01'])
    expect(lines[1]).toEqual(['Header page \u246a', 'Section two body.', 'Footer page \u246a'])
  })
})

describe('engine docx automatic run color clearing', () => {
  it('handles supported .docx automatic run color clears without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('auto-color-clearing.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    expect(result.pages[0].fragments.map((fragment) => fragment.color)).toEqual([
      '#ff0000',
      undefined,
      '#000000',
    ])
  })
})

describe('engine docx picture flips', () => {
  it('handles supported .docx picture flips without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('picture-flips.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const images = result.pages[0].images
    const imageOf = (alt: string) => images.find((image) => image.alt === alt)!
    expect(imageOf('Inline flip horizontal')).toMatchObject({ flipH: true })
    expect(imageOf('Inline flip vertical')).toMatchObject({ flipV: true })
    expect(imageOf('Inline flip both')).toMatchObject({ flipH: true, flipV: true })
    expect(imageOf('Anchored flip horizontal')).toMatchObject({ flipH: true })
    expect(imageOf('Header flip vertical')).toMatchObject({ flipV: true })
    expect(imageOf('Footer flip horizontal')).toMatchObject({ flipH: true })
    const plain = imageOf('Inline unflipped')
    expect(plain.flipH).toBeUndefined()
    expect(plain.flipV).toBeUndefined()
    expect(Math.abs(imageOf('Anchored flip horizontal').xPt - 72.0)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(imageOf('Header flip vertical').topPt - 35.35)).toBeLessThanOrEqual(0.5)
  })
})

describe('engine docx character indent aliases', () => {
  it('handles supported .docx character indent aliases without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('character-indent-aliases.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const lines = pageLines(result.pages[0])
    const at = (prefix: string) => lines.find((line) => line.text.startsWith(prefix))!
    expect(Math.abs(at('Start alias ').xPt - 83.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('Start two ').xPt - 94.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('End alias ').xPt - 72.1)).toBeLessThanOrEqual(0.5)
    expect(at('End alias ').text.split(' ').length).toBe(83)
    expect(Math.abs(at('Left control ').xPt - 83.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('Right control ').xPt - 72.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('Start explicit ').xPt - 94.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('End explicit ').xPt - 72.1)).toBeLessThanOrEqual(0.5)
  })
})

describe('engine docx list enclosed circle format', () => {
  it('handles supported .docx decimalEnclosedCircle lists without a skipped-content notice', async () => {
    const result = await layoutDocument(
      loadFixture('list-enclosed-circle-format.docx'),
      loadFonts(),
    )
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const lines = pageLines(result.pages[0])
    const at = (text: string) => lines.find((line) => line.text === text)!
    expect(Math.abs(at('\u2460. Circle item one.').xPt - 90.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('\u2462. Circle item three.').baselinePt - 164.4)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('\u2472. High item nineteen.').baselinePt - 216.4)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('\u3251. High item twenty-one.').baselinePt - 268.4)).toBeLessThanOrEqual(
      0.5,
    )
    expect(Math.abs(at('\u3252. High item twenty-two.').baselinePt - 294.4)).toBeLessThanOrEqual(
      0.5,
    )
  })
})

describe('engine docx widow control', () => {
  it('handles supported .docx widow control without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('widow-control.docx'), loadFonts())
    expect(result.pages).toHaveLength(6)
    expect(result.notices).toEqual([])
    const pageCounts = result.pages.map((page) => pageLines(page).length)
    expect(pageCounts).toEqual([5, 5, 6, 4, 5, 5])
    const pages = result.pages.map((page) => pageLines(page))
    expect(Math.abs(pages[1][0].baselinePt - 52.0)).toBeLessThanOrEqual(0.5)
    expect(pages[1][4].text).toBe('Default after target.')
    expect(pages[2][5].text.startsWith('Target ')).toBe(true)
    expect(Math.abs(pages[2][5].baselinePt - 152.0)).toBeLessThanOrEqual(0.5)
    expect(pages[3][0].text.startsWith('word ')).toBe(true)
    expect(pages[5][4].text).toBe('On after target.')
  })
})

describe('engine docx list zero formats', () => {
  it('handles supported .docx decimal-zero and none lists without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('list-zero-formats.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const lines = pageLines(result.pages[0])
    const at = (text: string) => lines.find((line) => line.text === text)!
    expect(Math.abs(at('01. Zero item one.').xPt - 90.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('02. Zero item two.').baselinePt - 127.7)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('10. Override ten.').baselinePt - 375.2)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('. None dot one.').xPt - 90.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('None bare two.').baselinePt - 262.7)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('Note : None label one.').baselinePt - 285.2)).toBeLessThanOrEqual(0.5)
  })
})

describe('engine docx table border aliases', () => {
  it('handles supported .docx table border aliases without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('table-border-aliases.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const lineShapes = result.pages[0].shapes.flatMap((shape) =>
      shape.kind === 'line' ? [shape] : [],
    )
    expect(lineShapes.filter((shape) => shape.color === '#0000ff')).toHaveLength(4)
    expect(lineShapes.filter((shape) => shape.color === '#ff8800')).toHaveLength(4)
    expect(lineShapes.filter((shape) => shape.color === '#00aa00')).toHaveLength(2)
    expect(lineShapes.filter((shape) => shape.color === '#ff0000')).toHaveLength(0)
    expect(
      lineShapes.some((shape) => shape.color === '#0000ff' && Math.abs(shape.x1Pt - 71.25) <= 0.5),
    ).toBe(true)
    expect(
      lineShapes.some((shape) => shape.color === '#ff8800' && Math.abs(shape.x1Pt - 221.25) <= 0.5),
    ).toBe(true)
    const lines = pageLines(result.pages[0]).map((line) => line.text)
    expect(lines).toContain('Alias table A. Alias table B.')
    expect(lines).toContain('Combined cell A. Cell D.')
  })
})

describe('engine docx line-unit spacing', () => {
  it('handles supported .docx line-unit paragraph spacing without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('line-unit-spacing.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const lines = pageLines(result.pages[0])
    const at = (text: string) => lines.find((line) => line.text === text)!
    expect(Math.abs(at('Header before lines.').baselinePt - 71.55)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('Following after lines 100.').baselinePt - 123.9)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('Following after lines 200.').baselinePt - 200.25)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('Explicit before wins.').baselinePt - 312.6)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('Following explicit after.').baselinePt - 400.95)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('Cell line two.').baselinePt - 439.85)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('Footer second.').baselinePt - 753.85)).toBeLessThanOrEqual(0.5)
  })
})

describe('engine docx character hanging indents', () => {
  it('handles supported .docx character-unit hanging indents without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('character-hanging-indents.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const lines = pageLines(result.pages[0])
    const at = (prefix: string) => lines.find((line) => line.text.startsWith(prefix))!
    expect(Math.abs(at('Twip left ').xPt - 72.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('Two chars ').xPt - 72.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('Char base two ').xPt - 83.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('Cell ').xPt - 88.5)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('Header ').xPt - 83.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('Footer ').xPt - 83.1)).toBeLessThanOrEqual(0.5)
    expect(lines.some((line) => Math.abs(line.baselinePt - 105.55) <= 0.5)).toBe(true)
    expect(lines.some((line) => Math.abs(line.baselinePt - 268.05) <= 0.5)).toBe(true)
  })
})

describe('engine docx character scaling', () => {
  it('handles supported .docx character scaling without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('run-character-scaling.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments.find((fragment) => fragment.text === 'Expanded')).toMatchObject({
      characterScale: 2,
      bold: true,
    })
    expect(fragments.find((fragment) => fragment.text === 'Condensed')).toMatchObject({
      characterScale: 0.5,
      color: '#c00000',
    })
    expect(fragments.find((fragment) => fragment.text === 'Scaled head')).toMatchObject({
      characterScale: 1.5,
    })
    expect(fragments.find((fragment) => fragment.text === 'Scaled cell')).toMatchObject({
      characterScale: 2,
    })
    expect(fragments.find((fragment) => fragment.text === 'Scaled foot')).toMatchObject({
      characterScale: 0.75,
    })
    const lines = pageLines(result.pages[0]).map((line) => line.text)
    expect(lines).toContain('Body: Expanded plain Condensed.')
    expect(lines).toContain('Expanded scaled text wraps across several lines')
    expect(lines).toContain('with double horizontal advance on every glyph so')
    expect(lines).toContain('the line breaks match the reference layout positions')
    expect(lines).toContain('and spacing.')
  })
})

describe('engine docx character spacing', () => {
  it('draws supported .docx character spacing without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('run-character-spacing.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments.find((fragment) => fragment.text === 'Expanded')).toMatchObject({
      letterSpacingPt: 1,
      bold: true,
    })
    expect(fragments.find((fragment) => fragment.text === 'Condensed')).toMatchObject({
      letterSpacingPt: -0.5,
      color: '#c00000',
    })
    expect(fragments.find((fragment) => fragment.text === 'Spaced head')).toMatchObject({
      letterSpacingPt: 1,
    })
    expect(fragments.find((fragment) => fragment.text === 'Spaced cell')).toMatchObject({
      letterSpacingPt: 1,
    })
    expect(fragments.find((fragment) => fragment.text === 'Spaced foot')).toMatchObject({
      letterSpacingPt: 1,
    })
    const lines = pageLines(result.pages[0]).map((line) => line.text)
    expect(lines).toContain('Body: Expanded plain Condensed.')
    expect(lines).toContain(
      'Expanded spaced text wraps across several lines with extra advance between every',
    )
    expect(lines).toContain(
      'character so the line breaks match the reference layout positions and spacing.',
    )
  })
})

describe('engine docx underline styles', () => {
  it('draws supported .docx styled underlines without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('underline-styles.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments.find((fragment) => fragment.text === 'Dotted')).toMatchObject({
      underline: true,
      underlineStyle: 'dotted',
    })
    expect(fragments.find((fragment) => fragment.text === 'Dashed')).toMatchObject({
      underline: true,
      underlineStyle: 'dashed',
    })
    expect(fragments.find((fragment) => fragment.text === 'Wavy')).toMatchObject({
      underline: true,
      underlineStyle: 'wavy',
    })
    expect(fragments.find((fragment) => fragment.text === 'Bold red')).toMatchObject({
      underline: true,
      underlineStyle: 'dashed',
      bold: true,
      color: '#c00000',
    })
    expect(fragments.find((fragment) => fragment.text === 'Wavy cell')).toMatchObject({
      underline: true,
      underlineStyle: 'wavy',
    })
    expect(fragments.find((fragment) => fragment.text === 'Wavy head')).toMatchObject({
      underline: true,
      underlineStyle: 'wavy',
    })
    expect(fragments.find((fragment) => fragment.text === 'Dashed foot')).toMatchObject({
      underline: true,
      underlineStyle: 'dashed',
    })
  })
})

describe('engine docx double strikethrough', () => {
  it('draws supported .docx double strike-through without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('double-strikethrough.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments.find((fragment) => fragment.text === 'Double body')).toMatchObject({
      strike: true,
      strikeStyle: 'double',
    })
    expect(fragments.find((fragment) => fragment.text === 'Single strike')).toMatchObject({
      strike: true,
    })
    expect(
      fragments.find((fragment) => fragment.text === 'Single strike')?.strikeStyle,
    ).toBeUndefined()
    expect(fragments.find((fragment) => fragment.text === 'Double cell')).toMatchObject({
      strike: true,
      strikeStyle: 'double',
    })
    expect(fragments.find((fragment) => fragment.text === 'Double header')).toMatchObject({
      strike: true,
      strikeStyle: 'double',
    })
    expect(fragments.find((fragment) => fragment.text === 'Double footer')).toMatchObject({
      strike: true,
      strikeStyle: 'double',
    })
  })
})

describe('engine docx double underlines', () => {
  it('draws supported .docx double underlines without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('double-underlines.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments.find((fragment) => fragment.text === 'Double body')).toMatchObject({
      underline: true,
      underlineStyle: 'double',
    })
    expect(fragments.find((fragment) => fragment.text === 'Single line')).toMatchObject({
      underline: true,
    })
    expect(
      fragments.find((fragment) => fragment.text === 'Single line')?.underlineStyle,
    ).toBeUndefined()
    expect(fragments.find((fragment) => fragment.text === 'Double cell')).toMatchObject({
      underline: true,
      underlineStyle: 'double',
    })
    expect(fragments.find((fragment) => fragment.text === 'Double header')).toMatchObject({
      underline: true,
      underlineStyle: 'double',
    })
    expect(fragments.find((fragment) => fragment.text === 'Double footer')).toMatchObject({
      underline: true,
      underlineStyle: 'double',
    })
  })
})

describe('engine docx all-caps runs', () => {
  it('draws supported .docx all-caps runs without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('run-caps.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const lines = pageLines(result.pages[0]).map((line) => line.text)
    expect(lines).toContain('Header: HEADER MIXED.')
    expect(lines).toContain('Body: MIXED CASE BODY plain ITALIC CAPPED TEXT.')
    expect(lines).toContain(
      'CAPPED TEXT WRAPS ACROSS SEVERAL LINES WITH UPPERCASE GLYPH ADVANCES SO THE LINE BREAKS',
    )
    expect(lines).toContain('MATCH THE REFERENCE LAYOUT POSITIONS AND SPACING.')
    expect(lines).toContain('Cell: CAPPED CELL.')
    expect(lines).toContain('Footer: FOOTER MIXED.')
    const fragments = result.pages[0].fragments
    expect(fragments.find((fragment) => fragment.text === 'MIXED CASE BODY')).toMatchObject({
      bold: true,
      italic: false,
    })
    expect(fragments.find((fragment) => fragment.text === 'ITALIC CAPPED TEXT')).toMatchObject({
      bold: false,
      italic: true,
    })
  })
})

describe('engine docx run shading', () => {
  it('draws supported .docx run shading without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('run-shading.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments.find((fragment) => fragment.text === 'Cream body')).toMatchObject({
      highlight: '#fff2cc',
    })
    expect(fragments.find((fragment) => fragment.text === 'Blue body')).toMatchObject({
      highlight: '#d9e2f3',
    })
    expect(fragments.find((fragment) => fragment.text === 'Green cell')).toMatchObject({
      highlight: '#e2efda',
    })
    expect(fragments.find((fragment) => fragment.text === 'Peach head')).toMatchObject({
      highlight: '#fce4d6',
    })
    expect(fragments.find((fragment) => fragment.text === 'Lavender foot')).toMatchObject({
      highlight: '#ede7f6',
    })
    expect(fragments.find((fragment) => fragment.text === 'Body: ')?.highlight).toBeUndefined()
  })
})

describe('engine docx run highlights', () => {
  it('draws supported .docx highlights without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('run-highlights.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments.find((fragment) => fragment.text === 'Yellow body')).toMatchObject({
      highlight: '#ffff00',
    })
    expect(fragments.find((fragment) => fragment.text === 'Green body')).toMatchObject({
      highlight: '#00ff00',
    })
    expect(fragments.find((fragment) => fragment.text === 'Cyan cell')).toMatchObject({
      highlight: '#00ffff',
    })
    expect(fragments.find((fragment) => fragment.text === 'Magenta head')).toMatchObject({
      highlight: '#ff00ff',
    })
    expect(fragments.find((fragment) => fragment.text === 'Blue foot')).toMatchObject({
      highlight: '#0000ff',
    })
    expect(fragments.find((fragment) => fragment.text === 'Body: ')?.highlight).toBeUndefined()
  })
})

describe('engine docx text page number formats', () => {
  it('draws supported .docx text-format page numbers without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('page-number-text-formats.docx'), loadFonts())
    expect(result.pages).toHaveLength(5)
    expect(result.notices).toEqual([])
    const headerFooter = result.pages.map((page) => {
      const lines = pageLines(page)
      return [lines[0].text, lines[lines.length - 1].text]
    })
    expect(headerFooter).toEqual([
      ['Header - Page 5th', 'Footer - Page 5th'],
      ['Header - Page Six', 'Footer - Page Six'],
      ['Header - Page Seven', 'Footer - Page Seven'],
      ['Header - Page Fifth', 'Footer - Page Fifth'],
      ['Header - Page Sixth', 'Footer - Page Sixth'],
    ])
  })
})

describe('engine docx inherited tab stops', () => {
  it('draws supported .docx inherited tab stops without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('inherited-tab-stops.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    const at = (text: string) => fragments.find((fragment) => fragment.text === text)?.xPt ?? -1
    expect(at('A')).toBeCloseTo(72, 0)
    expect(at('B')).toBeCloseTo(216.1, 0)
    expect(at('C')).toBeCloseTo(288.1, 0)
    expect(at('D')).toBeCloseTo(72, 0)
    expect(at('E')).toBeCloseTo(288.1, 0)
    expect(at('F')).toBeCloseTo(320.25, 0)
    expect(at('G')).toBeCloseTo(72, 0)
    expect(at('H')).toBeCloseTo(216.1, 0)
    expect(at('I')).toBeCloseTo(249.35, 0)
    const text = pageLines(result.pages[0]).map((line) => line.text)
    expect(text).toContain('A B C')
    expect(text).toContain('D E F')
    expect(text).toContain('G H I')
  })
})

describe('engine docx list text formats', () => {
  it('draws supported .docx text-format list markers without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('list-text-formats.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const text = pageLines(result.pages[0]).map((line) => line.text)
    expect(text).toContain('1st First ordinal item')
    expect(text).toContain('11th Eleventh ordinal item')
    expect(text).toContain('21st Twenty-first ordinal item')
    expect(text).toContain(
      '101st One hundred first ordinal item with enough words to wrap onto a second line at the',
    )
    expect(text).toContain('stored list text indent.')
    expect(text).toContain('One One cardinal item')
    expect(text).toContain('Twenty-one Twenty-one cardinal item')
    expect(text).toContain('One hundred one One hundred one cardinal item')
    expect(text).toContain('First First word item')
    expect(text).toContain('Twenty-first Twenty-first word item')
    expect(text).toContain('One hundredth One hundredth word item')
    expect(text).toContain('After text-format lists.')
  })
})

describe('engine docx bar tab stops', () => {
  it('draws supported .docx bar tab stops without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('bar-tab-stops.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(
      fragments.find((fragment) => fragment.text === 'value at the bar stop.')?.xPt,
    ).toBeCloseTo(216.1, 0)
    expect(fragments.find((fragment) => fragment.text === 'middle')?.xPt).toBeCloseTo(216.1, 0)
    expect(fragments.find((fragment) => fragment.text === 'end')?.xPt).toBeCloseTo(288.1, 0)
    const text = pageLines(result.pages[0]).map((line) => line.text)
    expect(text).toContain('Bar: value at the bar stop.')
    expect(text).toContain('Bar then left: middle end')
  })
})

describe('engine docx underline colours', () => {
  it('draws supported .docx coloured underlines without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('underline-colors.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments.find((fragment) => fragment.text === 'Red underline')).toMatchObject({
      underline: true,
      underlineColor: '#ff0000',
    })
    expect(fragments.find((fragment) => fragment.text === 'Green underline')).toMatchObject({
      underline: true,
      underlineColor: '#00b050',
    })
    expect(fragments.find((fragment) => fragment.text === 'Double blue')).toMatchObject({
      underline: true,
      underlineStyle: 'double',
      underlineColor: '#0000ff',
    })
    expect(fragments.find((fragment) => fragment.text === 'Dotted teal')).toMatchObject({
      underlineStyle: 'dotted',
      underlineColor: '#008080',
    })
    expect(fragments.find((fragment) => fragment.text === 'Dashed orange')).toMatchObject({
      underlineStyle: 'dashed',
      underlineColor: '#ed7d31',
    })
    expect(fragments.find((fragment) => fragment.text === 'Wavy purple')).toMatchObject({
      underlineStyle: 'wavy',
      underlineColor: '#7030a0',
    })
    expect(fragments.find((fragment) => fragment.text === 'Bold red')).toMatchObject({
      bold: true,
      underlineColor: '#ff0000',
    })
    expect(fragments.find((fragment) => fragment.text === 'Italic blue')).toMatchObject({
      italic: true,
      color: '#0000ff',
      underlineColor: '#00b050',
    })
    expect(fragments.find((fragment) => fragment.text === 'Highlight yellow')).toMatchObject({
      highlight: '#ffff00',
      underlineColor: '#ff0000',
    })
    expect(fragments.find((fragment) => fragment.text === 'Cyan cell')).toMatchObject({
      underlineColor: '#00b0f0',
    })
    expect(fragments.find((fragment) => fragment.text === 'Magenta head')).toMatchObject({
      underlineColor: '#ff00ff',
    })
    expect(fragments.find((fragment) => fragment.text === 'Orange foot')).toMatchObject({
      underlineColor: '#ed7d31',
    })
  })
})

describe('engine docx superscript and subscript', () => {
  it('draws supported .docx superscript and subscript runs without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('superscript-subscript.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    const superscripts = fragments.filter((fragment) => fragment.verticalAlign === 'superscript')
    const subscripts = fragments.filter((fragment) => fragment.verticalAlign === 'subscript')
    expect(superscripts).toHaveLength(6)
    expect(subscripts).toHaveLength(6)
    expect(fragments.find((fragment) => fragment.text === 'Bold red')).toMatchObject({
      fontSizePt: 6.4,
      bold: true,
      color: '#c00000',
      verticalAlign: 'superscript',
    })
    expect(fragments.find((fragment) => fragment.text === 'Italic hi')).toMatchObject({
      fontSizePt: 6.4,
      italic: true,
      highlight: '#ffff00',
      verticalAlign: 'subscript',
    })
    const largeSup = fragments.find(
      (fragment) => fragment.text === '2' && fragment.fontSizePt === 9.3,
    )
    expect(largeSup).toMatchObject({
      verticalAlign: 'superscript',
      baselineShiftPt: -6.55,
    })
    const largeSub = fragments.find((fragment) => fragment.text === 'n')
    expect(largeSub?.fontSizePt).toBe(9.3)
    expect(largeSub?.verticalAlign).toBe('subscript')
    expect(superscripts.every((fragment) => (fragment.verticalOffsetPt ?? 0) < 0)).toBe(true)
    expect(subscripts.every((fragment) => (fragment.verticalOffsetPt ?? 0) > 0)).toBe(true)
  })
})

describe('engine docx cell and story tracked moves', () => {
  it('draws supported .docx table and story tracked moves without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('tracked-moves-stories.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    for (const text of ['Cell from', 'Header from', 'Footer from']) {
      expect(fragments.find((fragment) => fragment.text === text)).toMatchObject({
        color: '#008000',
        strike: true,
        strikeStyle: 'double',
        underline: false,
      })
    }
    for (const text of ['Cell to', 'Header to', 'Footer to']) {
      expect(fragments.find((fragment) => fragment.text === text)).toMatchObject({
        color: '#008000',
        underline: true,
        underlineStyle: 'double',
        strike: false,
      })
    }
  })
})

describe('engine docx table cell content controls', () => {
  it('handles supported .docx table cell content controls without a skipped-content notice', async () => {
    const result = await layoutDocument(
      loadFixture('table-cell-content-controls.docx'),
      loadFonts(),
    )
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const texts = result.pages[0].fragments.map((fragment) => fragment.text)
    for (const expected of [
      'Before cell controls.',
      'Row one A.',
      'Row one B.',
      'Controlled cell A.',
      'Cell B.',
      'Controlled cell B.',
      'Nested controlled A.',
      'Cell D.',
      'After cell controls.',
    ]) {
      expect(texts).toContain(expected)
    }
  })
})

describe('engine docx block customXml wrappers', () => {
  it('handles supported .docx block customXml wrappers without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('block-customxml-wrappers.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const texts = result.pages[0].fragments.map((fragment) => fragment.text)
    for (const expected of [
      'Head: wrapped header.',
      'Body wrapped paragraph.',
      'Nested wrapped paragraph.',
      'Wrapped row A.',
      'Wrapped row B.',
      'Wrapped cell A.',
      'Cell B.',
      'Wrapped cell text.',
      'Table wrapped in custom xml.',
      'Foot: wrapped footer.',
    ]) {
      expect(texts).toContain(expected)
    }
  })
})

describe('engine docx cell margin aliases', () => {
  it('handles supported .docx cell margin aliases without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('cell-margin-aliases.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const at = (text: string) =>
      result.pages[0].fragments.find((fragment) => fragment.text === text)!
    expect(Math.abs(at('Start end margins.').xPt - 97.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('Left right margins.').xPt - 97.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('Table start end.').xPt - 102.1)).toBeLessThanOrEqual(0.5)
  })
})

describe('engine docx inline wrapper elements', () => {
  it('handles supported .docx inline wrappers without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('inline-wrapper-elements.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const texts = result.pages[0].fragments.map((fragment) => fragment.text)
    for (const expected of [
      'Head: head smart',
      'Inline: smart text and custom text after.',
      'Cell: cell smart cell custom',
      'Foot: foot custom',
    ]) {
      expect(texts).toContain(expected)
    }
  })
})

describe('engine docx table row content controls', () => {
  it('handles supported .docx table row content controls without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('table-row-content-controls.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const texts = result.pages[0].fragments.map((fragment) => fragment.text)
    for (const expected of [
      'Row one A',
      'Row one B',
      'Row two A',
      'Row two B',
      'Row three A',
      'Row three B',
    ]) {
      expect(texts).toContain(expected)
    }
  })
})

describe('engine docx content controls', () => {
  it('handles supported .docx content controls without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('content-controls.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const texts = result.pages[0].fragments.map((fragment) => fragment.text)
    for (const expected of [
      'Header controlled paragraph.',
      'Body controlled paragraph.',
      'Inline: inside control after.',
      'Cell controlled paragraph.',
      'Footer controlled paragraph.',
    ]) {
      expect(texts).toContain(expected)
    }
  })
})

describe('engine docx character right indents', () => {
  it('handles supported .docx character right indents without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('character-right-indents.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments).toHaveLength(14)
    const rightEdge = (minBaseline: number, maxBaseline: number) =>
      Math.max(
        ...fragments
          .filter(
            (fragment) => fragment.baselinePt >= minBaseline && fragment.baselinePt <= maxBaseline,
          )
          .map((fragment) => fragment.xPt + fragment.widthPt),
      )
    expect(rightEdge(104, 135)).toBeGreaterThan(490)
    expect(rightEdge(104, 135)).toBeLessThanOrEqual(518.5)
    expect(rightEdge(155, 187)).toBeLessThanOrEqual(490.5)
    expect(rightEdge(207, 238)).toBeGreaterThan(490)
    expect(rightEdge(258, 290)).toBeGreaterThan(490)
    expect(rightEdge(258, 290)).toBeLessThanOrEqual(518.5)
  })
})

describe('engine docx list label suffix justification', () => {
  it('handles supported .docx list suffix justification without a skipped-content notice', async () => {
    const result = await layoutDocument(
      loadFixture('list-label-suffix-justification.docx'),
      loadFonts(),
    )
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    const at = (text: string) => fragments.find((fragment) => fragment.text === text)!
    expect(Math.abs(at('1. Center space marker.').xPt - 102.7)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('1. Right space marker.').xPt - 97.3)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('1.Center nothing marker.').xPt - 103.95)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('1.Right nothing marker.').xPt - 99.75)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('1. Left space marker.').xPt - 108.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('1.Left nothing marker.').xPt - 108.1)).toBeLessThanOrEqual(0.5)
  })
})

describe('engine docx character indent units', () => {
  it('handles supported .docx character indents without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('character-indent-units.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    const at = (text: string) => fragments.find((fragment) => fragment.text === text)!
    expect(Math.abs(at('First line chars text.').xPt - 94.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('Left chars text.').xPt - 94.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('Styled chars indent.').xPt - 94.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('Twip first line text.').xPt - 94.1)).toBeLessThanOrEqual(0.5)
    const wrapped = fragments.find((fragment) => fragment.text.startsWith('wrap '))!
    expect(Math.abs(wrapped.xPt - 72.1)).toBeLessThanOrEqual(0.5)
  })
})

describe('engine docx table grid offsets', () => {
  it('handles supported .docx table grid offsets without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('table-grid-offsets.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    const fragment = (text: string) => fragments.find((item) => item.text === text)!
    expect(Math.abs(fragment('Row one A').xPt - 77.5)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(fragment('Row one B').xPt - 177.5)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(fragment('Row two C').xPt - 177.5)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(fragment('Row three D').xPt - 77.5)).toBeLessThanOrEqual(0.5)
  })
})

describe('engine docx list label justification', () => {
  it('handles supported .docx list label justification without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('list-label-justification.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    const markers = fragments.filter((fragment) => fragment.text === '1.')
    expect(markers).toHaveLength(3)
    const xAt = (baseline: number) =>
      markers.find((fragment) => Math.abs(fragment.baselinePt - baseline) <= 0.5)!.xPt
    expect(Math.abs(xAt(105.2) - 108.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(xAt(127.7) - 103.95)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(xAt(150.2) - 99.75)).toBeLessThanOrEqual(0.5)
    for (const baseline of [105.2, 127.7, 150.2]) {
      const body = fragments.find(
        (fragment) =>
          fragment.text.endsWith('marker text.') && Math.abs(fragment.baselinePt - baseline) <= 0.5,
      )!
      expect(Math.abs(body.xPt - 144.1)).toBeLessThanOrEqual(0.5)
    }
  })
})

describe('engine docx heavy underlines', () => {
  it('handles supported .docx heavy underlines without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('heavy-underlines.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    const heavy = fragments.filter((fragment) => fragment.underlineThickness === 'heavy')
    expect(heavy).toHaveLength(8)
    expect(fragments.find((fragment) => fragment.text === 'thick wording')).toMatchObject({
      underline: true,
      underlineThickness: 'heavy',
    })
    expect(fragments.find((fragment) => fragment.text === 'heavy dotted')).toMatchObject({
      underlineStyle: 'dotted',
      underlineThickness: 'heavy',
    })
    expect(fragments.find((fragment) => fragment.text === 'dotted')).toMatchObject({
      underlineStyle: 'dotted',
    })
    expect(
      fragments.find((fragment) => fragment.text === 'dotted')?.underlineThickness,
    ).toBeUndefined()
  })
})

describe('engine docx words underline', () => {
  it('handles supported .docx words underlines without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('words-underline.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    const wordRun = fragments.find((fragment) => fragment.text === 'one two three')!
    expect(wordRun).toMatchObject({
      underline: true,
      underlineWords: true,
      underlineColor: '#ff0000',
    })
    const singleRun = fragments.find((fragment) => fragment.text === 'plain underlined')!
    expect(singleRun.underline).toBe(true)
    expect(singleRun.underlineWords).toBeUndefined()
    expect(fragments.filter((fragment) => fragment.underlineWords)).toHaveLength(4)
  })
})

describe('engine docx distributed alignment', () => {
  it('handles supported .docx distributed alignment without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('distribute-alignment.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    const lastLine = (baseline: number) =>
      fragments.find(
        (fragment) =>
          fragment.text.startsWith('word ') && Math.abs(fragment.baselinePt - baseline) <= 0.5,
      )!
    const justified = lastLine(97.2)
    const distributed = lastLine(134.2)
    const justifiedRight = justified.xPt + justified.widthPt
    const distributedRight = distributed.xPt + distributed.widthPt
    expect(Math.abs(distributedRight - 540)).toBeLessThanOrEqual(1)
    expect(justifiedRight).toBeLessThan(400)
    expect(distributedRight - justifiedRight).toBeGreaterThan(100)
  })
})

describe('engine docx keep-next table groups', () => {
  it('handles supported .docx keep-next table groups without a skipped-content notice', async () => {
    const single = await layoutDocument(loadFixture('keep-next-table.docx'), loadFonts())
    expect(single.pages).toHaveLength(2)
    expect(single.notices).toEqual([])
    expect(single.pages[1].fragments.map((fragment) => fragment.text)).toEqual([
      'Heading final keeps next.',
      'Table cell.',
      'After table.',
    ])
    const chain = await layoutDocument(loadFixture('keep-next-table-chain.docx'), loadFonts())
    expect(chain.pages).toHaveLength(2)
    expect(chain.notices).toEqual([])
    expect(chain.pages[1].fragments.map((fragment) => fragment.text)).toEqual([
      'Heading 1 keeps next.',
      'Heading final keeps next.',
      'Table cell.',
      'After table.',
    ])
  })
})

describe('engine docx page gutters', () => {
  it('handles supported .docx page gutters without a skipped-content notice', async () => {
    const left = await layoutDocument(loadFixture('gutter-left.docx'), loadFonts())
    expect(left.pages).toHaveLength(1)
    expect(left.notices).toEqual([])
    const leftFragment = (text: string) =>
      left.pages[0].fragments.find((fragment) => fragment.text === text)!
    expect(Math.abs(leftFragment('Header text.').xPt - 108.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftFragment('Body before table.').xPt - 108.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftFragment('Cell text.').xPt - 113.5)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftFragment('Footer text.').xPt - 108.1)).toBeLessThanOrEqual(0.5)
    const top = await layoutDocument(loadFixture('gutter-top.docx'), loadFonts())
    expect(top.pages).toHaveLength(1)
    expect(top.notices).toEqual([])
    const topFragment = (text: string) =>
      top.pages[0].fragments.find((fragment) => fragment.text === text)!
    expect(Math.abs(topFragment('Header text.').baselinePt - 82.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(topFragment('Body before table.').baselinePt - 118.7)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(topFragment('Footer text.').baselinePt - 744.85)).toBeLessThanOrEqual(0.5)
  })
})

describe('engine docx text-offset page borders', () => {
  it('handles supported .docx text-offset page borders without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('page-border-text-offset.docx'), loadFonts())
    expect(result.pages).toHaveLength(2)
    expect(result.notices).toEqual([])
    const borderShapes = (pageIndex: number, color: string) =>
      result.pages[pageIndex].shapes.filter(
        (shape) => shape.kind === 'line' && shape.color === color,
      )
    expect(borderShapes(0, '#ff0000')).toHaveLength(4)
    expect(borderShapes(1, '#0000ff')).toHaveLength(4)
    for (const page of result.pages) {
      const texts = page.fragments.map((fragment) => fragment.text).join('')
      expect(texts.startsWith('First') || texts.startsWith('Second')).toBe(true)
    }
  })
})

describe('engine docx extended tab leaders', () => {
  it('handles supported .docx heavy and middle-dot leaders without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('extended-tab-leaders.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    const find = (prefix: string) =>
      fragments.find((fragment) => fragment.text.startsWith(prefix))?.text ?? ''
    expect(find('Body heavy')).toMatch(/^Body heavy_+$/)
    expect(find('Body middle')).toMatch(/^Body middle\u00b7+$/)
    expect(find('Cell heavy')).toMatch(/^Cell heavy_+$/)
    expect(find('Cell middle')).toMatch(/^Cell middle\u00b7+$/)
    expect(find('Header middle')).toMatch(/^Header middle\u00b7+$/)
    expect(find('Footer heavy')).toMatch(/^Footer heavy_+$/)
    expect(fragments.filter((fragment) => fragment.text === 'value')).toHaveLength(11)
  })
})

describe('engine docx contextual spacing', () => {
  it('handles supported .docx contextual spacing without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('contextual-spacing.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    const baseline = (text: string) =>
      fragments.find((fragment) => fragment.text === text)?.baselinePt ?? Number.NaN
    expect(
      Math.abs(baseline('Context before and after.') - baseline('Context after only.') - 14.5),
    ).toBeLessThanOrEqual(0.5)
    expect(
      Math.abs(baseline('Cell contextual two.') - baseline('Cell contextual one.') - 14.5),
    ).toBeLessThanOrEqual(0.5)
    expect(
      Math.abs(baseline('Footer contextual two.') - baseline('Footer contextual one.') - 14.5),
    ).toBeLessThanOrEqual(0.5)
    expect(baseline('Body normal two.') - baseline('Body normal one.')).toBeGreaterThan(25)
  })
})

describe('engine docx keep-with-next and keep-lines', () => {
  it('handles supported .docx keep flags without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('keep-with-next-and-lines.docx'), loadFonts())
    expect(result.pages).toHaveLength(4)
    expect(result.notices).toEqual([])
    const texts = result.pages.map((page) =>
      page.fragments.map((fragment) => fragment.text).join(''),
    )
    expect(texts[1].startsWith('Keep next heading.After keep next.')).toBe(true)
    expect(
      texts[2].startsWith('Chain one keeps next.Chain two keeps next.Chain three ends chain.'),
    ).toBe(true)
    expect(texts[3].startsWith('Keep lines paragraph ')).toBe(true)
    expect(texts[3]).toContain('Cleared keep lines.')
  })
})

describe('engine docx paragraph borders in cells and stories', () => {
  it('draws supported .docx cell and story paragraph borders without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('paragraph-borders-stories.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const count = (color: string, dash?: 'dashed' | 'dotted') =>
      result.pages[0].shapes.filter(
        (shape) => shape.kind === 'line' && shape.color === color && shape.dash === dash,
      )
    expect(count('#ff0000')).toHaveLength(4)
    expect(count('#00b050', 'dashed')).toHaveLength(4)
    expect(count('#0000ff', 'dotted')).toHaveLength(4)
  })
})

describe('engine docx styled page borders', () => {
  it('draws supported .docx styled page borders without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('page-border-styles.docx'), loadFonts())
    expect(result.pages).toHaveLength(3)
    expect(result.notices).toEqual([])
    expect(
      result.pages[0].shapes.filter(
        (shape) => shape.kind === 'line' && shape.color === '#ff0000' && shape.dash === 'dashed',
      ),
    ).toHaveLength(4)
    expect(
      result.pages[1].shapes.filter(
        (shape) => shape.kind === 'line' && shape.color === '#00b050' && shape.dash === 'dotted',
      ),
    ).toHaveLength(4)
    expect(
      result.pages[2].shapes.filter(
        (shape) => shape.kind === 'line' && shape.color === '#0000ff' && shape.dash === undefined,
      ),
    ).toHaveLength(8)
  })
})

describe('engine docx page borders', () => {
  it('draws supported .docx page borders without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('page-borders.docx'), loadFonts())
    expect(result.pages).toHaveLength(2)
    expect(result.notices).toEqual([])
    for (const page of result.pages) {
      const lines = page.shapes.filter(
        (shape) => shape.kind === 'line' && shape.color === '#ff0000',
      )
      expect(lines).toHaveLength(4)
    }
  })
})

describe('engine docx table indent', () => {
  it('draws supported .docx table indent without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('table-indent.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments.find((fragment) => fragment.text === 'Left indent.')?.xPt).toBeCloseTo(108, 0)
    expect(fragments.find((fragment) => fragment.text === 'Center indent.')?.xPt).toBeCloseTo(
      236.5,
      0,
    )
    expect(fragments.find((fragment) => fragment.text === 'Right indent.')?.xPt).toBeCloseTo(
      395.5,
      0,
    )
  })
})

describe('engine docx styled table borders', () => {
  it('draws supported .docx styled table borders without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('table-border-styles.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const lines = result.pages[0].shapes.filter((shape) => shape.kind === 'line')
    expect(lines.filter((line) => line.color === '#0000ff' && line.dash === 'dashed')).toHaveLength(
      4,
    )
    expect(lines.filter((line) => line.color === '#00b050' && line.dash === 'dotted')).toHaveLength(
      4,
    )
    expect(
      lines.filter((line) => line.color === '#ff8000' && line.dash === undefined),
    ).toHaveLength(8)
  })
})

describe('engine docx styled paragraph borders', () => {
  it('draws supported .docx styled paragraph borders without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('paragraph-border-styles.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const lines = result.pages[0].shapes.filter((shape) => shape.kind === 'line')
    expect(lines.filter((line) => line.color === '#0000ff' && line.dash === 'dashed')).toHaveLength(
      4,
    )
    expect(lines.filter((line) => line.color === '#00b050' && line.dash === 'dotted')).toHaveLength(
      4,
    )
    expect(
      lines.filter((line) => line.color === '#ff8000' && line.dash === undefined),
    ).toHaveLength(8)
  })
})

describe('engine docx paragraph borders', () => {
  it('draws supported .docx paragraph borders without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('paragraph-borders.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const lines = result.pages[0].shapes.filter((shape) => shape.kind === 'line')
    expect(lines.filter((line) => line.color === '#ff0000')).toHaveLength(4)
    expect(lines.filter((line) => line.color === '#0000ff')).toHaveLength(4)
    expect(lines.filter((line) => line.color === '#00b050')).toHaveLength(4)
  })
})

describe('engine docx paragraph border between', () => {
  it('handles supported .docx paragraph between borders without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('paragraph-border-between.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const lines = result.pages[0].shapes.flatMap((shape) => (shape.kind === 'line' ? [shape] : []))
    const red = lines.filter((line) => line.color === '#ff0000')
    expect(red).toHaveLength(4)
    expect(
      red.some(
        (line) =>
          Math.abs(line.y1Pt - line.y2Pt) < 0.01 &&
          Math.abs(line.y1Pt - 126.5) < 0.5 &&
          line.x1Pt < 80 &&
          line.x2Pt > 530,
      ),
    ).toBe(true)
    expect(
      red.some((line) => Math.abs(line.y1Pt - line.y2Pt) < 0.01 && Math.abs(line.y1Pt - 277) < 0.5),
    ).toBe(true)
    expect(
      red.some((line) => Math.abs(line.y1Pt - line.y2Pt) < 0.01 && Math.abs(line.y1Pt - 279) < 0.5),
    ).toBe(true)
    const fragments = result.pages[0].fragments.map((fragment) => fragment.text)
    expect(fragments).toContain('Between one.')
    expect(fragments).toContain('Between two.')
    expect(fragments).toContain('After paragraph between borders.')
  })
})

describe('engine docx paragraph shading', () => {
  it('draws supported .docx paragraph shading without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('paragraph-shading.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const shapes = result.pages[0].shapes.filter((shape) => shape.kind === 'rect')
    expect(shapes.map((shape) => shape.color)).toEqual([
      '#fff2cc',
      '#d9e2f3',
      '#e2efda',
      '#fce4d6',
      '#d9e2f3',
      '#ede7f6',
    ])
    expect(
      result.pages[0].fragments.some((fragment) => fragment.text === 'Callout: shaded paragraph.'),
    ).toBe(true)
  })
})

describe('engine docx small caps', () => {
  it('draws supported .docx small caps without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('small-caps.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments.find((fragment) => fragment.text === 'IXED')).toMatchObject({
      fontSizePt: 8.8,
      smallCaps: true,
    })
    expect(fragments.find((fragment) => fragment.text === 'M')).toMatchObject({
      fontSizePt: 11,
      smallCaps: true,
    })
    expect(fragments.find((fragment) => fragment.text === 'OLD')).toMatchObject({
      bold: true,
      fontSizePt: 8.8,
      smallCaps: true,
    })
    expect(fragments.find((fragment) => fragment.text === 'TALIC')).toMatchObject({
      italic: true,
      color: '#c00000',
      fontSizePt: 8.8,
      smallCaps: true,
    })
    expect(fragments.find((fragment) => fragment.text === 'IGHLIGHT')).toMatchObject({
      highlight: '#ffff00',
      fontSizePt: 8.8,
      smallCaps: true,
    })
    expect(fragments.find((fragment) => fragment.text === 'ELL')).toMatchObject({
      fontSizePt: 8.8,
      smallCaps: true,
    })
    expect(fragments.find((fragment) => fragment.text === 'MALL')).toMatchObject({
      fontSizePt: 8.8,
      smallCaps: true,
    })
    expect(fragments.find((fragment) => fragment.text === 'OOTER')).toMatchObject({
      fontSizePt: 8.8,
      smallCaps: true,
    })
  })
})

describe('engine docx text position', () => {
  it('draws supported .docx positioned runs without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('text-position.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments.find((fragment) => fragment.text === 'Raise3')?.fontSizePt).toBe(11)
    expect(fragments.find((fragment) => fragment.text === 'Raise3')?.verticalAlign).toBeUndefined()
    expect(fragments.find((fragment) => fragment.text === 'Raise3')?.baselineShiftPt).toBeLessThan(
      0,
    )
    expect(
      fragments.find((fragment) => fragment.text === 'Lower3')?.baselineShiftPt,
    ).toBeGreaterThan(0)
    expect(fragments.find((fragment) => fragment.text === 'Bold raise')).toMatchObject({
      bold: true,
      fontSizePt: 11,
    })
    expect(fragments.find((fragment) => fragment.text === 'Italic low')).toMatchObject({
      italic: true,
      color: '#0000ff',
      fontSizePt: 11,
    })
    expect(
      fragments.find((fragment) => fragment.text === 'Cell raise')?.baselineShiftPt,
    ).toBeLessThan(0)
    expect(
      fragments.find((fragment) => fragment.text === 'Raised head')?.baselineShiftPt,
    ).toBeLessThan(0)
    expect(
      fragments.find((fragment) => fragment.text === 'Lower foot')?.baselineShiftPt,
    ).toBeGreaterThan(0)
  })
})

describe('engine docx tracked moves', () => {
  it('draws supported .docx tracked moves without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('tracked-moves.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    for (const text of ['Alice from', 'Bob from']) {
      expect(fragments.find((fragment) => fragment.text === text)).toMatchObject({
        color: '#008000',
        strike: true,
        strikeStyle: 'double',
        underline: false,
      })
    }
    for (const text of ['Alice to', 'Bob to']) {
      expect(fragments.find((fragment) => fragment.text === text)).toMatchObject({
        color: '#008000',
        underline: true,
        underlineStyle: 'double',
        strike: false,
      })
    }
  })
})

describe('engine docx table and story tracked changes', () => {
  it('draws supported .docx table and story tracked changes without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('tracked-changes-stories.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments.find((fragment) => fragment.text === 'Cell insert')).toMatchObject({
      color: '#c69200',
      underline: true,
      strike: false,
    })
    expect(fragments.find((fragment) => fragment.text === 'Cell delete')).toMatchObject({
      color: '#0646a2',
      underline: false,
      strike: true,
    })
    expect(fragments.find((fragment) => fragment.text === 'Header insert')).toMatchObject({
      color: '#c69200',
      underline: true,
    })
    expect(fragments.find((fragment) => fragment.text === 'Header delete')).toMatchObject({
      color: '#0646a2',
      strike: true,
    })
    expect(fragments.find((fragment) => fragment.text === 'Footer insert')).toMatchObject({
      color: '#0646a2',
      underline: true,
    })
    expect(fragments.find((fragment) => fragment.text === 'Footer delete')).toMatchObject({
      color: '#c69200',
      strike: true,
    })
  })
})

describe('engine docx tracked changes', () => {
  it('draws supported .docx tracked insertions and deletions without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('tracked-changes.docx'), loadFonts())
    expect(result.pages).toHaveLength(1)
    expect(result.notices).toEqual([])
    const fragments = result.pages[0].fragments
    expect(fragments.map((fragment) => fragment.text).join('')).toContain(
      'Start AliceInsert mid AliceDelete then BobInsert end BobDelete.',
    )
    expect(fragments.find((fragment) => fragment.text === 'AliceInsert')).toMatchObject({
      color: '#c69200',
      underline: true,
      strike: false,
      bold: true,
    })
    expect(fragments.find((fragment) => fragment.text === 'AliceDelete')).toMatchObject({
      color: '#c69200',
      underline: false,
      strike: true,
      italic: true,
    })
    expect(fragments.find((fragment) => fragment.text === 'BobInsert')).toMatchObject({
      color: '#0646a2',
      underline: true,
      strike: false,
    })
    expect(fragments.find((fragment) => fragment.text === 'BobDelete')).toMatchObject({
      color: '#0646a2',
      underline: false,
      strike: true,
    })
  })
})

describe('engine docx vertically merged split rows', () => {
  it('draws supported .docx vertically merged split rows without a skipped-content notice', async () => {
    const result = await layoutDocument(
      loadFixture('vertical-merge-row-splitting.docx'),
      loadFonts(),
    )
    expect(result.pages).toHaveLength(3)
    expect(result.notices).toEqual([])
    const pagesText = result.pages.map((page) =>
      page.fragments.map((fragment) => fragment.text).join(' '),
    )
    expect(pagesText[0]).toContain('Before merge table.')
    expect(pagesText[0]).toContain('Merged top')
    expect(pagesText[0]).toContain('Split line 1.')
    expect(pagesText[0]).toContain('Split line 27.')
    expect(pagesText[1]).toContain('Split line 28.')
    expect(pagesText[1]).toContain('Split line 55.')
    expect(pagesText[2]).toContain('Split line 56.')
    expect(pagesText[2]).toContain('Second right')
    expect(pagesText[2]).toContain('After merge left')
    expect(pagesText[2]).toContain('After merge table.')
    expect(result.pages.map((page) => page.shapes.length)).toEqual([10, 10, 26])
  })
})

describe('engine docx tight and through wrapping', () => {
  it('draws supported .docx tight and through wrapped pictures without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('tight-through-wrap.docx'), loadFonts())
    expect(result.pages).toHaveLength(3)
    expect(result.notices).toEqual([])
    expect(result.pages.map((page) => page.images.length)).toEqual([1, 1, 0])
    const pages = result.pages.map((page) => pageLines(page))
    expect(pages[0].find((line) => line.text.startsWith('Right1 '))).toBeDefined()
    expect(pages[0].find((line) => line.text.startsWith('Right62'))?.text).toBe(
      'Right62 Right63 Right64 Right65 Right66 Right67 Right68',
    )
    expect(pages[1].find((line) => line.text.startsWith('Left73'))?.xPt).toBeCloseTo(264.55, 0)
    expect(pages[2].map((line) => line.text)).toContain(
      'Third page keeps normal width beside the earlier picture.',
    )
  })
})

describe('engine image assets', () => {
  it('draws supported .docx cropped and rotated pictures without a skipped-content notice', async () => {
    const result = await layoutDocument(loadFixture('picture-crops-rotations.docx'), loadFonts())
    expect(result.pages).toHaveLength(2)
    expect(result.notices).toEqual([])
    expect(result.assets).toHaveLength(10)
    expect(result.pages.map((page) => page.images.length)).toEqual([6, 6])
    expect(result.pages[0].images.some((image) => image.rotation === 90)).toBe(true)
    expect(result.pages[1].images.some((image) => image.crop !== undefined)).toBe(true)
    expect(
      result.pages.map((page) =>
        page.fragments
          .map((fragment) => fragment.text)
          .join(' ')
          .includes('After inline pictures.'),
      ),
    ).toEqual([true, false])
  })

  it('returns inline image assets alongside pages and notices', async () => {
    const result = await layoutDocument(loadFixture('images.docx'), loadFonts())
    expect(result.notices).toEqual([])
    expect(result.assets).toHaveLength(2)
    expect(result.assets.map((asset) => asset.mediaType)).toEqual(['image/png', 'image/png'])
    expect(Array.from(result.assets[0].bytes.slice(0, 8))).toEqual([
      0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a,
    ])
    expect(result.pages[0].images).toHaveLength(2)
  })
})
