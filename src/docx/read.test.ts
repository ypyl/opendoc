// @vitest-environment node
import { describe, expect, it } from 'vite-plus/test'
import {
  DEFAULT_STYLES,
  anchoredPictureXml,
  buildDocx,
  buildZip,
  complexField,
  contentControlFallbackEntries,
  drawingTextBoxXml,
  emptyContentControl,
  headerFooterXml,
  inlinePictureXml,
  jpegStub,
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
import { loadFixture } from '../test/reference'
import { readDocx } from './read'

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

const STYLES =
  XML +
  `<w:styles xmlns:w="${W}">` +
  '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr></w:rPrDefault>' +
  '<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Title"><w:basedOn w:val="Normal"/>' +
  '<w:pPr><w:jc w:val="center"/><w:spacing w:before="240" w:after="120"/></w:pPr>' +
  '<w:rPr><w:b/><w:color w:val="FF0000"/><w:sz w:val="32"/></w:rPr></w:style>' +
  '<w:style w:type="character" w:styleId="Strong"><w:rPr><w:i/><w:color w:val="00AA00"/></w:rPr></w:style>' +
  '</w:styles>'

describe('docx reader', () => {
  it('reads section geometry, paragraphs and the style cascade', async () => {
    const body =
      '<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr>' +
      '<w:r><w:t>Hello</w:t></w:r>' +
      '<w:r><w:rPr><w:b w:val="0"/></w:rPr><w:t> world</w:t></w:r>' +
      '<w:r><w:rPr><w:rStyle w:val="Strong"/></w:rPr><w:t>!</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(
      buildDocx({
        body,
        styles: STYLES,
        widthTwips: 12240,
        heightTwips: 15840,
        margins: { left: 1080, right: 1800 },
      }),
    )
    expect(notices).toEqual([])
    expect(document.sections[0].page).toMatchObject({
      widthTwips: 12240,
      heightTwips: 15840,
      marginLeft: 1080,
      marginRight: 1800,
    })
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    expect(paragraphs).toHaveLength(1)
    const paragraph = paragraphs[0]
    expect(paragraph.props.align).toBe('center')
    expect(paragraph.props.spacingBefore).toBe(240)
    expect(paragraph.props.spacingAfter).toBe(120)
    expect(paragraph.style).toMatchObject({
      family: 'Calibri',
      sizePt: 16,
      bold: true,
      color: '#ff0000',
    })
    const runs = paragraph.items.flatMap((item) => (item.kind === 'text' ? [item] : []))
    expect(runs.map((item) => item.text).join('')).toBe('Hello world!')
    expect(runs[0].style).toMatchObject({ sizePt: 16, bold: true, italic: false, color: '#ff0000' })
    expect(runs[1].style.bold).toBe(false)
    expect(runs[2].style).toMatchObject({ bold: true, italic: true, color: '#00aa00' })
  })

  it('parses indents, tabs, page breaks and pageBreakBefore', async () => {
    const body =
      '<w:p><w:pPr><w:pageBreakBefore/><w:ind w:left="1080" w:hanging="1080"/>' +
      '<w:tabs><w:tab w:val="center" w:pos="5760"/></w:tabs><w:jc w:val="both"/>' +
      '<w:spacing w:before="120" w:after="240" w:line="360" w:lineRule="exact"/></w:pPr>' +
      '<w:r><w:t>a</w:t><w:tab/><w:t>b</w:t><w:br/><w:t>c</w:t><w:br w:type="page"/><w:t>d</w:t></w:r></w:p>'
    const { document } = await readDocx(buildDocx({ body }))
    const block = document.sections[0].blocks[0]
    if (block.kind !== 'paragraph') throw new Error('expected a paragraph')
    const paragraph = block.paragraph
    expect(paragraph.props).toMatchObject({
      align: 'justify',
      pageBreakBefore: true,
      indentLeft: 1080,
      firstLine: -1080,
      spacingBefore: 120,
      spacingAfter: 240,
      line: 360,
      lineRule: 'exact',
    })
    expect(paragraph.props.tabs).toEqual([{ kind: 'center', posTwips: 5760 }])
    expect(paragraph.items.map((item) => item.kind)).toEqual([
      'text',
      'tab',
      'text',
      'break',
      'text',
      'pageBreak',
      'text',
    ])
  })

  it('reads decimal tab stops and stored tab leaders from .docx paragraphs', async () => {
    const body =
      '<w:p><w:pPr><w:tabs>' +
      '<w:tab w:val="left" w:pos="1440"/>' +
      '<w:tab w:val="decimal" w:pos="2880"/>' +
      '<w:tab w:val="left" w:pos="4320" w:leader="dot"/>' +
      '<w:tab w:val="right" w:pos="5760" w:leader="hyphen"/>' +
      '<w:tab w:val="center" w:pos="7200" w:leader="underscore"/>' +
      '<w:tab w:val="left" w:pos="8640" w:leader="none"/>' +
      '<w:tab w:val="left" w:pos="9000" w:leader="heavy"/>' +
      '<w:tab w:val="bar" w:pos="9360"/>' +
      '</w:tabs></w:pPr><w:r><w:t>Text</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body }))
    expect(notices).toEqual([])
    const block = document.sections[0].blocks[0]
    if (block.kind !== 'paragraph') throw new Error('expected a paragraph')
    expect(block.paragraph.props.tabs).toEqual([
      { kind: 'left', posTwips: 1440 },
      { kind: 'decimal', posTwips: 2880 },
      { kind: 'left', posTwips: 4320, leader: 'dot' },
      { kind: 'right', posTwips: 5760, leader: 'hyphen' },
      { kind: 'center', posTwips: 7200, leader: 'underscore' },
      { kind: 'left', posTwips: 8640 },
      { kind: 'left', posTwips: 9000, leader: 'heavy' },
      { kind: 'bar', posTwips: 9360 },
    ])
  })

  it('reads fixture bar tab stops from .docx paragraphs', async () => {
    const { document, notices } = await readDocx(loadFixture('bar-tab-stops.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const tabsFor = (prefix: string) =>
      paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text.startsWith(prefix)),
      )!.props.tabs
    expect(tabsFor('Bar:')).toEqual([{ kind: 'bar', posTwips: 2880 }])
    expect(tabsFor('Bar then left:')).toEqual([
      { kind: 'bar', posTwips: 2880 },
      { kind: 'left', posTwips: 4320 },
    ])
  })

  it('reads inherited, combined and cleared fixture tab stops from .docx paragraphs', async () => {
    const { document, notices } = await readDocx(loadFixture('inherited-tab-stops.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const paragraphWith = (text: string) =>
      paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text === text),
      )!
    expect(paragraphWith('A').props.tabs).toEqual([
      { kind: 'left', posTwips: 2880 },
      { kind: 'left', posTwips: 4320 },
    ])
    expect(paragraphWith('D').props.tabs).toEqual([{ kind: 'left', posTwips: 4320 }])
    expect(paragraphWith('G').props.tabs).toEqual([{ kind: 'left', posTwips: 2880 }])
  })

  it('merges builder style and direct tab stops and applies clear entries', async () => {
    const styles = DEFAULT_STYLES.replace(
      '</w:styles>',
      '<w:style w:type="paragraph" w:styleId="TabStyle"><w:name w:val="TabStyle"/>' +
        '<w:basedOn w:val="Normal"/><w:pPr><w:tabs>' +
        '<w:tab w:val="left" w:pos="2880"/><w:tab w:val="bar" w:pos="3600"/>' +
        '</w:tabs></w:pPr></w:style>' +
        '<w:style w:type="paragraph" w:styleId="ChildStyle"><w:name w:val="ChildStyle"/>' +
        '<w:basedOn w:val="TabStyle"/><w:pPr><w:tabs>' +
        '<w:tab w:val="clear" w:pos="2880"/><w:tab w:val="left" w:pos="4320"/>' +
        '</w:tabs></w:pPr></w:style></w:styles>',
    )
    const body =
      '<w:p><w:pPr><w:pStyle w:val="TabStyle"/></w:pPr><w:r><w:t>Base</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pStyle w:val="ChildStyle"/></w:pPr><w:r><w:t>Child</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body, styles }))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    expect(paragraphs[0].props.tabs).toEqual([
      { kind: 'left', posTwips: 2880 },
      { kind: 'bar', posTwips: 3600 },
    ])
    expect(paragraphs[1].props.tabs).toEqual([
      { kind: 'bar', posTwips: 3600 },
      { kind: 'left', posTwips: 4320 },
    ])
  })

  it('reads fixture run highlight colours across body, cells and stories', async () => {
    const { document, notices } = await readDocx(loadFixture('run-highlights.docx'))
    expect(notices).toEqual([])
    const bodyParagraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph'
        ? [block.paragraph]
        : block.table.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)),
    )
    const item = (paragraphs: typeof bodyParagraphs, text: string) =>
      paragraphs
        .flatMap((paragraph) => paragraph.items)
        .find((entry) => entry.kind === 'text' && entry.text === text)
    expect(item(bodyParagraphs, 'Yellow body')).toMatchObject({
      style: { highlight: '#ffff00' },
    })
    expect(item(bodyParagraphs, 'Green body')).toMatchObject({
      style: { highlight: '#00ff00' },
    })
    expect(item(bodyParagraphs, 'Cyan cell')).toMatchObject({
      style: { highlight: '#00ffff' },
    })
    expect(item(bodyParagraphs, 'Body: ')?.style.highlight).toBeUndefined()
    const headerItems = document.sections[0].headers.default!.paragraphs
    const footerItems = document.sections[0].footers.default!.paragraphs
    expect(item(headerItems, 'Magenta head')).toMatchObject({
      style: { highlight: '#ff00ff' },
    })
    expect(item(footerItems, 'Blue foot')).toMatchObject({
      style: { highlight: '#0000ff' },
    })
  })

  it('omits hidden runs from the fixture across body, cells and stories', async () => {
    const { document, notices } = await readDocx(loadFixture('hidden-runs.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph'
        ? [block.paragraph]
        : block.table.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)),
    )
    const visibleTexts = paragraphs.flatMap((paragraph) =>
      paragraph.items.flatMap((item) => (item.kind === 'text' ? [item.text] : [])),
    )
    expect(visibleTexts).toContain('Body: visible ')
    expect(visibleTexts).toContain(' tail.')
    expect(visibleTexts).toContain('Cell: visible ')
    expect(visibleTexts.join(' ')).not.toContain('hidden body words')
    expect(visibleTexts.join(' ')).not.toContain('hidden cell words')
    const headerTexts = document.sections[0].headers.default!.paragraphs.flatMap((paragraph) =>
      paragraph.items.flatMap((item) => (item.kind === 'text' ? [item.text] : [])),
    )
    const footerTexts = document.sections[0].footers.default!.paragraphs.flatMap((paragraph) =>
      paragraph.items.flatMap((item) => (item.kind === 'text' ? [item.text] : [])),
    )
    expect(headerTexts).toEqual(['Header: visible ', ' tail.'])
    expect(footerTexts).toEqual(['Footer: visible ', ' tail.'])
    expect(JSON.stringify(document)).not.toMatch(
      /hidden (body|cell|head|foot) words|hidden words that/,
    )
  })

  it('omits hidden runs and honors direct vanish overrides', async () => {
    const body =
      '<w:p><w:r><w:t xml:space="preserve">Before </w:t></w:r>' +
      '<w:r><w:rPr><w:vanish/></w:rPr><w:t>Hidden</w:t></w:r>' +
      '<w:r><w:rPr><w:vanish w:val="0"/></w:rPr><w:t xml:space="preserve"> Shown</w:t></w:r>' +
      '</w:p>'
    const styles = DEFAULT_STYLES.replace(
      '</w:styles>',
      '<w:style w:type="paragraph" w:styleId="HiddenStyle"><w:name w:val="HiddenStyle"/>' +
        '<w:rPr><w:vanish/></w:rPr></w:style></w:styles>',
    )
    const styledBody =
      body +
      '<w:p><w:pPr><w:pStyle w:val="HiddenStyle"/></w:pPr>' +
      '<w:r><w:t>Style hidden</w:t></w:r>' +
      '<w:r><w:rPr><w:vanish w:val="0"/></w:rPr><w:t> Visible override</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body: styledBody, styles }))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const first = paragraphs[0].items.flatMap((item) => (item.kind === 'text' ? [item.text] : []))
    const second = paragraphs[1].items.flatMap((item) => (item.kind === 'text' ? [item.text] : []))
    expect(first).toEqual(['Before ', ' Shown'])
    expect(second).toEqual([' Visible override'])
  })

  it('reads fixture superscript and subscript across body, cells and stories', async () => {
    const { document, notices } = await readDocx(loadFixture('superscript-subscript.docx'))
    expect(notices).toEqual([])
    const body = document.sections[0].blocks
    const bodyParagraphs = body.flatMap((block) =>
      block.kind === 'paragraph'
        ? [block.paragraph]
        : block.table.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)),
    )
    const texts = (paragraph: (typeof bodyParagraphs)[number]) =>
      paragraph.items.flatMap((item) => (item.kind === 'text' ? [item.text] : []))
    const item = (paragraphs: typeof bodyParagraphs, text: string) =>
      paragraphs
        .flatMap((paragraph) => paragraph.items)
        .find((entry) => entry.kind === 'text' && entry.text === text)

    expect(texts(bodyParagraphs[1])).toEqual(['Sizes: x', '2', ' and H', '2', 'O at 11.'])
    expect(item(bodyParagraphs, '2')).toBeDefined()
    const sizesItems = bodyParagraphs[1].items.filter((entry) => entry.kind === 'text')
    expect(sizesItems[1]?.style).toMatchObject({
      sizePt: 11,
      verticalAlign: 'superscript',
    })
    expect(sizesItems[3]?.style).toMatchObject({
      sizePt: 11,
      verticalAlign: 'subscript',
    })

    const largerItems = bodyParagraphs[2].items.filter((entry) => entry.kind === 'text')
    expect(largerItems[1]?.style).toMatchObject({
      sizePt: 16,
      verticalAlign: 'superscript',
    })
    expect(largerItems[3]?.style).toMatchObject({
      sizePt: 16,
      verticalAlign: 'subscript',
    })

    expect(item(bodyParagraphs, 'Bold red')).toMatchObject({
      style: {
        bold: true,
        color: '#c00000',
        verticalAlign: 'superscript',
      },
    })
    expect(item(bodyParagraphs, 'Italic hi')).toMatchObject({
      style: {
        italic: true,
        highlight: '#ffff00',
        verticalAlign: 'subscript',
      },
    })
    expect(item(bodyParagraphs, 'Format: ')?.style.verticalAlign).toBeUndefined()

    const table = body.find((block) => block.kind === 'table')
    if (!table || table.kind !== 'table') throw new Error('expected a table block')
    const cellItems = table.table.rows[0].cells[0].paragraphs[0].items.filter(
      (entry) => entry.kind === 'text',
    )
    expect(cellItems.map((entry) => entry.text)).toEqual(['Cell: m', '2', ' / a', 'n', '.'])
    expect(cellItems[1]?.style.verticalAlign).toBe('superscript')
    expect(cellItems[3]?.style.verticalAlign).toBe('subscript')

    const headerItems = document.sections[0].headers.default!.paragraphs[0].items.filter(
      (entry) => entry.kind === 'text',
    )
    expect(headerItems.map((entry) => entry.text)).toEqual([
      'Header: e = mc',
      '2',
      ' and H',
      '2',
      'O.',
    ])
    expect(headerItems[1]?.style.verticalAlign).toBe('superscript')
    expect(headerItems[3]?.style.verticalAlign).toBe('subscript')
    const footerItems = document.sections[0].footers.default!.paragraphs[0].items.filter(
      (entry) => entry.kind === 'text',
    )
    expect(footerItems.map((entry) => entry.text)).toEqual(['Footer: f', '(x)', ' / x', 'i', '.'])
    expect(footerItems[1]?.style.verticalAlign).toBe('superscript')
    expect(footerItems[3]?.style.verticalAlign).toBe('subscript')
  })

  it('reads inherited superscript, clears it with baseline and ignores invalid values', async () => {
    const styles = DEFAULT_STYLES.replace(
      '</w:styles>',
      '<w:style w:type="paragraph" w:styleId="ScriptStyle"><w:name w:val="ScriptStyle"/>' +
        '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>' +
        '<w:style w:type="character" w:styleId="SubChar"><w:name w:val="SubChar"/>' +
        '<w:rPr><w:vertAlign w:val="subscript"/></w:rPr></w:style></w:styles>',
    )
    const body =
      '<w:p><w:pPr><w:pStyle w:val="ScriptStyle"/></w:pPr>' +
      '<w:r><w:t>Inherited</w:t></w:r>' +
      '<w:r><w:rPr><w:vertAlign w:val="baseline"/></w:rPr><w:t>Clear</w:t></w:r>' +
      '<w:r><w:rPr><w:rStyle w:val="SubChar"/></w:rPr><w:t>Sub</w:t></w:r>' +
      '<w:r><w:rPr><w:vanish/><w:vertAlign w:val="superscript"/></w:rPr>' +
      '<w:t>Hidden</w:t></w:r></w:p>' +
      '<w:p><w:r><w:rPr><w:vertAlign w:val="bogus"/></w:rPr><w:t>Invalid</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body, styles }))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const first = paragraphs[0].items.flatMap((entry) => (entry.kind === 'text' ? [entry] : []))
    expect(first.map((entry) => entry.text)).toEqual(['Inherited', 'Clear', 'Sub'])
    expect(first[0].style.verticalAlign).toBe('superscript')
    expect(first[1].style.verticalAlign).toBeUndefined()
    expect(first[2].style).toMatchObject({ verticalAlign: 'subscript' })
    const second = paragraphs[1].items.flatMap((entry) => (entry.kind === 'text' ? [entry] : []))
    expect(second[0].style.verticalAlign).toBeUndefined()
    expect(JSON.stringify(document)).not.toContain('Hidden')
  })

  it('reads fixture character spacing across body, cells and stories', async () => {
    const { document, notices } = await readDocx(loadFixture('run-character-spacing.docx'))
    expect(notices).toEqual([])
    const bodyParagraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph'
        ? [block.paragraph]
        : block.table.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)),
    )
    const item = (paragraphs: typeof bodyParagraphs, text: string) =>
      paragraphs
        .flatMap((paragraph) => paragraph.items)
        .find((entry) => entry.kind === 'text' && entry.text === text)
    expect(item(bodyParagraphs, 'Expanded')).toMatchObject({
      style: { letterSpacingPt: 1, bold: true },
    })
    expect(item(bodyParagraphs, 'Condensed')).toMatchObject({
      style: { letterSpacingPt: -0.5, color: '#c00000' },
    })
    expect(item(bodyParagraphs, 'Body: ')?.style.letterSpacingPt).toBeUndefined()
    expect(item(bodyParagraphs, 'Spaced cell')).toMatchObject({
      style: { letterSpacingPt: 1 },
    })
    expect(item(document.sections[0].headers.default!.paragraphs, 'Spaced head')).toMatchObject({
      style: { letterSpacingPt: 1 },
    })
    expect(item(document.sections[0].footers.default!.paragraphs, 'Spaced foot')).toMatchObject({
      style: { letterSpacingPt: 1 },
    })
  })

  it('reads character spacing toggles and clears inherited spacing', async () => {
    const body =
      '<w:p>' +
      '<w:r><w:rPr><w:spacing w:val="40"/></w:rPr><w:t>Expanded</w:t></w:r>' +
      '<w:r><w:rPr><w:spacing w:val="-10"/></w:rPr><w:t>Condensed</w:t></w:r>' +
      '<w:r><w:rPr><w:spacing w:val="0"/></w:rPr><w:t>Zero</w:t></w:r>' +
      '<w:r><w:rPr><w:spacing w:val="bad"/></w:rPr><w:t>Invalid</w:t></w:r>' +
      '</w:p>'
    const styles = DEFAULT_STYLES.replace(
      '</w:styles>',
      '<w:style w:type="paragraph" w:styleId="SpacedStyle"><w:name w:val="SpacedStyle"/>' +
        '<w:rPr><w:spacing w:val="20"/></w:rPr></w:style></w:styles>',
    )
    const styledBody =
      body +
      '<w:p><w:pPr><w:pStyle w:val="SpacedStyle"/></w:pPr>' +
      '<w:r><w:t>Inherited spacing</w:t></w:r>' +
      '<w:r><w:rPr><w:spacing w:val="0"/></w:rPr><w:t>Cleared spacing</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body: styledBody, styles }))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const item = (text: string) =>
      paragraphs
        .flatMap((paragraph) => paragraph.items)
        .find((entry) => entry.kind === 'text' && entry.text === text)
    expect(item('Expanded')).toMatchObject({ style: { letterSpacingPt: 2 } })
    expect(item('Condensed')).toMatchObject({ style: { letterSpacingPt: -0.5 } })
    expect(item('Zero')?.style.letterSpacingPt).toBeUndefined()
    expect(item('Invalid')?.style.letterSpacingPt).toBeUndefined()
    expect(item('Inherited spacing')).toMatchObject({ style: { letterSpacingPt: 1 } })
    expect(item('Cleared spacing')?.style.letterSpacingPt).toBeUndefined()
  })

  it('reads fixture double strikethrough across body, cells and stories', async () => {
    const { document, notices } = await readDocx(loadFixture('double-strikethrough.docx'))
    expect(notices).toEqual([])
    const bodyParagraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph'
        ? [block.paragraph]
        : block.table.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)),
    )
    const item = (paragraphs: typeof bodyParagraphs, text: string) =>
      paragraphs
        .flatMap((paragraph) => paragraph.items)
        .find((entry) => entry.kind === 'text' && entry.text === text)
    expect(item(bodyParagraphs, 'Double body')).toMatchObject({
      style: { strike: true, strikeStyle: 'double' },
    })
    expect(item(bodyParagraphs, 'Single strike')).toMatchObject({
      style: { strike: true },
    })
    expect(item(bodyParagraphs, 'Single strike')?.style.strikeStyle).toBeUndefined()
    expect(item(bodyParagraphs, 'Bold red')).toMatchObject({
      style: { bold: true, italic: true, color: '#c00000', strike: false },
    })
    expect(item(bodyParagraphs, 'Yellow highlight')).toMatchObject({
      style: { highlight: '#ffff00' },
    })
    expect(item(bodyParagraphs, 'Single under')).toMatchObject({
      style: { underline: true, strike: false },
    })
    expect(item(bodyParagraphs, 'Double cell')).toMatchObject({
      style: { strike: true, strikeStyle: 'double' },
    })
    expect(item(document.sections[0].headers.default!.paragraphs, 'Double header')).toMatchObject({
      style: { strike: true, strikeStyle: 'double' },
    })
    expect(item(document.sections[0].footers.default!.paragraphs, 'Double footer')).toMatchObject({
      style: { strike: true, strikeStyle: 'double' },
    })
  })

  it('reads double strikethrough toggles and preserves other run formatting', async () => {
    const body =
      '<w:p>' +
      '<w:r><w:rPr><w:dstrike/></w:rPr><w:t>Double</w:t></w:r>' +
      '<w:r><w:rPr><w:strike/></w:rPr><w:t>Single</w:t></w:r>' +
      '<w:r><w:rPr><w:dstrike w:val="0"/></w:rPr><w:t>Off</w:t></w:r>' +
      '<w:r><w:rPr><w:strike/><w:dstrike w:val="0"/></w:rPr><w:t>Single stays</w:t></w:r>' +
      '</w:p>'
    const styles = DEFAULT_STYLES.replace(
      '</w:styles>',
      '<w:style w:type="paragraph" w:styleId="DoubleStrikeStyle">' +
        '<w:name w:val="DoubleStrikeStyle"/>' +
        '<w:rPr><w:dstrike/></w:rPr></w:style></w:styles>',
    )
    const styledBody =
      body +
      '<w:p><w:pPr><w:pStyle w:val="DoubleStrikeStyle"/></w:pPr>' +
      '<w:r><w:t>Inherited double</w:t></w:r>' +
      '<w:r><w:rPr><w:strike/><w:dstrike w:val="0"/></w:rPr><w:t>Direct single</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body: styledBody, styles }))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const item = (text: string) =>
      paragraphs
        .flatMap((paragraph) => paragraph.items)
        .find((entry) => entry.kind === 'text' && entry.text === text)
    expect(item('Double')).toMatchObject({ style: { strike: true, strikeStyle: 'double' } })
    expect(item('Single')).toMatchObject({ style: { strike: true } })
    expect(item('Single')?.style.strikeStyle).toBeUndefined()
    expect(item('Off')?.style.strike).toBe(false)
    expect(item('Single stays')).toMatchObject({ style: { strike: true } })
    expect(item('Single stays')?.style.strikeStyle).toBeUndefined()
    expect(item('Inherited double')).toMatchObject({
      style: { strike: true, strikeStyle: 'double' },
    })
    expect(item('Direct single')).toMatchObject({ style: { strike: true } })
    expect(item('Direct single')?.style.strikeStyle).toBeUndefined()
  })

  it('reads fixture dotted, dashed and wavy underlines across body, cells and stories', async () => {
    const { document, notices } = await readDocx(loadFixture('underline-styles.docx'))
    expect(notices).toEqual([])
    const bodyParagraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph'
        ? [block.paragraph]
        : block.table.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)),
    )
    const item = (paragraphs: typeof bodyParagraphs, text: string) =>
      paragraphs
        .flatMap((paragraph) => paragraph.items)
        .find((entry) => entry.kind === 'text' && entry.text === text)
    expect(item(bodyParagraphs, 'Dotted')).toMatchObject({
      style: { underline: true, underlineStyle: 'dotted' },
    })
    expect(item(bodyParagraphs, 'Dashed')).toMatchObject({
      style: { underline: true, underlineStyle: 'dashed' },
    })
    expect(item(bodyParagraphs, 'Wavy')).toMatchObject({
      style: { underline: true, underlineStyle: 'wavy' },
    })
    expect(item(bodyParagraphs, 'Heavy dotted')).toMatchObject({
      style: { underline: true, underlineStyle: 'dotted' },
    })
    expect(item(bodyParagraphs, 'Bold red')).toMatchObject({
      style: { underline: true, underlineStyle: 'dashed', bold: true, color: '#c00000' },
    })
    expect(item(bodyParagraphs, 'Wavy cell')).toMatchObject({
      style: { underline: true, underlineStyle: 'wavy' },
    })
    expect(item(document.sections[0].headers.default!.paragraphs, 'Wavy head')).toMatchObject({
      style: { underline: true, underlineStyle: 'wavy' },
    })
    expect(item(document.sections[0].footers.default!.paragraphs, 'Dashed foot')).toMatchObject({
      style: { underline: true, underlineStyle: 'dashed' },
    })
  })

  it('maps underline style values and clears inherited styles', async () => {
    const body =
      '<w:p>' +
      '<w:r><w:rPr><w:u w:val="dotted"/></w:rPr><w:t>Dotted</w:t></w:r>' +
      '<w:r><w:rPr><w:u w:val="dottedHeavy"/></w:rPr><w:t>Dotted heavy</w:t></w:r>' +
      '<w:r><w:rPr><w:u w:val="dash"/></w:rPr><w:t>Dash</w:t></w:r>' +
      '<w:r><w:rPr><w:u w:val="dashedHeavy"/></w:rPr><w:t>Dashed heavy</w:t></w:r>' +
      '<w:r><w:rPr><w:u w:val="dashLong"/></w:rPr><w:t>Dash long</w:t></w:r>' +
      '<w:r><w:rPr><w:u w:val="dashLongHeavy"/></w:rPr><w:t>Dash long heavy</w:t></w:r>' +
      '<w:r><w:rPr><w:u w:val="wave"/></w:rPr><w:t>Wave</w:t></w:r>' +
      '<w:r><w:rPr><w:u w:val="wavyHeavy"/></w:rPr><w:t>Wavy heavy</w:t></w:r>' +
      '<w:r><w:rPr><w:u w:val="wavyDouble"/></w:rPr><w:t>Wavy double</w:t></w:r>' +
      '<w:r><w:rPr><w:u w:val="dotDash"/></w:rPr><w:t>Dot dash</w:t></w:r>' +
      '<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>Single</w:t></w:r>' +
      '<w:r><w:rPr><w:u w:val="none"/></w:rPr><w:t>None</w:t></w:r>' +
      '</w:p>'
    const styles = DEFAULT_STYLES.replace(
      '</w:styles>',
      '<w:style w:type="paragraph" w:styleId="WaveStyle"><w:name w:val="WaveStyle"/>' +
        '<w:rPr><w:u w:val="wave"/></w:rPr></w:style></w:styles>',
    )
    const styledBody =
      body +
      '<w:p><w:pPr><w:pStyle w:val="WaveStyle"/></w:pPr>' +
      '<w:r><w:t>Inherited wave</w:t></w:r>' +
      '<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>Direct single</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body: styledBody, styles }))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const item = (text: string) =>
      paragraphs
        .flatMap((paragraph) => paragraph.items)
        .find((entry) => entry.kind === 'text' && entry.text === text)
    const expected: Array<[string, string | undefined]> = [
      ['Dotted', 'dotted'],
      ['Dotted heavy', 'dotted'],
      ['Dash', 'dashed'],
      ['Dashed heavy', 'dashed'],
      ['Dash long', 'dashed'],
      ['Dash long heavy', 'dashed'],
      ['Wave', 'wavy'],
      ['Wavy heavy', 'wavy'],
      ['Wavy double', 'wavy'],
      ['Dot dash', undefined],
      ['Single', undefined],
    ]
    for (const [text, style] of expected) {
      expect(item(text)).toMatchObject({ style: { underline: true } })
      expect(item(text)?.style.underlineStyle).toBe(style)
    }
    expect(item('None')).toMatchObject({ style: { underline: false } })
    expect(item('None')?.style.underlineStyle).toBeUndefined()
    expect(item('Inherited wave')).toMatchObject({
      style: { underline: true, underlineStyle: 'wavy' },
    })
    expect(item('Direct single')).toMatchObject({ style: { underline: true } })
    expect(item('Direct single')?.style.underlineStyle).toBeUndefined()
  })

  it('reads fixture underline colours across body, cells and stories', async () => {
    const { document, notices } = await readDocx(loadFixture('underline-colors.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph'
        ? [block.paragraph]
        : block.table.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)),
    )
    const item = (entries: typeof paragraphs, text: string) =>
      entries
        .flatMap((paragraph) => paragraph.items)
        .find((entry) => entry.kind === 'text' && entry.text === text)
    expect(item(paragraphs, 'Red underline')).toMatchObject({
      style: { underline: true, underlineColor: '#ff0000' },
    })
    expect(item(paragraphs, 'Green underline')).toMatchObject({
      style: { underline: true, underlineColor: '#00b050' },
    })
    expect(item(paragraphs, 'Double blue')).toMatchObject({
      style: { underline: true, underlineStyle: 'double', underlineColor: '#0000ff' },
    })
    expect(item(paragraphs, 'Dotted teal')).toMatchObject({
      style: { underline: true, underlineStyle: 'dotted', underlineColor: '#008080' },
    })
    expect(item(paragraphs, 'Dashed orange')).toMatchObject({
      style: { underline: true, underlineStyle: 'dashed', underlineColor: '#ed7d31' },
    })
    expect(item(paragraphs, 'Wavy purple')).toMatchObject({
      style: { underline: true, underlineStyle: 'wavy', underlineColor: '#7030a0' },
    })
    expect(item(paragraphs, 'Bold red')).toMatchObject({
      style: { bold: true, underline: true, underlineColor: '#ff0000' },
    })
    expect(item(paragraphs, 'Italic blue')).toMatchObject({
      style: {
        italic: true,
        color: '#0000ff',
        underline: true,
        underlineColor: '#00b050',
      },
    })
    expect(item(paragraphs, 'Highlight yellow')).toMatchObject({
      style: { highlight: '#ffff00', underline: true, underlineColor: '#ff0000' },
    })
    expect(item(paragraphs, 'Cyan cell')).toMatchObject({
      style: { underline: true, underlineColor: '#00b0f0' },
    })
    expect(item(document.sections[0].headers.default!.paragraphs, 'Magenta head')).toMatchObject({
      style: { underline: true, underlineColor: '#ff00ff' },
    })
    expect(item(document.sections[0].footers.default!.paragraphs, 'Orange foot')).toMatchObject({
      style: { underline: true, underlineColor: '#ed7d31' },
    })
    expect(item(paragraphs, 'Sizes: ')?.style.underlineColor).toBeUndefined()
  })

  it('reads inherited underline colour, clears it and keeps auto or invalid colours default', async () => {
    const styles = DEFAULT_STYLES.replace(
      '</w:styles>',
      '<w:style w:type="paragraph" w:styleId="RedUnderline"><w:name w:val="RedUnderline"/>' +
        '<w:rPr><w:u w:val="single" w:color="FF0000"/></w:rPr></w:style>' +
        '<w:style w:type="character" w:styleId="BlueDouble"><w:name w:val="BlueDouble"/>' +
        '<w:rPr><w:u w:val="double" w:color="0000FF"/></w:rPr></w:style></w:styles>',
    )
    const body =
      '<w:p><w:pPr><w:pStyle w:val="RedUnderline"/></w:pPr>' +
      '<w:r><w:t>Inherited</w:t></w:r>' +
      '<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>Cleared</w:t></w:r>' +
      '<w:r><w:rPr><w:rStyle w:val="BlueDouble"/></w:rPr><w:t>CharStyle</w:t></w:r>' +
      '<w:r><w:rPr><w:u w:val="double" w:color="00B050"/></w:rPr>' +
      '<w:t>Double</w:t></w:r>' +
      '<w:r><w:rPr><w:u w:val="single" w:color="auto"/></w:rPr><w:t>Auto</w:t></w:r>' +
      '<w:r><w:rPr><w:u w:val="single" w:color="ZZZZZZ"/></w:rPr>' +
      '<w:t>Invalid</w:t></w:r>' +
      '<w:r><w:rPr><w:u w:val="none" w:color="FF0000"/></w:rPr>' +
      '<w:t>None</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body, styles }))
    expect(notices).toEqual([])
    const block = document.sections[0].blocks[0]
    if (block.kind !== 'paragraph') throw new Error('expected a paragraph')
    const items = block.paragraph.items.flatMap((entry) => (entry.kind === 'text' ? [entry] : []))
    const item = (text: string) => items.find((entry) => entry.text === text)
    expect(item('Inherited')).toMatchObject({
      style: { underline: true, underlineColor: '#ff0000' },
    })
    expect(item('Cleared')).toMatchObject({ style: { underline: true } })
    expect(item('Cleared')?.style.underlineColor).toBeUndefined()
    expect(item('CharStyle')).toMatchObject({
      style: { underline: true, underlineStyle: 'double', underlineColor: '#0000ff' },
    })
    expect(item('Double')).toMatchObject({
      style: { underline: true, underlineStyle: 'double', underlineColor: '#00b050' },
    })
    expect(item('Auto')).toMatchObject({ style: { underline: true } })
    expect(item('Auto')?.style.underlineColor).toBeUndefined()
    expect(item('Invalid')).toMatchObject({ style: { underline: true } })
    expect(item('Invalid')?.style.underlineColor).toBeUndefined()
    expect(item('None')).toMatchObject({ style: { underline: false } })
    expect(item('None')?.style.underlineColor).toBeUndefined()
  })

  it('reads fixture text position across body, cells and stories', async () => {
    const { document, notices } = await readDocx(loadFixture('text-position.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph'
        ? [block.paragraph]
        : block.table.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)),
    )
    const item = (entries: typeof paragraphs, text: string) =>
      entries
        .flatMap((paragraph) => paragraph.items)
        .find((entry) => entry.kind === 'text' && entry.text === text)
    expect(item(paragraphs, 'Raise3')?.style.positionPt).toBe(3)
    expect(item(paragraphs, 'Raise6')?.style.positionPt).toBe(6)
    expect(item(paragraphs, 'Lower3')).toMatchObject({ style: { positionPt: -3 } })
    expect(item(paragraphs, 'Bold raise')).toMatchObject({
      style: { bold: true, positionPt: 4 },
    })
    expect(item(paragraphs, 'Italic low')).toMatchObject({
      style: { italic: true, color: '#0000ff', positionPt: -2 },
    })
    expect(item(paragraphs, 'Highlight raise')).toMatchObject({
      style: { highlight: '#ffff00', positionPt: 3 },
    })
    expect(item(paragraphs, 'Cell raise')?.style.positionPt).toBe(3)
    expect(item(paragraphs, 'Offsets: ')?.style.positionPt).toBeUndefined()
    expect(
      item(document.sections[0].headers.default!.paragraphs, 'Raised head')?.style.positionPt,
    ).toBe(3)
    expect(
      item(document.sections[0].footers.default!.paragraphs, 'Lower foot')?.style.positionPt,
    ).toBe(-3)
  })

  it('reads inherited text position, clears it with zero and ignores invalid or hidden runs', async () => {
    const styles = DEFAULT_STYLES.replace(
      '</w:styles>',
      '<w:style w:type="paragraph" w:styleId="RaiseStyle"><w:name w:val="RaiseStyle"/>' +
        '<w:rPr><w:position w:val="6"/></w:rPr></w:style>' +
        '<w:style w:type="character" w:styleId="LowerChar"><w:name w:val="LowerChar"/>' +
        '<w:rPr><w:position w:val="-4"/></w:rPr></w:style></w:styles>',
    )
    const body =
      '<w:p><w:pPr><w:pStyle w:val="RaiseStyle"/></w:pPr>' +
      '<w:r><w:t>Inherited</w:t></w:r>' +
      '<w:r><w:rPr><w:position w:val="0"/></w:rPr><w:t>Cleared</w:t></w:r>' +
      '<w:r><w:rPr><w:rStyle w:val="LowerChar"/></w:rPr><w:t>CharLower</w:t></w:r>' +
      '<w:r><w:rPr><w:position w:val="8"/></w:rPr><w:t>Direct</w:t></w:r>' +
      '<w:r><w:rPr><w:vanish/><w:position w:val="6"/></w:rPr><w:t>Hidden</w:t></w:r></w:p>' +
      '<w:p><w:r><w:rPr><w:position w:val="auto"/></w:rPr><w:t>Invalid</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body, styles }))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const first = paragraphs[0].items.flatMap((entry) => (entry.kind === 'text' ? [entry] : []))
    expect(first.map((entry) => entry.text)).toEqual([
      'Inherited',
      'Cleared',
      'CharLower',
      'Direct',
    ])
    expect(first[0].style.positionPt).toBe(3)
    expect(first[1].style.positionPt).toBeUndefined()
    expect(first[2].style.positionPt).toBe(-2)
    expect(first[3].style.positionPt).toBe(4)
    const second = paragraphs[1].items.flatMap((entry) => (entry.kind === 'text' ? [entry] : []))
    expect(second[0].style.positionPt).toBeUndefined()
    expect(JSON.stringify(document)).not.toContain('Hidden')
  })

  it('reads fixture small caps across body, cells and stories', async () => {
    const { document, notices } = await readDocx(loadFixture('small-caps.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph'
        ? [block.paragraph]
        : block.table.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)),
    )
    const item = (entries: typeof paragraphs, text: string) =>
      entries
        .flatMap((paragraph) => paragraph.items)
        .find((entry) => entry.kind === 'text' && entry.text === text)
    expect(item(paragraphs, 'Mixed Case Words')).toMatchObject({
      style: { smallCaps: true },
    })
    expect(item(paragraphs, 'Bold Small')).toMatchObject({
      style: { bold: true, smallCaps: true },
    })
    expect(item(paragraphs, 'Italic Red')).toMatchObject({
      style: { italic: true, color: '#c00000', smallCaps: true },
    })
    expect(item(paragraphs, 'Highlight')).toMatchObject({
      style: { highlight: '#ffff00', smallCaps: true },
    })
    expect(item(paragraphs, 'Body: ')?.style.smallCaps).toBeUndefined()
    expect(item(paragraphs, 'Cell Caps')?.style.smallCaps).toBe(true)
    expect(
      item(document.sections[0].headers.default!.paragraphs, 'Small Caps Head')?.style.smallCaps,
    ).toBe(true)
    expect(
      item(document.sections[0].footers.default!.paragraphs, 'Footer Caps')?.style.smallCaps,
    ).toBe(true)
  })

  it('reads inherited small caps, clears them with off and keeps hidden runs omitted', async () => {
    const styles = DEFAULT_STYLES.replace(
      '</w:styles>',
      '<w:style w:type="paragraph" w:styleId="SmallStyle"><w:name w:val="SmallStyle"/>' +
        '<w:rPr><w:smallCaps/></w:rPr></w:style></w:styles>',
    )
    const body =
      '<w:p><w:pPr><w:pStyle w:val="SmallStyle"/></w:pPr>' +
      '<w:r><w:t>Inherited</w:t></w:r>' +
      '<w:r><w:rPr><w:smallCaps w:val="0"/></w:rPr><w:t>Cleared</w:t></w:r>' +
      '<w:r><w:rPr><w:caps/><w:smallCaps/></w:rPr><w:t>Both</w:t></w:r>' +
      '<w:r><w:rPr><w:vanish/><w:smallCaps/></w:rPr><w:t>Hidden</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body, styles }))
    expect(notices).toEqual([])
    const block = document.sections[0].blocks[0]
    if (block.kind !== 'paragraph') throw new Error('expected a paragraph')
    const items = block.paragraph.items.flatMap((entry) => (entry.kind === 'text' ? [entry] : []))
    expect(items.map((entry) => entry.text)).toEqual(['Inherited', 'Cleared', 'Both'])
    expect(items[0].style.smallCaps).toBe(true)
    expect(items[1].style.smallCaps).toBeUndefined()
    expect(items[2].style).toMatchObject({ caps: true, smallCaps: true })
    expect(JSON.stringify(document)).not.toContain('Hidden')
  })

  it('reads fixture table and cell margin start and end aliases', async () => {
    const { document, notices } = await readDocx(loadFixture('cell-margin-aliases.docx'))
    expect(notices).toEqual([])
    const table = document.sections[0].blocks.find((block) => block.kind === 'table')
    expect(table?.kind).toBe('table')
    if (table?.kind !== 'table') return
    const rows = table.table.rows
    expect(table.table.margins).toMatchObject({ left: 600, right: 300 })
    expect(rows[0].cells[0].margins).toMatchObject({ left: 500, right: 500 })
    expect(rows[1].cells[0].margins).toMatchObject({ left: 500, right: 500 })
    expect(rows[2].cells[0].margins).toMatchObject({ left: 600, right: 300 })
  })

  it('prefers explicit left and right margins over start and end aliases', async () => {
    const body =
      '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/>' +
      '<w:tblLayout w:type="fixed"/></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
      '<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>' +
      '<w:tcMar><w:left w:w="200"/><w:right w:w="200"/>' +
      '<w:start w:w="500"/><w:end w:w="500"/></w:tcMar>' +
      '</w:tcPr><w:p><w:r><w:t>P</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    const { document } = await readDocx(buildDocx({ body }))
    const table = document.sections[0].blocks.find((block) => block.kind === 'table')
    expect(table?.kind).toBe('table')
    if (table?.kind !== 'table') return
    expect(table.table.rows[0].cells[0].margins).toMatchObject({ left: 200, right: 200 })
  })

  it('reads fixture line-unit paragraph spacing across body, cells and stories', async () => {
    const { document, notices } = await readDocx(loadFixture('line-unit-spacing.docx'))
    expect(notices).toEqual([])
    const section = document.sections[0]
    const bodyParagraphs = section.blocks.flatMap((block) =>
      block.kind === 'paragraph'
        ? [block.paragraph]
        : block.table.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)),
    )
    const propsOf = (paragraphs: typeof bodyParagraphs, text: string) =>
      paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text === text),
      )!.props
    expect(propsOf(bodyParagraphs, 'Before line-unit spacing.')).toMatchObject({
      spacingBefore: 0,
      spacingAfter: 0,
    })
    expect(propsOf(bodyParagraphs, 'After lines 100.')).toMatchObject({
      spacingBefore: 0,
      spacingAfter: 240,
    })
    expect(propsOf(bodyParagraphs, 'Before lines 100.')).toMatchObject({
      spacingBefore: 240,
      spacingAfter: 0,
    })
    expect(propsOf(bodyParagraphs, 'After lines 200.')).toMatchObject({
      spacingBefore: 0,
      spacingAfter: 480,
    })
    expect(propsOf(bodyParagraphs, 'Before lines 200.')).toMatchObject({
      spacingBefore: 480,
      spacingAfter: 0,
    })
    expect(propsOf(bodyParagraphs, 'Explicit before wins.')).toMatchObject({
      spacingBefore: 480,
      spacingAfter: 0,
    })
    expect(propsOf(bodyParagraphs, 'Explicit after wins.')).toMatchObject({
      spacingBefore: 0,
      spacingAfter: 480,
    })
    expect(propsOf(bodyParagraphs, 'Cell line one.')).toMatchObject({
      spacingBefore: 0,
      spacingAfter: 240,
    })
    expect(propsOf(section.headers.default!.paragraphs, 'Header before lines.')).toMatchObject({
      spacingBefore: 240,
      spacingAfter: 0,
    })
    expect(propsOf(section.footers.default!.paragraphs, 'Footer first.')).toMatchObject({
      spacingBefore: 0,
      spacingAfter: 240,
    })
  })

  it('reads line-unit spacing inheritance, clearing and fallback behavior', async () => {
    const styles = DEFAULT_STYLES.replace(
      '</w:styles>',
      '<w:style w:type="paragraph" w:styleId="LineUnitStyle"><w:name w:val="LineUnitStyle"/>' +
        '<w:pPr><w:spacing w:beforeLines="200" w:afterLines="100"/></w:pPr></w:style>' +
        '<w:style w:type="paragraph" w:styleId="TwipStyle"><w:name w:val="TwipStyle"/>' +
        '<w:pPr><w:spacing w:before="120" w:after="60"/></w:pPr></w:style></w:styles>',
    )
    const body =
      '<w:p><w:pPr><w:pStyle w:val="LineUnitStyle"/></w:pPr>' +
      '<w:r><w:t>Inherited line units</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pStyle w:val="LineUnitStyle"/><w:spacing w:before="120"/></w:pPr>' +
      '<w:r><w:t>Cleared before by twip</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pStyle w:val="LineUnitStyle"/><w:spacing w:after="60"/></w:pPr>' +
      '<w:r><w:t>Cleared after by twip</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pStyle w:val="LineUnitStyle"/><w:spacing w:beforeLines="50"/></w:pPr>' +
      '<w:r><w:t>Overridden line units</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pStyle w:val="TwipStyle"/><w:spacing w:beforeLines="100"/></w:pPr>' +
      '<w:r><w:t>Line unit clears twip</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:spacing w:before="120" w:beforeLines="200" ' +
      'w:after="60" w:afterLines="200"/></w:pPr>' +
      '<w:r><w:t>Twip wins same element</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:spacing w:beforeLines="bad" w:afterLines="-10"/></w:pPr>' +
      '<w:r><w:t>Malformed fallback</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body, styles }))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const propsOf = (text: string) =>
      paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text === text),
      )!.props
    expect(propsOf('Inherited line units')).toMatchObject({
      spacingBefore: 480,
      spacingAfter: 240,
    })
    expect(propsOf('Cleared before by twip')).toMatchObject({
      spacingBefore: 120,
      spacingAfter: 240,
    })
    expect(propsOf('Cleared after by twip')).toMatchObject({
      spacingBefore: 480,
      spacingAfter: 60,
    })
    expect(propsOf('Overridden line units')).toMatchObject({
      spacingBefore: 120,
      spacingAfter: 240,
    })
    expect(propsOf('Line unit clears twip')).toMatchObject({
      spacingBefore: 240,
      spacingAfter: 60,
    })
    expect(propsOf('Twip wins same element')).toMatchObject({
      spacingBefore: 120,
      spacingAfter: 60,
    })
    expect(propsOf('Malformed fallback')).toMatchObject({
      spacingBefore: 0,
      spacingAfter: 160,
    })
  })

  it('reads fixture widow control settings across paragraphs', async () => {
    const { document, notices } = await readDocx(loadFixture('widow-control.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const targets = paragraphs.filter((paragraph) =>
      paragraph.items.some((item) => item.kind === 'text' && item.text.startsWith('Target ')),
    )
    expect(targets).toHaveLength(3)
    expect(targets.map((paragraph) => paragraph.props.widowControl)).toEqual([true, false, true])
    for (const label of ['Default', 'Off', 'On'] as const) {
      const spacer = paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text === `${label} spacer 1.`),
      )!
      expect(spacer.props.widowControl).toBe(true)
      const after = paragraphs.find((paragraph) =>
        paragraph.items.some(
          (item) => item.kind === 'text' && item.text === `${label} after target.`,
        ),
      )!
      expect(after.props.widowControl).toBe(true)
    }
  })

  it('reads widowControl inheritance, clearing and malformed values', async () => {
    const styles = DEFAULT_STYLES.replace(
      '</w:styles>',
      '<w:style w:type="paragraph" w:styleId="WidowOff"><w:name w:val="WidowOff"/>' +
        '<w:pPr><w:widowControl w:val="0"/></w:pPr></w:style></w:styles>',
    )
    const body =
      '<w:p><w:pPr><w:pStyle w:val="WidowOff"/></w:pPr><w:r><w:t>Inherited off</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pStyle w:val="WidowOff"/><w:widowControl w:val="1"/></w:pPr>' +
      '<w:r><w:t>Cleared by on</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pStyle w:val="WidowOff"/><w:widowControl/></w:pPr>' +
      '<w:r><w:t>On without value</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:widowControl w:val="0"/></w:pPr>' +
      '<w:r><w:t>Direct off</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:widowControl w:val="false"/></w:pPr>' +
      '<w:r><w:t>False off</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:widowControl w:val="bad"/></w:pPr>' +
      '<w:r><w:t>Malformed default</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>Default on</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body, styles }))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const widowOf = (text: string) =>
      paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text === text),
      )!.props.widowControl
    expect(widowOf('Inherited off')).toBe(false)
    expect(widowOf('Cleared by on')).toBe(true)
    expect(widowOf('On without value')).toBe(true)
    expect(widowOf('Direct off')).toBe(false)
    expect(widowOf('False off')).toBe(false)
    expect(widowOf('Malformed default')).toBe(true)
    expect(widowOf('Default on')).toBe(true)
  })

  it('reads startChars and endChars indent aliases from .docx paragraphs', async () => {
    const { document, notices } = await readDocx(loadFixture('character-indent-aliases.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const propsOf = (prefix: string) =>
      paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text.startsWith(prefix)),
      )!.props
    expect(propsOf('Start alias ')).toMatchObject({ indentLeft: 220, indentRight: 0 })
    expect(propsOf('Start two ')).toMatchObject({ indentLeft: 440, indentRight: 0 })
    expect(propsOf('End alias ')).toMatchObject({ indentLeft: 0, indentRight: 440 })
    expect(propsOf('End one ')).toMatchObject({ indentLeft: 0, indentRight: 220 })
    expect(propsOf('Left control ')).toMatchObject({ indentLeft: 220, indentRight: 0 })
    expect(propsOf('Right control ')).toMatchObject({ indentLeft: 0, indentRight: 440 })
    expect(propsOf('Start explicit ')).toMatchObject({ indentLeft: 440, indentRight: 0 })
    expect(propsOf('End explicit ')).toMatchObject({ indentLeft: 0, indentRight: 440 })
  })

  it('reads character indent aliases, precedence, fallback and invalid values', async () => {
    const body =
      '<w:p><w:pPr><w:ind w:startChars="100" w:left="720"/></w:pPr><w:r><w:t>Start wins</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:ind w:startChars="bad" w:left="720"/></w:pPr><w:r><w:t>Invalid start</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:ind w:startChars="-50" w:left="720"/></w:pPr><w:r><w:t>Negative start</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:ind w:endChars="100" w:right="720"/></w:pPr><w:r><w:t>End wins</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:ind w:endChars="bad" w:right="720"/></w:pPr><w:r><w:t>Invalid end</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:ind w:leftChars="200" w:startChars="100"/></w:pPr><w:r><w:t>Left wins</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:ind w:rightChars="200" w:endChars="100"/></w:pPr><w:r><w:t>Right wins</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body }))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const propsOf = (text: string) =>
      paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text === text),
      )!.props
    expect(propsOf('Start wins')).toMatchObject({ indentLeft: 220, indentRight: 0 })
    expect(propsOf('Invalid start')).toMatchObject({ indentLeft: 720 })
    expect(propsOf('Negative start')).toMatchObject({ indentLeft: 720 })
    expect(propsOf('End wins')).toMatchObject({ indentRight: 220 })
    expect(propsOf('Invalid end')).toMatchObject({ indentRight: 720 })
    expect(propsOf('Left wins')).toMatchObject({ indentLeft: 440 })
    expect(propsOf('Right wins')).toMatchObject({ indentRight: 440 })
  })

  it('reads fixture character-unit hanging indents across body, cells and stories', async () => {
    const { document, notices } = await readDocx(loadFixture('character-hanging-indents.docx'))
    expect(notices).toEqual([])
    const section = document.sections[0]
    const bodyParagraphs = section.blocks.flatMap((block) =>
      block.kind === 'paragraph'
        ? [block.paragraph]
        : block.table.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)),
    )
    const propsOf = (paragraphs: typeof bodyParagraphs, prefix: string) =>
      paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text.startsWith(prefix)),
      )!.props
    expect(propsOf(bodyParagraphs, 'Twip left ')).toMatchObject({
      indentLeft: 220,
      firstLine: -220,
    })
    expect(propsOf(bodyParagraphs, 'Wide left ')).toMatchObject({
      indentLeft: 220,
      firstLine: -220,
    })
    expect(propsOf(bodyParagraphs, 'Two chars ')).toMatchObject({
      indentLeft: 440,
      firstLine: -440,
    })
    expect(propsOf(bodyParagraphs, 'Char base one ')).toMatchObject({
      indentLeft: 440,
      firstLine: -220,
    })
    expect(propsOf(bodyParagraphs, 'Char base two ')).toMatchObject({
      indentLeft: 660,
      firstLine: -440,
    })
    expect(propsOf(bodyParagraphs, 'Twip control ')).toMatchObject({
      indentLeft: 720,
      firstLine: -360,
    })
    expect(propsOf(bodyParagraphs, 'Char twip control ')).toMatchObject({
      indentLeft: 220,
      firstLine: -360,
    })
    expect(propsOf(bodyParagraphs, 'Cell ')).toMatchObject({
      indentLeft: 440,
      firstLine: -220,
    })
    expect(propsOf(section.headers.default!.paragraphs, 'Header ')).toMatchObject({
      indentLeft: 440,
      firstLine: -220,
    })
    expect(propsOf(section.footers.default!.paragraphs, 'Footer ')).toMatchObject({
      indentLeft: 440,
      firstLine: -220,
    })
  })

  it('reads hangingChars inheritance, clearing and fallback behavior', async () => {
    const styles = DEFAULT_STYLES.replace(
      '</w:styles>',
      '<w:style w:type="paragraph" w:styleId="HangingStyle"><w:name w:val="HangingStyle"/>' +
        '<w:pPr><w:ind w:hangingChars="200"/></w:pPr></w:style></w:styles>',
    )
    const body =
      '<w:p><w:pPr><w:pStyle w:val="HangingStyle"/></w:pPr>' +
      '<w:r><w:t>Inherited hanging</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pStyle w:val="HangingStyle"/><w:ind w:leftChars="100"/></w:pPr>' +
      '<w:r><w:t>Inherited with leftChars</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pStyle w:val="HangingStyle"/><w:ind w:hanging="360"/></w:pPr>' +
      '<w:r><w:t>Cleared by hanging</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pStyle w:val="HangingStyle"/><w:ind w:firstLineChars="100"/></w:pPr>' +
      '<w:r><w:t>Cleared by firstLineChars</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:ind w:hangingChars="bad" w:firstLine="240"/></w:pPr>' +
      '<w:r><w:t>Malformed fallback</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:ind w:hangingChars="-50" w:firstLine="240"/></w:pPr>' +
      '<w:r><w:t>Negative fallback</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:ind w:firstLineChars="100" w:hangingChars="200"/></w:pPr>' +
      '<w:r><w:t>First line chars wins</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body, styles }))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const propsOf = (prefix: string) =>
      paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text.startsWith(prefix)),
      )!.props
    expect(propsOf('Inherited hanging')).toMatchObject({ indentLeft: 440, firstLine: -440 })
    expect(propsOf('Inherited with leftChars')).toMatchObject({
      indentLeft: 660,
      firstLine: -440,
    })
    expect(propsOf('Cleared by hanging')).toMatchObject({ indentLeft: 0, firstLine: -360 })
    expect(propsOf('Cleared by firstLineChars')).toMatchObject({
      indentLeft: 0,
      firstLine: 220,
    })
    expect(propsOf('Malformed fallback')).toMatchObject({ indentLeft: 0, firstLine: 240 })
    expect(propsOf('Negative fallback')).toMatchObject({ indentLeft: 0, firstLine: 240 })
    expect(propsOf('First line chars wins')).toMatchObject({ indentLeft: 0, firstLine: 220 })
  })

  it('reads fixture run character scaling across body, cells and stories', async () => {
    const { document, notices } = await readDocx(loadFixture('run-character-scaling.docx'))
    expect(notices).toEqual([])
    const bodyParagraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph'
        ? [block.paragraph]
        : block.table.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)),
    )
    const item = (paragraphs: typeof bodyParagraphs, text: string) =>
      paragraphs
        .flatMap((paragraph) => paragraph.items)
        .find((entry) => entry.kind === 'text' && entry.text === text)
    expect(item(bodyParagraphs, 'Expanded')).toMatchObject({
      style: { characterScale: 2, bold: true },
    })
    expect(item(bodyParagraphs, 'Condensed')).toMatchObject({
      style: { characterScale: 0.5, color: '#c00000' },
    })
    expect(item(bodyParagraphs, 'Body: ')?.style.characterScale).toBeUndefined()
    const wrapped = bodyParagraphs
      .flatMap((paragraph) => paragraph.items)
      .find((entry) => entry.kind === 'text' && entry.text.startsWith('Expanded scaled text'))
    expect(wrapped?.kind).toBe('text')
    if (wrapped?.kind !== 'text') return
    expect(wrapped.style.characterScale).toBe(2)
    expect(item(bodyParagraphs, 'Scaled cell')).toMatchObject({ style: { characterScale: 2 } })
    expect(item(document.sections[0].headers.default!.paragraphs, 'Scaled head')).toMatchObject({
      style: { characterScale: 1.5 },
    })
    expect(item(document.sections[0].footers.default!.paragraphs, 'Scaled foot')).toMatchObject({
      style: { characterScale: 0.75 },
    })
  })

  it('reads character scaling inheritance, clearing and invalid values', async () => {
    const body =
      '<w:p>' +
      '<w:r><w:rPr><w:w w:val="150"/></w:rPr><w:t>Expanded scale</w:t></w:r>' +
      '<w:r><w:rPr><w:w w:val="50"/></w:rPr><w:t xml:space="preserve"> Condensed scale</w:t></w:r>' +
      '<w:r><w:rPr><w:w w:val="100"/></w:rPr><w:t xml:space="preserve"> Normal 100</w:t></w:r>' +
      '<w:r><w:rPr><w:w w:val="bad"/></w:rPr><w:t xml:space="preserve"> Invalid scale</w:t></w:r>' +
      '<w:r><w:rPr><w:w w:val="0"/></w:rPr><w:t xml:space="preserve"> Zero scale</w:t></w:r>' +
      '<w:r><w:rPr><w:w w:val="700"/></w:rPr><w:t xml:space="preserve"> Too large</w:t></w:r>' +
      '<w:r><w:rPr><w:w w:val="200"/><w:spacing w:val="20"/></w:rPr>' +
      '<w:t xml:space="preserve"> Scaled spacing</w:t></w:r>' +
      '</w:p>'
    const styles = DEFAULT_STYLES.replace(
      '</w:styles>',
      '<w:style w:type="paragraph" w:styleId="ScaledStyle"><w:name w:val="ScaledStyle"/>' +
        '<w:rPr><w:w w:val="150"/></w:rPr></w:style></w:styles>',
    )
    const styledBody =
      body +
      '<w:p><w:pPr><w:pStyle w:val="ScaledStyle"/></w:pPr>' +
      '<w:r><w:t>Inherited scale</w:t></w:r>' +
      '<w:r><w:rPr><w:w w:val="100"/></w:rPr><w:t>Cleared scale</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body: styledBody, styles }))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const item = (text: string) =>
      paragraphs
        .flatMap((paragraph) => paragraph.items)
        .find((entry) => entry.kind === 'text' && entry.text === text)
    expect(item('Expanded scale')).toMatchObject({ style: { characterScale: 1.5 } })
    expect(item(' Condensed scale')).toMatchObject({ style: { characterScale: 0.5 } })
    expect(item(' Normal 100')?.style.characterScale).toBeUndefined()
    expect(item(' Invalid scale')?.style.characterScale).toBeUndefined()
    expect(item(' Zero scale')?.style.characterScale).toBeUndefined()
    expect(item(' Too large')?.style.characterScale).toBeUndefined()
    expect(item(' Scaled spacing')).toMatchObject({
      style: { characterScale: 2, letterSpacingPt: 1 },
    })
    expect(item('Inherited scale')).toMatchObject({ style: { characterScale: 1.5 } })
    expect(item('Cleared scale')?.style.characterScale).toBeUndefined()
  })

  it('reads fixture table cells wrapped in content controls', async () => {
    const { document, notices } = await readDocx(loadFixture('table-cell-content-controls.docx'))
    expect(notices).toEqual([])
    const table = document.sections[0].blocks.find((block) => block.kind === 'table')
    expect(table?.kind).toBe('table')
    if (table?.kind !== 'table') return
    const rowTexts = table.table.rows.map((row) =>
      row.cells.map((cell) =>
        cell.paragraphs[0].items
          .flatMap((item) => (item.kind === 'text' ? [item.text] : []))
          .join(''),
      ),
    )
    expect(rowTexts).toEqual([
      ['Row one A.', 'Row one B.'],
      ['Controlled cell A.', 'Cell B.'],
      ['Row three A.', 'Controlled cell B.'],
      ['Nested controlled A.', 'Cell D.'],
    ])
  })

  it('reads fixture block and table customXml wrappers', async () => {
    const { document, notices } = await readDocx(loadFixture('block-customxml-wrappers.docx'))
    expect(notices).toEqual([])
    const section = document.sections[0]
    const textOf = (items: unknown[]) =>
      (items as Array<{ kind: string; text?: string }>)
        .flatMap((item) => (item.kind === 'text' ? [item.text ?? ''] : []))
        .join('')
    const bodyParagraphs = section.blocks
      .filter(
        (block): block is Extract<typeof block, { kind: 'paragraph' }> =>
          block.kind === 'paragraph',
      )
      .map((block) => block.paragraph)
    const bodyTexts = bodyParagraphs.map((paragraph) => textOf(paragraph.items))
    expect(bodyTexts).toEqual([
      'Before custom xml blocks.',
      'Body wrapped paragraph.',
      'Nested wrapped paragraph.',
      'Before wrapped table.',
      'After custom xml wrappers.',
    ])
    expect(textOf(section.headers.default!.paragraphs[0].items)).toBe('Head: wrapped header.')
    expect(textOf(section.headers.default!.paragraphs[1].items)).toBe('Head: ordinary header.')
    expect(textOf(section.footers.default!.paragraphs[0].items)).toBe('Foot: ordinary footer.')
    expect(textOf(section.footers.default!.paragraphs[1].items)).toBe('Foot: wrapped footer.')
    const tables = section.blocks.filter(
      (block): block is Extract<typeof block, { kind: 'table' }> => block.kind === 'table',
    )
    expect(tables).toHaveLength(2)
    const rowTexts = tables[0].table.rows.map((row) =>
      row.cells.map((cell) => textOf(cell.paragraphs[0].items)),
    )
    expect(rowTexts).toEqual([
      ['Row one A.', 'Row one B.'],
      ['Wrapped row A.', 'Wrapped row B.'],
      ['Wrapped cell A.', 'Cell B.'],
      ['Wrapped cell text.', 'Cell D.'],
    ])
    expect(tables[1].table.rows).toHaveLength(1)
    expect(textOf(tables[1].table.rows[0].cells[0].paragraphs[0].items)).toBe(
      'Table wrapped in custom xml.',
    )
  })

  it('reads fixture inline smartTag and customXml wrapper runs', async () => {
    const { document, notices } = await readDocx(loadFixture('inline-wrapper-elements.docx'))
    expect(notices).toEqual([])
    const section = document.sections[0]
    const textOf = (items: unknown[]) =>
      (items as Array<{ kind: string; text?: string }>)
        .flatMap((item) => (item.kind === 'text' ? [item.text ?? ''] : []))
        .join('')
    const bodyTexts = section.blocks
      .filter(
        (block): block is Extract<typeof block, { kind: 'paragraph' }> =>
          block.kind === 'paragraph',
      )
      .map((block) => textOf(block.paragraph.items))
    expect(bodyTexts).toContain('Inline: smart text and custom text after.')
    expect(textOf(section.headers.default!.paragraphs[0].items)).toBe('Head: head smart')
    expect(textOf(section.footers.default!.paragraphs[0].items)).toBe('Foot: foot custom')
    const table = section.blocks.find((block) => block.kind === 'table')
    expect(table?.kind).toBe('table')
    if (table?.kind !== 'table') return
    expect(textOf(table.table.rows[0].cells[0].paragraphs[0].items)).toBe(
      'Cell: cell smart cell custom',
    )
  })

  it('draws .docx smartTag wrapped body paragraphs and tables', async () => {
    const smart = (content: string) =>
      `<w:smartTag w:uri="urn:opendoc:test" w:element="block">` +
      '<w:smartTagPr><w:attr w:name="kind" w:val="block"/></w:smartTagPr>' +
      `${content}</w:smartTag>`
    const wrappedTable = tableXml([tableRow([tableCell(textParagraph('Wrapped table cell.'))])], {
      grid: [4000],
      tblPr: '<w:tblW w:w="4000" w:type="dxa"/><w:tblLayout w:type="fixed"/>',
    })
    const body =
      textParagraph('Before wrappers.') +
      smart(textParagraph('Wrapped body paragraph.')) +
      smart(smart(textParagraph('Nested wrapped paragraph.'))) +
      smart(wrappedTable) +
      textParagraph('After wrappers.')
    const { document, notices } = await readDocx(buildDocx({ body }))
    expect(notices).toEqual([])
    const textOf = (items: Array<{ kind: string; text?: string }>) =>
      items.flatMap((item) => (item.kind === 'text' ? [item.text ?? ''] : [])).join('')
    const texts = document.sections[0].blocks.flatMap((block) => {
      if (block.kind === 'paragraph') return [textOf(block.paragraph.items)]
      if (block.kind === 'table') {
        return [textOf(block.table.rows[0].cells[0].paragraphs[0].items)]
      }
      return []
    })
    expect(texts).toEqual([
      'Before wrappers.',
      'Wrapped body paragraph.',
      'Nested wrapped paragraph.',
      'Wrapped table cell.',
      'After wrappers.',
    ])
  })

  it('draws .docx smartTag wrapped table rows and cells', async () => {
    const smart = (content: string) =>
      `<w:smartTag w:uri="urn:opendoc:test" w:element="tag">` +
      '<w:smartTagPr><w:attr w:name="kind" w:val="tag"/></w:smartTagPr>' +
      `${content}</w:smartTag>`
    const rows = [
      tableRow([tableCell(textParagraph('Row one A.')), tableCell(textParagraph('Row one B.'))]),
      smart(
        tableRow([
          tableCell(textParagraph('Wrapped row A.')),
          tableCell(textParagraph('Wrapped row B.')),
        ]),
      ),
      tableRow([
        smart(tableCell(textParagraph('Wrapped cell A.'))),
        tableCell(textParagraph('Cell B.')),
      ]),
      tableRow([
        tableCell(smart(textParagraph('Wrapped cell text.'))),
        tableCell(textParagraph('Cell D.')),
      ]),
    ]
    const body = tableXml(rows, {
      grid: [3000, 3000],
      tblPr: '<w:tblW w:w="6000" w:type="dxa"/><w:tblLayout w:type="fixed"/>',
    })
    const { document, notices } = await readDocx(buildDocx({ body }))
    expect(notices).toEqual([])
    const block = document.sections[0].blocks[0]
    expect(block.kind).toBe('table')
    if (block.kind !== 'table') return
    const textOf = (items: Array<{ kind: string; text?: string }>) =>
      items.flatMap((item) => (item.kind === 'text' ? [item.text ?? ''] : [])).join('')
    expect(
      block.table.rows.map((row) => row.cells.map((cell) => textOf(cell.paragraphs[0].items))),
    ).toEqual([
      ['Row one A.', 'Row one B.'],
      ['Wrapped row A.', 'Wrapped row B.'],
      ['Wrapped cell A.', 'Cell B.'],
      ['Wrapped cell text.', 'Cell D.'],
    ])
  })

  it('draws .docx smartTag wrapped story paragraphs', async () => {
    const smart = (content: string) =>
      `<w:smartTag w:uri="urn:opendoc:test" w:element="story">` +
      '<w:smartTagPr><w:attr w:name="kind" w:val="story"/></w:smartTagPr>' +
      `${content}</w:smartTag>`
    const headerXml = headerFooterXml(
      'header',
      smart(textParagraph('Wrapped header.')) + textParagraph('Plain header.'),
    )
    const footerXml = headerFooterXml(
      'footer',
      textParagraph('Plain footer.') + smart(textParagraph('Wrapped footer.')),
    )
    const { document, notices } = await readDocx(
      buildDocx({ body: textParagraph('Body.'), headerXml, footerXml }),
    )
    expect(notices).toEqual([])
    const textOf = (items: Array<{ kind: string; text?: string }>) =>
      items.flatMap((item) => (item.kind === 'text' ? [item.text ?? ''] : [])).join('')
    const section = document.sections[0]
    expect(section.headers.default!.paragraphs.map((paragraph) => textOf(paragraph.items))).toEqual(
      ['Wrapped header.', 'Plain header.'],
    )
    expect(section.footers.default!.paragraphs.map((paragraph) => textOf(paragraph.items))).toEqual(
      ['Plain footer.', 'Wrapped footer.'],
    )
  })

  it('reads fixture table rows wrapped in content controls', async () => {
    const { document, notices } = await readDocx(loadFixture('table-row-content-controls.docx'))
    expect(notices).toEqual([])
    const table = document.sections[0].blocks.find((block) => block.kind === 'table')
    expect(table?.kind).toBe('table')
    if (table?.kind !== 'table') return
    const rows = table.table.rows
    expect(rows).toHaveLength(3)
    const rowTexts = rows.map((row) =>
      row.cells.map((cell) =>
        cell.paragraphs[0].items
          .flatMap((item) => (item.kind === 'text' ? [item.text] : []))
          .join(''),
      ),
    )
    expect(rowTexts[0]).toEqual(['Row one A', 'Row one B'])
    expect(rowTexts[1]).toEqual(['Row two A', 'Row two B'])
    expect(rowTexts[2]).toEqual(['Row three A', 'Row three B'])
  })

  it('reads fixture content controls transparently without notices', async () => {
    const { document, notices } = await readDocx(loadFixture('content-controls.docx'))
    expect(notices).toEqual([])
    const section = document.sections[0]
    const paragraphText = (items: Array<{ kind: string; text?: string }>) =>
      items.flatMap((item) => (item.kind === 'text' ? [item.text ?? ''] : [])).join('')
    const bodyParagraphs = section.blocks
      .filter(
        (block): block is Extract<typeof block, { kind: 'paragraph' }> =>
          block.kind === 'paragraph',
      )
      .map((block) => block.paragraph)
    const bodyTexts = bodyParagraphs.map((paragraph) => paragraphText(paragraph.items))
    expect(bodyTexts).toContain('Before content controls.')
    expect(bodyTexts).toContain('Body controlled paragraph.')
    expect(bodyTexts).toContain('Inline: inside control after.')
    expect(bodyTexts).toContain('After content controls.')
    expect(paragraphText(section.headers.default!.paragraphs[0].items)).toBe(
      'Header controlled paragraph.',
    )
    expect(paragraphText(section.footers.default!.paragraphs[0].items)).toBe(
      'Footer controlled paragraph.',
    )
    const table = section.blocks.find((block) => block.kind === 'table')
    expect(table?.kind).toBe('table')
    if (table?.kind !== 'table') return
    expect(paragraphText(table.table.rows[0].cells[0].paragraphs[0].items)).toBe(
      'Cell controlled paragraph.',
    )
  })

  it('reads fixture character-unit right indents', async () => {
    const { document, notices } = await readDocx(loadFixture('character-right-indents.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks
      .filter(
        (block): block is Extract<typeof block, { kind: 'paragraph' }> =>
          block.kind === 'paragraph',
      )
      .map((block) => block.paragraph)
    const propsOf = (prefix: string) =>
      paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text.startsWith(prefix)),
      )!.props
    expect(propsOf('Before right').indentRight).toBe(0)
    expect(propsOf('RightChars:').indentRight).toBe(440)
    expect(propsOf('RightTwips:').indentRight).toBe(1000)
    expect(propsOf('RightBoth:').indentRight).toBe(440)
    expect(propsOf('StyledRight:').indentRight).toBe(440)
    expect(propsOf('After right').indentRight).toBe(0)
  })

  it('reads fixture list label suffix justification metadata', async () => {
    const { document, notices } = await readDocx(
      loadFixture('list-label-suffix-justification.docx'),
    )
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks
      .filter(
        (block): block is Extract<typeof block, { kind: 'paragraph' }> =>
          block.kind === 'paragraph',
      )
      .map((block) => block.paragraph)
    const propsOf = (text: string) =>
      paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text === text),
      )!.props
    expect(propsOf('Left space marker.').numberingMarker).toBeUndefined()
    expect(propsOf('Center space marker.').numberingMarker).toMatchObject({
      text: '1. ',
      justify: 'center',
    })
    expect(propsOf('Right space marker.').numberingMarker).toMatchObject({
      text: '1. ',
      justify: 'right',
    })
    expect(propsOf('Left nothing marker.').numberingMarker).toBeUndefined()
    expect(propsOf('Center nothing marker.').numberingMarker).toMatchObject({
      text: '1.',
      justify: 'center',
    })
    expect(propsOf('Right nothing marker.').numberingMarker).toMatchObject({
      text: '1.',
      justify: 'right',
    })
  })

  it('reads fixture character-unit left and first-line indents', async () => {
    const { document, notices } = await readDocx(loadFixture('character-indent-units.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks
      .filter(
        (block): block is Extract<typeof block, { kind: 'paragraph' }> =>
          block.kind === 'paragraph',
      )
      .map((block) => block.paragraph)
    const propsOf = (prefix: string) =>
      paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text.startsWith(prefix)),
      )!.props
    expect(propsOf('Before character')).toMatchObject({ indentLeft: 0, firstLine: 0 })
    expect(propsOf('First line chars')).toMatchObject({ indentLeft: 0, firstLine: 440 })
    expect(propsOf('Chars override twips')).toMatchObject({ indentLeft: 0, firstLine: 440 })
    expect(propsOf('Left chars text')).toMatchObject({ indentLeft: 440, firstLine: 0 })
    expect(propsOf('Styled chars indent')).toMatchObject({ indentLeft: 440, firstLine: 0 })
    expect(propsOf('Twip first line')).toMatchObject({ indentLeft: 0, firstLine: 440 })
    expect(propsOf('Big run firstLineChars')).toMatchObject({ indentLeft: 0, firstLine: 440 })
    expect(propsOf('Wrapped chars')).toMatchObject({ indentLeft: 0, firstLine: 440 })
  })

  it('reads fixture table row grid offsets into cell columns', async () => {
    const { document, notices } = await readDocx(loadFixture('table-grid-offsets.docx'))
    expect(notices).toEqual([])
    const table = document.sections[0].blocks.find((block) => block.kind === 'table')
    expect(table?.kind).toBe('table')
    if (table?.kind !== 'table') return
    const rows = table.table.rows
    expect(rows).toHaveLength(3)
    expect(rows[0].cells.map((cell) => cell.colStart)).toEqual([0, 1])
    expect(rows[1].cells).toHaveLength(1)
    expect(rows[1].cells[0].colStart).toBe(1)
    expect(rows[2].cells).toHaveLength(1)
    expect(rows[2].cells[0].colStart).toBe(0)
  })

  it('reads fixture list label justification and marker metadata', async () => {
    const { document, notices } = await readDocx(loadFixture('list-label-justification.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks
      .filter(
        (block): block is Extract<typeof block, { kind: 'paragraph' }> =>
          block.kind === 'paragraph',
      )
      .map((block) => block.paragraph)
    const paragraphOf = (text: string) =>
      paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text === text),
      )!
    const left = paragraphOf('Left marker text.')
    const center = paragraphOf('Center marker text.')
    const right = paragraphOf('Right marker text.')
    expect(left.props.numberingMarker).toBeUndefined()
    expect(center.props.numberingMarker).toMatchObject({ text: '1.', justify: 'center' })
    expect(right.props.numberingMarker).toMatchObject({ text: '1.', justify: 'right' })
    expect(center.props.indentLeft).toBe(1440)
    expect(center.props.firstLine).toBe(-720)
    expect(right.props.numberingMarker?.style.family).toBe('Calibri')
    expect(center.props.numberingMarker?.justify).not.toBe('left')
  })

  it('reads fixture thick and heavy underline runs in body, cells and stories', async () => {
    const { document, notices } = await readDocx(loadFixture('heavy-underlines.docx'))
    expect(notices).toEqual([])
    const section = document.sections[0]
    const bodyParagraphs = section.blocks
      .filter(
        (block): block is Extract<typeof block, { kind: 'paragraph' }> =>
          block.kind === 'paragraph',
      )
      .map((block) => block.paragraph)
    const runOf = (paragraphs: typeof bodyParagraphs, text: string) =>
      paragraphs
        .flatMap((paragraph) => paragraph.items)
        .find((item) => item.kind === 'text' && item.text === text)
    const bodyRun = (text: string) => {
      const item = runOf(bodyParagraphs, text)
      expect(item?.kind).toBe('text')
      return item?.kind === 'text' ? item.style : undefined
    }
    expect(bodyRun('thick wording')).toMatchObject({
      underline: true,
      underlineThickness: 'heavy',
    })
    expect(bodyRun('thick wording')?.underlineStyle).toBeUndefined()
    expect(bodyRun('heavy dotted')).toMatchObject({
      underline: true,
      underlineStyle: 'dotted',
      underlineThickness: 'heavy',
    })
    expect(bodyRun('heavy dashed')).toMatchObject({
      underline: true,
      underlineStyle: 'dashed',
      underlineThickness: 'heavy',
    })
    expect(bodyRun('heavy long')).toMatchObject({
      underline: true,
      underlineStyle: 'dashed',
      underlineThickness: 'heavy',
    })
    expect(bodyRun('heavy wavy')).toMatchObject({
      underline: true,
      underlineStyle: 'wavy',
      underlineThickness: 'heavy',
    })
    for (const [text, style] of [
      ['dotted', 'dotted'],
      ['dashed', 'dashed'],
      ['wavy', 'wavy'],
    ] as const) {
      expect(bodyRun(text)).toMatchObject({ underline: true, underlineStyle: style })
      expect(bodyRun(text)?.underlineThickness).toBeUndefined()
    }
    const headerRun = section.headers.default!.paragraphs[0].items.find(
      (item) => item.kind === 'text' && item.text === 'header dashed',
    )
    expect(headerRun?.kind).toBe('text')
    if (headerRun?.kind !== 'text') return
    expect(headerRun.style).toMatchObject({
      underlineStyle: 'dashed',
      underlineThickness: 'heavy',
      underlineColor: '#0000ff',
    })
    const footerRun = section.footers.default!.paragraphs[0].items.find(
      (item) => item.kind === 'text' && item.text === 'footer wavy',
    )
    expect(footerRun?.kind).toBe('text')
    if (footerRun?.kind !== 'text') return
    expect(footerRun.style).toMatchObject({
      underlineStyle: 'wavy',
      underlineThickness: 'heavy',
      underlineColor: '#00b050',
    })
    const table = section.blocks.find((block) => block.kind === 'table')
    expect(table?.kind).toBe('table')
    if (table?.kind !== 'table') return
    const cellRun = table.table.rows[0].cells[0].paragraphs[0].items.find(
      (item) => item.kind === 'text' && item.text === 'cell thick',
    )
    expect(cellRun?.kind).toBe('text')
    if (cellRun?.kind !== 'text') return
    expect(cellRun.style).toMatchObject({
      underline: true,
      underlineThickness: 'heavy',
      underlineColor: '#ff0000',
    })
  })

  it('reads fixture words underline runs in body, cells and stories', async () => {
    const { document, notices } = await readDocx(loadFixture('words-underline.docx'))
    expect(notices).toEqual([])
    const section = document.sections[0]
    const bodyParagraphs = section.blocks
      .filter(
        (block): block is Extract<typeof block, { kind: 'paragraph' }> =>
          block.kind === 'paragraph',
      )
      .map((block) => block.paragraph)
    const runOf = (paragraphs: typeof bodyParagraphs, text: string) =>
      paragraphs
        .flatMap((paragraph) => paragraph.items)
        .find((item) => item.kind === 'text' && item.text === text)
    const bodyRun = runOf(bodyParagraphs, 'one two three')
    expect(bodyRun?.kind).toBe('text')
    if (bodyRun?.kind !== 'text') return
    expect(bodyRun.style).toMatchObject({
      underline: true,
      underlineWords: true,
      underlineColor: '#ff0000',
    })
    const singleRun = runOf(bodyParagraphs, 'plain underlined')
    expect(singleRun?.kind).toBe('text')
    if (singleRun?.kind !== 'text') return
    expect(singleRun.style.underline).toBe(true)
    expect(singleRun.style.underlineWords).toBeUndefined()
    const headerRun = section.headers.default!.paragraphs[0].items.find(
      (item) => item.kind === 'text' && item.text === 'two words',
    )
    expect(headerRun?.kind).toBe('text')
    if (headerRun?.kind !== 'text') return
    expect(headerRun.style).toMatchObject({ underlineWords: true, underlineColor: '#0000ff' })
    const footerRun = section.footers.default!.paragraphs[0].items.find(
      (item) => item.kind === 'text' && item.text === 'two words',
    )
    expect(footerRun?.kind).toBe('text')
    if (footerRun?.kind !== 'text') return
    expect(footerRun.style.underlineWords).toBe(true)
    const table = section.blocks.find((block) => block.kind === 'table')
    expect(table?.kind).toBe('table')
    if (table?.kind !== 'table') return
    const cellRun = table.table.rows[0].cells[0].paragraphs[0].items.find(
      (item) => item.kind === 'text' && item.text === 'two words',
    )
    expect(cellRun?.kind).toBe('text')
    if (cellRun?.kind !== 'text') return
    expect(cellRun.style).toMatchObject({ underlineWords: true, underlineColor: '#00b050' })
  })

  it('reads fixture justified and distributed paragraph alignment', async () => {
    const { document, notices } = await readDocx(loadFixture('distribute-alignment.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks
      .filter(
        (block): block is Extract<typeof block, { kind: 'paragraph' }> =>
          block.kind === 'paragraph',
      )
      .map((block) => block.paragraph)
    const textOf = (paragraph: (typeof paragraphs)[number]) =>
      paragraph.items.flatMap((item) => (item.kind === 'text' ? [item.text] : [])).join('')
    expect(paragraphs.find((paragraph) => textOf(paragraph).startsWith('Both:'))?.props.align).toBe(
      'justify',
    )
    expect(
      paragraphs.find((paragraph) => textOf(paragraph).startsWith('Distribute:'))?.props.align,
    ).toBe('distribute')
    expect(
      paragraphs.find((paragraph) => textOf(paragraph) === 'After distribute.')?.props.align,
    ).toBe('left')
  })

  it('reads fixture keep-with-next headings before tables', async () => {
    const { document, notices } = await readDocx(loadFixture('keep-next-table-chain.docx'))
    expect(notices).toEqual([])
    const blocks = document.sections[0].blocks
    const heading = blocks.find(
      (block) =>
        block.kind === 'paragraph' &&
        block.paragraph.items.some(
          (item) => item.kind === 'text' && item.text === 'Heading 1 keeps next.',
        ),
    )
    expect(heading?.kind).toBe('paragraph')
    if (heading?.kind !== 'paragraph') return
    expect(heading.paragraph.props.keepNext).toBe(true)
    expect(blocks[blocks.length - 2].kind).toBe('table')
  })

  it('reads fixture left and top page gutters', async () => {
    const left = await readDocx(loadFixture('gutter-left.docx'))
    expect(left.notices).toEqual([])
    expect(left.document.sections[0].page).toMatchObject({
      widthTwips: 12240,
      heightTwips: 15840,
      marginTop: 1440,
      marginRight: 1440,
      marginBottom: 1440,
      marginLeft: 2160,
      headerDistanceTwips: 708,
      footerDistanceTwips: 708,
    })
    const top = await readDocx(loadFixture('gutter-top.docx'))
    expect(top.notices).toEqual([])
    expect(top.document.sections[0].page).toMatchObject({
      widthTwips: 12240,
      heightTwips: 15840,
      marginTop: 2160,
      marginRight: 1440,
      marginBottom: 1440,
      marginLeft: 1440,
      headerDistanceTwips: 1428,
      footerDistanceTwips: 708,
    })
  })

  it('reads fixture text and margin page border offsets', async () => {
    const { document, notices } = await readDocx(loadFixture('page-border-text-offset.docx'))
    expect(notices).toEqual([])
    expect(document.sections).toHaveLength(2)
    expect(document.sections[0].pageBorders?.offsetFrom).toBe('text')
    expect(document.sections[0].pageBorders?.top).toMatchObject({
      style: 'single',
      widthEighths: 8,
      color: '#ff0000',
      spacePt: 24,
    })
    expect(document.sections[1].pageBorders?.offsetFrom).toBe('text')
    expect(document.sections[1].pageBorders?.left).toMatchObject({
      style: 'single',
      widthEighths: 8,
      color: '#0000ff',
      spacePt: 24,
    })
  })

  it('reads fixture heavy and middle-dot tab leaders', async () => {
    const { document, notices } = await readDocx(loadFixture('extended-tab-leaders.docx'))
    expect(notices).toEqual([])
    const section = document.sections[0]
    const paragraphs = section.blocks
      .filter(
        (block): block is Extract<typeof block, { kind: 'paragraph' }> =>
          block.kind === 'paragraph',
      )
      .map((block) => block.paragraph)
    const firstText = (paragraph: (typeof paragraphs)[number]) =>
      paragraph.items.find((item) => item.kind === 'text')?.text
    const leader = (text: string) =>
      paragraphs.find((paragraph) => firstText(paragraph) === text)?.props.tabs[0]?.leader
    expect(leader('Body heavy')).toBe('heavy')
    expect(leader('Body middle')).toBe('middleDot')
    expect(leader('Body dots')).toBe('dot')
    expect(leader('Body hyphens')).toBe('hyphen')
    expect(leader('Body underscores')).toBe('underscore')
    expect(section.headers.default!.paragraphs[0].props.tabs[0]?.leader).toBe('heavy')
    expect(section.headers.default!.paragraphs[1].props.tabs[0]?.leader).toBe('middleDot')
    expect(section.footers.default!.paragraphs[0].props.tabs[0]?.leader).toBe('heavy')
    expect(section.footers.default!.paragraphs[1].props.tabs[0]?.leader).toBe('middleDot')
    const table = section.blocks.find((block) => block.kind === 'table')
    expect(table?.kind).toBe('table')
    if (table?.kind !== 'table') return
    expect(table.table.rows[0].cells[0].paragraphs[0].props.tabs[0]?.leader).toBe('heavy')
    expect(table.table.rows[0].cells[0].paragraphs[1].props.tabs[0]?.leader).toBe('middleDot')
  })

  it('reads fixture contextual spacing flags and paragraph style ids', async () => {
    const { document, notices } = await readDocx(loadFixture('contextual-spacing.docx'))
    expect(notices).toEqual([])
    const section = document.sections[0]
    expect(section.headers.default!.paragraphs[0].props.contextualSpacing).toBe(true)
    expect(section.headers.default!.paragraphs[1].props.contextualSpacing).toBe(true)
    expect(section.footers.default!.paragraphs[0].props.contextualSpacing).toBe(true)
    const paragraphs = section.blocks
      .filter(
        (block): block is Extract<typeof block, { kind: 'paragraph' }> =>
          block.kind === 'paragraph',
      )
      .map((block) => block.paragraph)
    const textOf = (paragraph: (typeof paragraphs)[number]) =>
      paragraph.items.flatMap((item) => (item.kind === 'text' ? [item.text] : [])).join('')
    const find = (text: string) => paragraphs.find((paragraph) => textOf(paragraph) === text)
    const normalOne = find('Body normal one.')
    const contextOnly = find('Context after only.')
    const tightOne = find('Tight style one.')
    const tightCleared = find('Tight style cleared.')
    expect(normalOne?.props.contextualSpacing).toBe(false)
    expect(contextOnly?.props.contextualSpacing).toBe(true)
    expect(tightOne?.props.contextualSpacing).toBe(true)
    expect(tightCleared?.props.contextualSpacing).toBe(false)
    expect(normalOne?.props.paragraphStyleId).toBe(contextOnly?.props.paragraphStyleId)
    expect(tightOne?.props.paragraphStyleId).toBe('Tight')
    expect(normalOne?.props.paragraphStyleId).not.toBe(tightOne?.props.paragraphStyleId)
    const table = section.blocks.find((block) => block.kind === 'table')
    expect(table?.kind).toBe('table')
    if (table?.kind !== 'table') return
    expect(table.table.rows[0].cells[0].paragraphs[0].props.contextualSpacing).toBe(true)
  })

  it('reads fixture keep-with-next and keep-lines paragraph flags', async () => {
    const { document, notices } = await readDocx(loadFixture('keep-with-next-and-lines.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks
      .filter(
        (block): block is Extract<typeof block, { kind: 'paragraph' }> =>
          block.kind === 'paragraph',
      )
      .map((block) => block.paragraph)
    const textOf = (paragraph: (typeof paragraphs)[number]) =>
      paragraph.items.flatMap((item) => (item.kind === 'text' ? [item.text] : [])).join('')
    const find = (prefix: string) =>
      paragraphs.find((paragraph) => textOf(paragraph).startsWith(prefix))
    expect(find('F28 filler')?.props).toMatchObject({ keepNext: false, keepLines: false })
    expect(find('Keep next heading.')?.props).toMatchObject({ keepNext: true, keepLines: false })
    expect(find('After keep next.')?.props).toMatchObject({ keepNext: false, keepLines: false })
    expect(find('Chain one')?.props.keepNext).toBe(true)
    expect(find('Chain two')?.props.keepNext).toBe(true)
    expect(find('Chain three')?.props.keepNext).toBe(false)
    expect(find('Keep lines paragraph')?.props).toMatchObject({ keepNext: false, keepLines: true })
    expect(find('Cleared keep lines.')?.props.keepLines).toBe(false)
  })

  it('reads fixture paragraph borders in table cells and stories', async () => {
    const { document, notices } = await readDocx(loadFixture('paragraph-borders-stories.docx'))
    expect(notices).toEqual([])
    const section = document.sections[0]
    expect(section.headers.default!.paragraphs[0].props.borders?.top).toMatchObject({
      style: 'single',
      widthEighths: 8,
      color: '#ff0000',
      spacePt: 4,
    })
    expect(section.footers.default!.paragraphs[0].props.borders?.left).toMatchObject({
      style: 'dashed',
      widthEighths: 8,
      color: '#00b050',
      spacePt: 4,
    })
    const table = section.blocks.find((block) => block.kind === 'table')
    expect(table?.kind).toBe('table')
    if (table?.kind !== 'table') return
    const cellParagraph = table.table.rows[0].cells[0].paragraphs[0]
    expect(cellParagraph.props.borders?.bottom).toMatchObject({
      style: 'dotted',
      widthEighths: 8,
      color: '#0000ff',
      spacePt: 4,
    })
  })

  it('reads fixture styled page borders from section properties', async () => {
    const { document, notices } = await readDocx(loadFixture('page-border-styles.docx'))
    expect(notices).toEqual([])
    expect(document.sections).toHaveLength(3)
    expect(document.sections[0].pageBorders?.top).toMatchObject({
      style: 'dashed',
      widthEighths: 8,
      color: '#ff0000',
      spacePt: 24,
    })
    expect(document.sections[1].pageBorders?.left).toMatchObject({
      style: 'dotted',
      widthEighths: 8,
      color: '#00b050',
      spacePt: 24,
    })
    expect(document.sections[2].pageBorders?.bottom).toMatchObject({
      style: 'double',
      widthEighths: 8,
      color: '#0000ff',
      spacePt: 24,
    })
  })

  it('reads fixture solid page borders from section properties', async () => {
    const { document, notices } = await readDocx(loadFixture('page-borders.docx'))
    expect(notices).toEqual([])
    expect(document.sections).toHaveLength(1)
    expect(document.sections[0].pageBorders).toEqual({
      offsetFrom: 'page',
      top: { style: 'single', widthEighths: 8, color: '#ff0000', spacePt: 24 },
      left: { style: 'single', widthEighths: 8, color: '#ff0000', spacePt: 24 },
      bottom: { style: 'single', widthEighths: 8, color: '#ff0000', spacePt: 24 },
      right: { style: 'single', widthEighths: 8, color: '#ff0000', spacePt: 24 },
    })
  })

  it('reads fixture table indents and alignments', async () => {
    const { document, notices } = await readDocx(loadFixture('table-indent.docx'))
    expect(notices).toEqual([])
    const tables = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'table' ? [block.table] : [],
    )
    expect(tables).toHaveLength(3)
    expect(tables[0]).toMatchObject({ alignment: 'left', indentTwips: 720 })
    expect(tables[1]).toMatchObject({ alignment: 'center', indentTwips: 720 })
    expect(tables[2]).toMatchObject({ alignment: 'right', indentTwips: 720 })
  })

  it('ignores invalid table indent values', async () => {
    const body =
      '<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/>' +
      '<w:tblInd w:w="invalid" w:type="dxa"/></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>' +
      '<w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>' +
      '<w:p><w:r><w:t>Invalid indent.</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    const { document, notices } = await readDocx(buildDocx({ body }))
    expect(notices).toEqual([])
    const table = document.sections[0].blocks[0]
    if (table.kind !== 'table') throw new Error('expected a table block')
    expect(table.table.indentTwips).toBeUndefined()
    expect(table.table.alignment).toBeUndefined()
  })

  it('reads table cell border nil and none clearing overrides', async () => {
    const { document, notices } = await readDocx(loadFixture('cell-border-clearing.docx'))
    expect(notices).toEqual([])
    const tables = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'table' ? [block.table] : [],
    )
    expect(tables).toHaveLength(2)
    const a = tables[0].rows[0].cells[0].borders
    expect(a.top).toBeUndefined()
    expect(a.left).toBeUndefined()
    expect(a.bottom).toMatchObject({ style: 'single', widthEighths: 12, color: '#ff0000' })
    expect(a.right).toMatchObject({ style: 'single', widthEighths: 12, color: '#ff0000' })
    const b = tables[0].rows[0].cells[1].borders
    expect(b.top).toBeDefined()
    expect(b.left).toBeDefined()
    expect(b.bottom).toBeDefined()
    expect(b.right).toBeDefined()
    const c = tables[0].rows[1].cells[0].borders
    expect(c.top).toBeDefined()
    expect(c.left).toBeDefined()
    expect(c.bottom).toBeDefined()
    expect(c.right).toBeDefined()
    const d = tables[0].rows[1].cells[1].borders
    expect(d.top).toBeDefined()
    expect(d.left).toBeDefined()
    expect(d.bottom).toBeUndefined()
    expect(d.right).toBeUndefined()
    for (const row of tables[1].rows) {
      for (const cell of row.cells) {
        expect(cell.borders.top).toBeDefined()
        expect(cell.borders.left).toBeDefined()
        expect(cell.borders.bottom).toBeDefined()
        expect(cell.borders.right).toBeDefined()
      }
    }
  })

  it('reads fixture row table property exception borders and margins', async () => {
    const { document, notices } = await readDocx(loadFixture('row-table-property-exceptions.docx'))
    expect(notices).toEqual([])
    const tables = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'table' ? [block.table] : [],
    )
    expect(tables).toHaveLength(1)
    const [base, exceptRow, last] = tables[0].rows
    expect(tables[0].rows).toHaveLength(3)
    expect(base.cells[0].borders.top?.color).toBe('#ff0000')
    expect(base.cells[0].borders.left?.color).toBe('#ff0000')
    expect(base.cells[0].borders.bottom?.color).toBe('#0000ff')
    expect(base.cells[0].borders.right?.color).toBe('#ff0000')
    expect(base.cells[1].borders.bottom?.color).toBe('#0000ff')
    expect(base.cells[1].borders.right?.color).toBe('#ff0000')
    expect(exceptRow.cells[0].borders.top?.color).toBe('#0000ff')
    expect(exceptRow.cells[0].borders.left?.color).toBe('#00b050')
    expect(exceptRow.cells[0].borders.bottom?.color).toBe('#ff0000')
    expect(exceptRow.cells[0].borders.right?.color).toBe('#00b050')
    expect(exceptRow.cells[1].borders.left?.color).toBe('#00b050')
    expect(exceptRow.cells[1].borders.right?.color).toBe('#7030a0')
    expect(last.cells[0].borders.top?.color).toBe('#ff0000')
    expect(last.cells[0].borders.left?.color).toBe('#ff0000')
    expect(last.cells[0].borders.bottom?.color).toBe('#ed7d31')
    expect(last.cells[0].borders.right?.color).toBe('#ff0000')
    expect(last.cells[1].borders.bottom?.color).toBe('#ed7d31')
    expect(last.cells[1].borders.right?.color).toBe('#ff0000')
    expect(base.cells[0].margins).toEqual({ top: 0, right: 100, bottom: 0, left: 100 })
    expect(exceptRow.cells[0].margins).toEqual({ top: 0, right: 100, bottom: 0, left: 720 })
    expect(exceptRow.cells[1].margins).toEqual({ top: 0, right: 100, bottom: 0, left: 720 })
    expect(last.cells[0].margins).toEqual({ top: 0, right: 100, bottom: 0, left: 360 })
    expect(last.cells[1].margins).toEqual({ top: 0, right: 100, bottom: 0, left: 360 })
  })

  it('keeps cell margin overrides above row table property margins', async () => {
    const body =
      '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/>' +
      '<w:tblCellMar><w:left w:w="100" w:type="dxa"/><w:right w:w="100" w:type="dxa"/>' +
      '</w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/>' +
      '<w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tblPrEx>' +
      '<w:tblCellMar><w:left w:w="720" w:type="dxa"/></w:tblCellMar></w:tblPrEx>' +
      '<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>' +
      '<w:tcMar><w:left w:w="200" w:type="dxa"/></w:tcMar></w:tcPr>' +
      '<w:p><w:r><w:t>Cell override</w:t></w:r></w:p></w:tc>' +
      '<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>' +
      '<w:p><w:r><w:t>Row override</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    const { document, notices } = await readDocx(buildDocx({ body }))
    expect(notices).toEqual([])
    const table = document.sections[0].blocks.find((block) => block.kind === 'table')
    if (!table || table.kind !== 'table') throw new Error('expected a table')
    expect(table.table.rows[0].cells[0].margins.left).toBe(200)
    expect(table.table.rows[0].cells[1].margins.left).toBe(720)
  })

  it('reads fixture table and cell border start and end aliases', async () => {
    const { document, notices } = await readDocx(loadFixture('table-border-aliases.docx'))
    expect(notices).toEqual([])
    const tables = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'table' ? [block.table] : [],
    )
    expect(tables).toHaveLength(5)
    expect(tables[0].rows[0].cells[0].borders.left).toMatchObject({
      style: 'single',
      widthEighths: 12,
      color: '#0000ff',
    })
    expect(tables[0].rows[0].cells[1].borders.right).toMatchObject({
      style: 'single',
      widthEighths: 12,
      color: '#0000ff',
    })
    expect(tables[1].rows[0].cells[0].borders.left).toMatchObject({ color: '#00aa00' })
    expect(tables[1].rows[0].cells[1].borders.right).toMatchObject({ color: '#00aa00' })
    expect(tables[2].rows[0].cells[0].borders.left).toMatchObject({ color: '#0000ff' })
    expect(tables[2].rows[0].cells[1].borders.right).toMatchObject({ color: '#0000ff' })
    expect(tables[3].rows[0].cells[0].borders.left).toMatchObject({ color: '#ff8800' })
    expect(tables[3].rows[0].cells[0].borders.right).toMatchObject({ color: '#ff8800' })
    expect(tables[4].rows[0].cells[0].borders.left).toMatchObject({ color: '#ff8800' })
    expect(tables[4].rows[0].cells[0].borders.right).toMatchObject({ color: '#ff8800' })
  })

  it('reads fixture styled table borders across tables and cells', async () => {
    const { document, notices } = await readDocx(loadFixture('table-border-styles.docx'))
    expect(notices).toEqual([])
    const tables = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'table' ? [block.table] : [],
    )
    expect(tables).toHaveLength(3)
    expect(tables[0].rows[0].cells[0].borders.top).toMatchObject({
      style: 'dashed',
      widthEighths: 16,
      color: '#0000ff',
    })
    expect(tables[1].rows[0].cells[0].borders.left).toMatchObject({
      style: 'dotted',
      widthEighths: 16,
      color: '#00b050',
    })
    expect(tables[2].rows[0].cells[0].borders.bottom).toMatchObject({
      style: 'double',
      widthEighths: 16,
      color: '#ff8000',
    })
  })

  it('reads fixture styled paragraph borders across body paragraphs', async () => {
    const { document, notices } = await readDocx(loadFixture('paragraph-border-styles.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const byText = (text: string) =>
      paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text === text),
      )!
    expect(byText('Dashed border.').props.borders).toEqual({
      top: { style: 'dashed', widthEighths: 16, color: '#0000ff', spacePt: 4 },
      left: { style: 'dashed', widthEighths: 16, color: '#0000ff', spacePt: 4 },
      bottom: { style: 'dashed', widthEighths: 16, color: '#0000ff', spacePt: 4 },
      right: { style: 'dashed', widthEighths: 16, color: '#0000ff', spacePt: 4 },
    })
    expect(byText('Dotted border.').props.borders?.left).toEqual({
      style: 'dotted',
      widthEighths: 16,
      color: '#00b050',
      spacePt: 4,
    })
    expect(byText('Double border.').props.borders?.top).toEqual({
      style: 'double',
      widthEighths: 16,
      color: '#ff8000',
      spacePt: 4,
    })
    expect(byText('Before styled borders.').props.borders).toBeUndefined()
  })

  it('reads fixture paragraph borders across body paragraphs', async () => {
    const { document, notices } = await readDocx(loadFixture('paragraph-borders.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const byText = (text: string) =>
      paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text === text),
      )!
    expect(byText('Before paragraph borders.').props.borders).toBeUndefined()
    expect(byText('Boxed: red border.').props.borders).toEqual({
      top: { style: 'single', widthEighths: 8, color: '#ff0000', spacePt: 4 },
      left: { style: 'single', widthEighths: 8, color: '#ff0000', spacePt: 4 },
      bottom: { style: 'single', widthEighths: 8, color: '#ff0000', spacePt: 4 },
      right: { style: 'single', widthEighths: 8, color: '#ff0000', spacePt: 4 },
    })
    expect(byText('Indented: blue border.').props.borders?.top).toEqual({
      style: 'single',
      widthEighths: 8,
      color: '#0000ff',
      spacePt: 4,
    })
    expect(byText('Joined one.').props.borders).toEqual(byText('Joined two.').props.borders)
    expect(byText('After paragraph borders.').props.borders).toBeUndefined()
  })

  it('reads fixture paragraph between border edges across grouped paragraphs', async () => {
    const { document, notices } = await readDocx(loadFixture('paragraph-border-between.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const byText = (text: string) =>
      paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text === text),
      )!
    expect(byText('Before paragraph between borders.').props.borders).toBeUndefined()
    expect(byText('Between one.').props.borders).toEqual({
      top: { style: 'single', widthEighths: 8, color: '#0000ff', spacePt: 4 },
      bottom: { style: 'single', widthEighths: 8, color: '#00b050', spacePt: 4 },
      between: { style: 'single', widthEighths: 8, color: '#ff0000', spacePt: 4 },
    })
    expect(byText('Between two.').props.borders).toEqual(byText('Between one.').props.borders)
    expect(byText('Between three.').props.borders).toEqual(byText('Between one.').props.borders)
    expect(byText('Plain one.').props.borders).toEqual(byText('Plain two.').props.borders)
    expect(byText('Plain one.').props.borders?.between).toBeUndefined()
    expect(byText('Double one.').props.borders?.between).toEqual({
      style: 'double',
      widthEighths: 8,
      color: '#ff0000',
      spacePt: 4,
    })
    expect(byText('Double two.').props.borders).toEqual(byText('Double one.').props.borders)
    expect(byText('After paragraph between borders.').props.borders).toBeUndefined()
  })

  it('maps decorative paragraph between border styles to visible fallbacks', async () => {
    const body =
      '<w:p><w:pPr><w:pBdr>' +
      '<w:between w:val="dotDash" w:sz="8" w:space="4" w:color="FF0000"/>' +
      '</w:pBdr></w:pPr><w:r><w:t>Fallback between</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body }))
    expect(notices).toEqual([])
    const paragraph = document.sections[0].blocks.find((block) => block.kind === 'paragraph')
    expect(
      paragraph?.kind === 'paragraph' ? paragraph.paragraph.props.borders?.between : undefined,
    ).toEqual({ style: 'dashed', widthEighths: 8, color: '#ff0000', spacePt: 4 })
  })

  it('reads inherited paragraph borders, direct overrides and clearing', async () => {
    const styles = DEFAULT_STYLES.replace(
      '</w:styles>',
      '<w:style w:type="paragraph" w:styleId="BorderStyle"><w:name w:val="BorderStyle"/>' +
        '<w:pPr><w:pBdr><w:top w:val="single" w:sz="8" w:space="4" w:color="AABBCC"/>' +
        '<w:bottom w:val="single" w:sz="8" w:space="4" w:color="AABBCC"/></w:pBdr></w:pPr>' +
        '</w:style></w:styles>',
    )
    const body =
      '<w:p><w:pPr><w:pStyle w:val="BorderStyle"/></w:pPr><w:r><w:t>Inherited</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pStyle w:val="BorderStyle"/><w:pBdr>' +
      '<w:top w:val="single" w:sz="16" w:space="2" w:color="112233"/></w:pBdr></w:pPr>' +
      '<w:r><w:t>Override</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pStyle w:val="BorderStyle"/><w:pBdr>' +
      '<w:top w:val="nil"/></w:pBdr></w:pPr><w:r><w:t>Cleared</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pBdr><w:top w:val="dotDash" w:sz="8" w:space="4" w:color="FF0000"/>' +
      '</w:pBdr></w:pPr><w:r><w:t>Fallback</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body, styles }))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    expect(paragraphs[0].props.borders).toEqual({
      top: { style: 'single', widthEighths: 8, color: '#aabbcc', spacePt: 4 },
      bottom: { style: 'single', widthEighths: 8, color: '#aabbcc', spacePt: 4 },
    })
    expect(paragraphs[1].props.borders).toEqual({
      top: { style: 'single', widthEighths: 16, color: '#112233', spacePt: 2 },
    })
    expect(paragraphs[2].props.borders).toBeUndefined()
    expect(paragraphs[3].props.borders).toEqual({
      top: { style: 'dashed', widthEighths: 8, color: '#ff0000', spacePt: 4 },
    })
  })

  it('reads decorative paragraph, table and page border fallbacks', async () => {
    const { document, notices } = await readDocx(loadFixture('decorative-borders.docx'))
    expect(notices).toEqual([])
    const section = document.sections[0]
    const paragraphs = section.blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const byText = (text: string) =>
      paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text === text),
      )!
    expect(byText('Wavy paragraph border.').props.borders?.left).toMatchObject({
      style: 'wave',
      widthEighths: 16,
      color: '#ff0000',
      spacePt: 4,
    })
    expect(byText('Double wave paragraph border.').props.borders?.right).toMatchObject({
      style: 'double',
      color: '#00b050',
    })
    expect(byText('Triple paragraph border.').props.borders?.left).toMatchObject({
      style: 'double',
      color: '#0000ff',
    })
    expect(byText('Emboss paragraph border.').props.borders?.right).toMatchObject({
      style: 'emboss',
      color: '#ff8000',
    })
    const table = section.blocks.find((block) => block.kind === 'table')
    expect(table?.kind).toBe('table')
    if (table?.kind !== 'table') return
    expect(table.table.rows[0].cells[0].borders.top).toMatchObject({
      style: 'wave',
      widthEighths: 8,
      color: '#008000',
    })
    expect(section.pageBorders?.top).toMatchObject({
      style: 'wave',
      widthEighths: 8,
      color: '#ff0000',
      spacePt: 24,
    })
  })

  it('reads fixture paragraph shading across body, cells and stories', async () => {
    const { document, notices } = await readDocx(loadFixture('paragraph-shading.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph'
        ? [block.paragraph]
        : block.table.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)),
    )
    const byText = (text: string) =>
      paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text === text),
      )!
    expect(byText('Before paragraph shading.').props.shading).toBeUndefined()
    expect(byText('Callout: shaded paragraph.').props.shading).toBe('#fff2cc')
    expect(
      byText(
        'Indented shaded paragraph with enough words to wrap onto a second line so the shading covers both lines.',
      ).props.shading,
    ).toBe('#d9e2f3')
    expect(byText('Spaced shading.').props.shading).toBe('#e2efda')
    expect(byText('Cell: shaded paragraph.').props.shading).toBe('#fce4d6')
    expect(byText('After paragraph shading.').props.shading).toBeUndefined()
    expect(document.sections[0].headers.default!.paragraphs[0].props.shading).toBe('#d9e2f3')
    expect(document.sections[0].footers.default!.paragraphs[0].props.shading).toBe('#ede7f6')
  })

  it('reads inherited paragraph shading and clears it with direct shading', async () => {
    const styles = DEFAULT_STYLES.replace(
      '</w:styles>',
      '<w:style w:type="paragraph" w:styleId="ShadedStyle"><w:name w:val="ShadedStyle"/>' +
        '<w:pPr><w:shd w:val="clear" w:color="auto" w:fill="AABBCC"/></w:pPr></w:style></w:styles>',
    )
    const body =
      '<w:p><w:pPr><w:pStyle w:val="ShadedStyle"/></w:pPr><w:r><w:t>Inherited</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pStyle w:val="ShadedStyle"/><w:shd w:val="clear" w:color="auto" w:fill="112233"/></w:pPr>' +
      '<w:r><w:t>Override</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pStyle w:val="ShadedStyle"/><w:shd w:val="nil"/></w:pPr>' +
      '<w:r><w:t>Cleared</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body, styles }))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    expect(paragraphs[0].props.shading).toBe('#aabbcc')
    expect(paragraphs[1].props.shading).toBe('#112233')
    expect(paragraphs[2].props.shading).toBeUndefined()
  })

  it('reads fixture double underlines across body, cells and stories', async () => {
    const { document, notices } = await readDocx(loadFixture('double-underlines.docx'))
    expect(notices).toEqual([])
    const bodyParagraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph'
        ? [block.paragraph]
        : block.table.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)),
    )
    const item = (paragraphs: typeof bodyParagraphs, text: string) =>
      paragraphs
        .flatMap((paragraph) => paragraph.items)
        .find((entry) => entry.kind === 'text' && entry.text === text)
    expect(item(bodyParagraphs, 'Double body')).toMatchObject({
      style: { underline: true, underlineStyle: 'double' },
    })
    expect(item(bodyParagraphs, 'Single line')).toMatchObject({
      style: { underline: true },
    })
    expect(item(bodyParagraphs, 'Single line')?.style.underlineStyle).toBeUndefined()
    expect(item(bodyParagraphs, 'Bold red')).toMatchObject({
      style: { bold: true, italic: true, color: '#c00000', underline: false },
    })
    expect(item(bodyParagraphs, 'Yellow highlight')).toMatchObject({
      style: { highlight: '#ffff00' },
    })
    expect(item(bodyParagraphs, 'Double cell')).toMatchObject({
      style: { underline: true, underlineStyle: 'double' },
    })
    expect(item(document.sections[0].headers.default!.paragraphs, 'Double header')).toMatchObject({
      style: { underline: true, underlineStyle: 'double' },
    })
    expect(item(document.sections[0].footers.default!.paragraphs, 'Double footer')).toMatchObject({
      style: { underline: true, underlineStyle: 'double' },
    })
  })

  it('reads underline styles and clears inherited double underlines', async () => {
    const body =
      '<w:p>' +
      '<w:r><w:rPr><w:u w:val="double"/></w:rPr><w:t>Double</w:t></w:r>' +
      '<w:r><w:rPr><w:u w:val="words"/></w:rPr><w:t>Words</w:t></w:r>' +
      '<w:r><w:rPr><w:u w:val="dotted"/></w:rPr><w:t>Dotted</w:t></w:r>' +
      '<w:r><w:rPr><w:u w:val="none"/></w:rPr><w:t>None</w:t></w:r>' +
      '<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>Single</w:t></w:r>' +
      '</w:p>'
    const styles = DEFAULT_STYLES.replace(
      '</w:styles>',
      '<w:style w:type="paragraph" w:styleId="DoubleStyle"><w:name w:val="DoubleStyle"/>' +
        '<w:rPr><w:u w:val="double"/></w:rPr></w:style></w:styles>',
    )
    const styledBody =
      body +
      '<w:p><w:pPr><w:pStyle w:val="DoubleStyle"/></w:pPr>' +
      '<w:r><w:t>Inherited double</w:t></w:r>' +
      '<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>Direct single</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body: styledBody, styles }))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const item = (text: string) =>
      paragraphs
        .flatMap((paragraph) => paragraph.items)
        .find((entry) => entry.kind === 'text' && entry.text === text)
    expect(item('Double')).toMatchObject({
      style: { underline: true, underlineStyle: 'double' },
    })
    for (const text of ['Words', 'Single']) {
      expect(item(text)).toMatchObject({ style: { underline: true } })
      expect(item(text)?.style.underlineStyle).toBeUndefined()
    }
    expect(item('Dotted')).toMatchObject({
      style: { underline: true, underlineStyle: 'dotted' },
    })
    expect(item('None')).toMatchObject({ style: { underline: false } })
    expect(item('None')?.style.underlineStyle).toBeUndefined()
    expect(item('Inherited double')).toMatchObject({
      style: { underline: true, underlineStyle: 'double' },
    })
    expect(item('Direct single')).toMatchObject({ style: { underline: true } })
    expect(item('Direct single')?.style.underlineStyle).toBeUndefined()
  })

  it('reads fixture all-caps run formatting across body, cells and stories', async () => {
    const { document, notices } = await readDocx(loadFixture('run-caps.docx'))
    expect(notices).toEqual([])
    const bodyParagraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph'
        ? [block.paragraph]
        : block.table.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)),
    )
    const item = (paragraphs: typeof bodyParagraphs, text: string) =>
      paragraphs
        .flatMap((paragraph) => paragraph.items)
        .find((entry) => entry.kind === 'text' && entry.text === text)
    expect(item(bodyParagraphs, 'Mixed case body')).toMatchObject({
      text: 'Mixed case body',
      style: { caps: true, bold: true },
    })
    expect(item(bodyParagraphs, 'italic capped text')).toMatchObject({
      text: 'italic capped text',
      style: { caps: true, italic: true },
    })
    expect(item(bodyParagraphs, 'Body: ')?.style.caps).toBeUndefined()
    expect(item(bodyParagraphs, 'Capped cell')).toMatchObject({
      style: { caps: true },
    })
    expect(item(document.sections[0].headers.default!.paragraphs, 'Header mixed')).toMatchObject({
      style: { caps: true },
    })
    expect(item(document.sections[0].footers.default!.paragraphs, 'Footer mixed')).toMatchObject({
      style: { caps: true },
    })
  })

  it('reads caps toggles and preserves other run formatting', async () => {
    const body =
      '<w:p>' +
      '<w:r><w:rPr><w:caps/><w:b/><w:color w:val="FF0000"/>' +
      '<w:highlight w:val="yellow"/></w:rPr><w:t>Mixed</w:t></w:r>' +
      '<w:r><w:rPr><w:caps w:val="0"/></w:rPr><w:t>Plain</w:t></w:r>' +
      '</w:p>'
    const styles = DEFAULT_STYLES.replace(
      '</w:styles>',
      '<w:style w:type="paragraph" w:styleId="CapsStyle"><w:name w:val="CapsStyle"/>' +
        '<w:rPr><w:caps/></w:rPr></w:style></w:styles>',
    )
    const styledBody =
      body +
      '<w:p><w:pPr><w:pStyle w:val="CapsStyle"/></w:pPr>' +
      '<w:r><w:t>Inherited caps</w:t></w:r>' +
      '<w:r><w:rPr><w:caps w:val="0"/></w:rPr><w:t>Cleared caps</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body: styledBody, styles }))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const item = (text: string) =>
      paragraphs
        .flatMap((paragraph) => paragraph.items)
        .find((entry) => entry.kind === 'text' && entry.text === text)
    expect(item('Mixed')).toMatchObject({
      style: { caps: true, bold: true, color: '#ff0000', highlight: '#ffff00' },
    })
    expect(item('Plain')?.style.caps).toBeUndefined()
    expect(item('Inherited caps')).toMatchObject({ style: { caps: true } })
    expect(item('Cleared caps')?.style.caps).toBeUndefined()
  })

  it('reads fixture run shading fills across body, cells and stories', async () => {
    const { document, notices } = await readDocx(loadFixture('run-shading.docx'))
    expect(notices).toEqual([])
    const bodyParagraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph'
        ? [block.paragraph]
        : block.table.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)),
    )
    const item = (paragraphs: typeof bodyParagraphs, text: string) =>
      paragraphs
        .flatMap((paragraph) => paragraph.items)
        .find((entry) => entry.kind === 'text' && entry.text === text)
    expect(item(bodyParagraphs, 'Cream body')).toMatchObject({
      style: { highlight: '#fff2cc' },
    })
    expect(item(bodyParagraphs, 'Blue body')).toMatchObject({
      style: { highlight: '#d9e2f3' },
    })
    expect(item(bodyParagraphs, 'Green cell')).toMatchObject({
      style: { highlight: '#e2efda' },
    })
    expect(item(bodyParagraphs, 'Body: ')?.style.highlight).toBeUndefined()
    expect(item(document.sections[0].headers.default!.paragraphs, 'Peach head')).toMatchObject({
      style: { highlight: '#fce4d6' },
    })
    expect(item(document.sections[0].footers.default!.paragraphs, 'Lavender foot')).toMatchObject({
      style: { highlight: '#ede7f6' },
    })
  })

  it('reads supported run shading fills and ignores unsupported fills', async () => {
    const body =
      '<w:p>' +
      '<w:r><w:rPr><w:shd w:val="clear" w:color="auto" w:fill="00B050"/></w:rPr><w:t>Clear fill</w:t></w:r>' +
      '<w:r><w:rPr><w:highlight w:val="yellow"/><w:shd w:val="clear" w:fill="FF0000"/></w:rPr><w:t>Shading wins</w:t></w:r>' +
      '<w:r><w:rPr><w:shd w:val="solid" w:fill="112233"/></w:rPr><w:t>Solid fill</w:t></w:r>' +
      '<w:r><w:rPr><w:shd w:val="pct20" w:fill="FFFF00"/></w:rPr><w:t>Pattern fill</w:t></w:r>' +
      '<w:r><w:rPr><w:shd w:val="clear" w:fill="auto"/></w:rPr><w:t>Auto fill</w:t></w:r>' +
      '<w:r><w:rPr><w:highlight w:val="cyan"/></w:rPr><w:t>Highlight only</w:t></w:r>' +
      '</w:p>'
    const styles = DEFAULT_STYLES.replace(
      '</w:styles>',
      '<w:style w:type="paragraph" w:styleId="ShadeStyle"><w:name w:val="ShadeStyle"/>' +
        '<w:rPr><w:shd w:val="clear" w:fill="FFFF00"/></w:rPr></w:style></w:styles>',
    )
    const styledBody =
      body +
      '<w:p><w:pPr><w:pStyle w:val="ShadeStyle"/></w:pPr>' +
      '<w:r><w:t>Inherited fill</w:t></w:r>' +
      '<w:r><w:rPr><w:shd w:val="clear" w:fill="auto"/></w:rPr><w:t>Cleared fill</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body: styledBody, styles }))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const item = (text: string) =>
      paragraphs
        .flatMap((paragraph) => paragraph.items)
        .find((entry) => entry.kind === 'text' && entry.text === text)
    expect(item('Clear fill')).toMatchObject({ style: { highlight: '#00b050' } })
    expect(item('Shading wins')).toMatchObject({ style: { highlight: '#ff0000' } })
    expect(item('Solid fill')).toMatchObject({ style: { highlight: '#112233' } })
    expect(item('Pattern fill')?.style.highlight).toBeUndefined()
    expect(item('Auto fill')?.style.highlight).toBeUndefined()
    expect(item('Highlight only')).toMatchObject({ style: { highlight: '#00ffff' } })
    expect(item('Inherited fill')).toMatchObject({ style: { highlight: '#ffff00' } })
    expect(item('Cleared fill')?.style.highlight).toBeUndefined()
  })

  it('reads supported highlight values and clears none and unknown values', async () => {
    const body =
      '<w:p><w:r><w:rPr><w:highlight w:val="darkBlue"/></w:rPr><w:t>Dark</w:t></w:r>' +
      '<w:r><w:rPr><w:highlight w:val="none"/></w:rPr><w:t>None</w:t></w:r>' +
      '<w:r><w:rPr><w:highlight w:val="bogus"/></w:rPr><w:t>Bogus</w:t></w:r></w:p>' +
      tableXml([
        tableRow([
          tableCell(
            '<w:p><w:r><w:rPr><w:highlight w:val="red"/></w:rPr><w:t>Cell highlight</w:t></w:r></w:p>',
          ),
        ]),
      ])
    const headerXml = headerFooterXml(
      'header',
      '<w:p><w:r><w:rPr><w:highlight w:val="lightGray"/></w:rPr><w:t>Header highlight</w:t></w:r></w:p>',
    )
    const footerXml = headerFooterXml(
      'footer',
      '<w:p><w:r><w:rPr><w:highlight w:val="white"/></w:rPr><w:t>Footer highlight</w:t></w:r></w:p>',
    )
    const styles = DEFAULT_STYLES.replace(
      '</w:styles>',
      '<w:style w:type="paragraph" w:styleId="HighlightStyle"><w:name w:val="HighlightStyle"/>' +
        '<w:rPr><w:highlight w:val="yellow"/></w:rPr></w:style></w:styles>',
    )
    const styledBody =
      body +
      '<w:p><w:pPr><w:pStyle w:val="HighlightStyle"/></w:pPr>' +
      '<w:r><w:t>Inherited highlight</w:t></w:r>' +
      '<w:r><w:rPr><w:highlight w:val="none"/></w:rPr><w:t>Cleared highlight</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(
      buildDocx({ body: styledBody, styles, headerXml, footerXml }),
    )
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph'
        ? [block.paragraph]
        : block.table.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)),
    )
    const item = (text: string) =>
      paragraphs
        .flatMap((paragraph) => paragraph.items)
        .find((entry) => entry.kind === 'text' && entry.text === text)
    expect(item('Dark')).toMatchObject({ style: { highlight: '#000080' } })
    expect(item('None')?.style.highlight).toBeUndefined()
    expect(item('Bogus')?.style.highlight).toBeUndefined()
    expect(item('Cell highlight')).toMatchObject({ style: { highlight: '#ff0000' } })
    expect(item('Inherited highlight')).toMatchObject({ style: { highlight: '#ffff00' } })
    expect(item('Cleared highlight')?.style.highlight).toBeUndefined()
    expect(
      document.sections[0].headers.default!.paragraphs[0].items.find(
        (entry) => entry.kind === 'text' && entry.text === 'Header highlight',
      ),
    ).toMatchObject({ style: { highlight: '#c0c0c0' } })
    expect(
      document.sections[0].footers.default!.paragraphs[0].items.find(
        (entry) => entry.kind === 'text' && entry.text === 'Footer highlight',
      ),
    ).toMatchObject({ style: { highlight: '#ffffff' } })
  })

  it('ignores bar stop leader attributes while reading .docx tabs', async () => {
    const body =
      '<w:p><w:pPr><w:tabs>' +
      '<w:tab w:val="bar" w:pos="2880" w:leader="dot"/>' +
      '<w:tab w:val="left" w:pos="4320" w:leader="dot"/>' +
      '</w:tabs></w:pPr><w:r><w:t>Text</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body }))
    expect(notices).toEqual([])
    const block = document.sections[0].blocks[0]
    if (block.kind !== 'paragraph') throw new Error('expected a paragraph')
    expect(block.paragraph.props.tabs).toEqual([
      { kind: 'bar', posTwips: 2880 },
      { kind: 'left', posTwips: 4320, leader: 'dot' },
    ])
  })

  it('reads start and end tab stop aliases from .docx paragraphs', async () => {
    const { document, notices } = await readDocx(loadFixture('tab-stop-aliases.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const tabsOf = (value: string) => {
      const paragraph = paragraphs.find((candidate) =>
        candidate.items.some((item) => item.kind === 'text' && item.text === value),
      )!
      expect(paragraph.items.map((item) => item.kind)).toEqual(['text', 'tab', 'text'])
      return paragraph.props.tabs
    }
    expect(tabsOf('start value')).toEqual([{ kind: 'left', posTwips: 2880 }])
    expect(tabsOf('end value')).toEqual([{ kind: 'right', posTwips: 5760 }])
    expect(tabsOf('dots')).toEqual([{ kind: 'left', posTwips: 2880, leader: 'dot' }])
    expect(tabsOf('hyphens')).toEqual([{ kind: 'right', posTwips: 5760, leader: 'hyphen' }])
    expect(tabsOf('left value')).toEqual([{ kind: 'left', posTwips: 2880 }])
    expect(tabsOf('right value')).toEqual([{ kind: 'right', posTwips: 5760 }])
  })

  it('reads fixture decimal and leader tab stops from .docx paragraphs', async () => {
    const { document, notices } = await readDocx(loadFixture('tab-stops.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const tabsFor = (prefix: string) =>
      paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text.startsWith(prefix)),
      )!.props.tabs
    expect(tabsFor('Left tab:')).toEqual([{ kind: 'left', posTwips: 2880 }])
    expect(tabsFor('Centred:')).toEqual([{ kind: 'center', posTwips: 5760 }])
    expect(tabsFor('Right:')).toEqual([{ kind: 'right', posTwips: 9000 }])
    expect(tabsFor('Decimal:')).toEqual([{ kind: 'decimal', posTwips: 2880 }])
    expect(tabsFor('Dots')).toEqual([{ kind: 'left', posTwips: 2880, leader: 'dot' }])
    expect(tabsFor('Hyphens')).toEqual([{ kind: 'right', posTwips: 5760, leader: 'hyphen' }])
    expect(tabsFor('Underscore')).toEqual([{ kind: 'left', posTwips: 3640, leader: 'underscore' }])
  })

  it('reads stored default tab stop settings and ignores absent or invalid values', async () => {
    const settings = (inner: string) => XML + `<w:settings xmlns:w="${W}">${inner}</w:settings>`
    const stored = await readDocx(
      buildDocx({
        body: textParagraph('Body'),
        settingsXml: settings('<w:evenAndOddHeaders/><w:defaultTabStop w:val="1440"/>'),
      }),
    )
    expect(stored.notices).toEqual([])
    expect(stored.document.defaultTabStopTwips).toBe(1440)
    expect(stored.document.evenAndOddHeaders).toBe(true)
    const fixture = await readDocx(loadFixture('default-tab-stops.docx'))
    expect(fixture.notices).toEqual([])
    expect(fixture.document.defaultTabStopTwips).toBe(1440)
    const absent = await readDocx(
      buildDocx({
        body: textParagraph('Body'),
        settingsXml: settings('<w:evenAndOddHeaders/>'),
      }),
    )
    expect(absent.document.defaultTabStopTwips).toBeUndefined()
    expect(
      (await readDocx(buildDocx({ body: textParagraph('Body') }))).document.defaultTabStopTwips,
    ).toBeUndefined()
    for (const value of ['0', '-720', 'abc', '']) {
      const invalid = await readDocx(
        buildDocx({
          body: textParagraph('Body'),
          settingsXml: settings(`<w:defaultTabStop w:val="${value}"/>`),
        }),
      )
      expect(invalid.document.defaultTabStopTwips).toBeUndefined()
    }
  })

  it('counts skipped content for the notice', async () => {
    const body =
      '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p>' +
      '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>nested</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' +
      '</w:tc></w:tr></w:tbl>' +
      '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>' +
      '<w:r><w:drawing/></w:r>' +
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
      '<w:r><w:footnoteReference w:id="1"/></w:r>' +
      '<w:r><w:t>visible</w:t></w:r>' +
      '<w:moveFrom><w:r><w:t>moved</w:t></w:r></w:moveFrom></w:p>'
    const { document, notices } = await readDocx(
      buildDocx({
        body,
        sectExtra: '<w:headerReference w:type="default" r:id="rId9"/><w:cols w:num="2"/>',
      }),
    )
    const counts = Object.fromEntries(notices.map((notice) => [notice.kind, notice.count]))
    expect(counts).toMatchObject({
      table: 1,
      numbering: 1,
      drawing: 1,
      fields: 1,
      notes: 1,
      trackedChanges: 1,
      headersFooters: 1,
    })
    expect(
      document.sections[0].blocks
        .flatMap((block) => (block.kind === 'paragraph' ? [block.paragraph] : []))
        .flatMap((paragraph) => paragraph.items)
        .some((item) => item.kind === 'text' && item.text === 'visible'),
    ).toBe(true)
    expect(JSON.stringify(document)).not.toContain('moved')
  })

  it('reads tracked moves as green double revision styles without notices', async () => {
    const { document, notices } = await readDocx(loadFixture('tracked-moves.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const items = paragraphs[1].items
    expect(items.flatMap((item) => (item.kind === 'text' ? [item.text] : []))).toEqual([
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
    const item = (text: string) =>
      items.find((entry) => entry.kind === 'text' && entry.text === text)
    for (const text of ['Alice from', 'Bob from']) {
      expect(item(text)).toMatchObject({
        style: { color: '#008000', strike: true, strikeStyle: 'double', underline: false },
      })
    }
    for (const text of ['Alice to', 'Bob to']) {
      expect(item(text)).toMatchObject({
        style: { color: '#008000', underline: true, underlineStyle: 'double', strike: false },
      })
    }
    expect(item('Moves: ')?.style.color).toBeUndefined()
  })

  it('reads builder tracked moves and keeps authorless moves reported', async () => {
    const body =
      '<w:p><w:r><w:t xml:space="preserve">Start </w:t></w:r>' +
      '<w:ins w:id="1" w:author="Alice" w:date="2026-12-21T00:00:00Z">' +
      '<w:r><w:t>Ins</w:t></w:r></w:ins>' +
      '<w:moveFrom w:id="2" w:author="Bob" w:date="2026-12-21T00:00:00Z">' +
      '<w:r><w:t>From</w:t></w:r></w:moveFrom>' +
      '<w:moveTo w:id="3" w:author="Alice" w:date="2026-12-21T00:00:00Z">' +
      '<w:r><w:t>To</w:t></w:r></w:moveTo>' +
      '<w:del w:id="4" w:author="Bob" w:date="2026-12-21T00:00:00Z">' +
      '<w:r><w:delText>Del</w:delText></w:r></w:del>' +
      '<w:moveFrom w:id="5"><w:r><w:t>No author</w:t></w:r></w:moveFrom></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body }))
    expect(notices).toEqual([{ kind: 'trackedChanges', count: 1 }])
    const block = document.sections[0].blocks[0]
    if (block.kind !== 'paragraph') throw new Error('expected a paragraph')
    const items = block.paragraph.items
    expect(items.flatMap((item) => (item.kind === 'text' ? [item.text] : []))).toEqual([
      'Start ',
      'Ins',
      'From',
      'To',
      'Del',
    ])
    const item = (text: string) =>
      items.find((entry) => entry.kind === 'text' && entry.text === text)
    expect(item('Ins')).toMatchObject({
      style: { color: '#c69200', underline: true, strike: false },
    })
    expect(item('Del')).toMatchObject({
      style: { color: '#0646a2', underline: false, strike: true },
    })
    expect(item('From')).toMatchObject({
      style: { color: '#008000', strike: true, strikeStyle: 'double' },
    })
    expect(item('To')).toMatchObject({
      style: { color: '#008000', underline: true, underlineStyle: 'double' },
    })
    expect(JSON.stringify(document)).not.toContain('No author')
  })

  it('reads fixture tracked moves in table cells and stories', async () => {
    const { document, notices } = await readDocx(loadFixture('tracked-moves-stories.docx'))
    expect(notices).toEqual([])
    const table = document.sections[0].blocks.find((block) => block.kind === 'table')
    if (!table || table.kind !== 'table') throw new Error('expected a table block')
    const cellItems = table.table.rows[0].cells[0].paragraphs[0].items.filter(
      (entry) => entry.kind === 'text',
    )
    expect(cellItems.map((entry) => entry.text)).toEqual([
      'Cell: ',
      'Cell from',
      ' / ',
      'Cell to',
      '.',
    ])
    expect(cellItems[1]?.style).toMatchObject({
      color: '#008000',
      strike: true,
      strikeStyle: 'double',
      underline: false,
    })
    expect(cellItems[3]?.style).toMatchObject({
      color: '#008000',
      underline: true,
      underlineStyle: 'double',
      strike: false,
    })
    const headerItems = document.sections[0].headers.default!.paragraphs[0].items.filter(
      (entry) => entry.kind === 'text',
    )
    expect(headerItems.map((entry) => entry.text)).toEqual([
      'Header: ',
      'Header from',
      ' / ',
      'Header to',
      '.',
    ])
    expect(headerItems[1]?.style).toMatchObject({
      color: '#008000',
      strike: true,
      strikeStyle: 'double',
    })
    expect(headerItems[3]?.style).toMatchObject({
      color: '#008000',
      underline: true,
      underlineStyle: 'double',
    })
    const footerItems = document.sections[0].footers.default!.paragraphs[0].items.filter(
      (entry) => entry.kind === 'text',
    )
    expect(footerItems.map((entry) => entry.text)).toEqual([
      'Footer: ',
      'Footer from',
      ' / ',
      'Footer to',
      '.',
    ])
    expect(footerItems[1]?.style).toMatchObject({
      color: '#008000',
      strike: true,
      strikeStyle: 'double',
    })
    expect(footerItems[3]?.style).toMatchObject({
      color: '#008000',
      underline: true,
      underlineStyle: 'double',
    })
  })

  it('reads builder tracked moves in cells and stories and keeps nested or authorless moves reported', async () => {
    const body = tableXml([
      tableRow([
        tableCell(
          '<w:p><w:r><w:t xml:space="preserve">Start </w:t></w:r>' +
            '<w:moveFrom w:id="1" w:author="Alice" w:date="2026-12-21T00:00:00Z">' +
            '<w:r><w:t>Cell from</w:t></w:r></w:moveFrom>' +
            '<w:moveFrom w:id="2" w:author="Bob" w:date="2026-12-21T00:00:00Z">' +
            '<w:moveTo w:id="3" w:author="Alice" w:date="2026-12-21T00:00:00Z">' +
            '<w:r><w:t>Nested</w:t></w:r></w:moveTo></w:moveFrom>' +
            '<w:moveTo w:id="4"><w:r><w:t>No author</w:t></w:r></w:moveTo></w:p>',
        ),
      ]),
    ])
    const headerXml = headerFooterXml(
      'header',
      '<w:p><w:moveTo w:id="5" w:author="Alice" w:date="2026-12-21T00:00:00Z">' +
        '<w:r><w:t>Head move</w:t></w:r></w:moveTo></w:p>',
    )
    const footerXml = headerFooterXml(
      'footer',
      '<w:p><w:moveFrom w:id="6" w:author="Bob" w:date="2026-12-21T00:00:00Z">' +
        '<w:r><w:t>Foot move</w:t></w:r></w:moveFrom></w:p>',
    )
    const { document, notices } = await readDocx(buildDocx({ body, headerXml, footerXml }))
    expect(notices).toEqual([{ kind: 'trackedChanges', count: 2 }])
    const table = document.sections[0].blocks[0]
    if (table.kind !== 'table') throw new Error('expected a table block')
    const cellItems = table.table.rows[0].cells[0].paragraphs[0].items
    expect(cellItems.flatMap((item) => (item.kind === 'text' ? [item.text] : []))).toEqual([
      'Start ',
      'Cell from',
    ])
    expect(
      cellItems.find((item) => item.kind === 'text' && item.text === 'Cell from'),
    ).toMatchObject({ style: { color: '#008000', strike: true, strikeStyle: 'double' } })
    expect(JSON.stringify(document)).not.toContain('Nested')
    expect(JSON.stringify(document)).not.toContain('No author')
    expect(document.sections[0].headers.default!.paragraphs[0].items).toContainEqual(
      expect.objectContaining({
        kind: 'text',
        text: 'Head move',
        style: expect.objectContaining({
          color: '#008000',
          underline: true,
          underlineStyle: 'double',
        }),
      }),
    )
    expect(document.sections[0].footers.default!.paragraphs[0].items).toContainEqual(
      expect.objectContaining({
        kind: 'text',
        text: 'Foot move',
        style: expect.objectContaining({
          color: '#008000',
          strike: true,
          strikeStyle: 'double',
        }),
      }),
    )
  })

  it('reads tracked insertions and deletions in table cells and stories', async () => {
    const { document, notices } = await readDocx(loadFixture('tracked-changes-stories.docx'))
    expect(notices).toEqual([])
    const blocks = document.sections[0].blocks
    const table = blocks.find((block) => block.kind === 'table')
    if (!table || table.kind !== 'table') throw new Error('expected a table block')
    const cellItems = table.table.rows[0].cells[0].paragraphs[0].items
    const findCell = (text: string) =>
      cellItems.find((item) => item.kind === 'text' && item.text === text)
    expect(findCell('Cell insert')).toMatchObject({
      style: { color: '#c69200', underline: true, strike: false },
    })
    expect(findCell('Cell delete')).toMatchObject({
      style: { color: '#0646a2', underline: false, strike: true },
    })
    const headerItems = document.sections[0].headers.default!.paragraphs[0].items
    const footerItems = document.sections[0].footers.default!.paragraphs[0].items
    const find = (items: typeof headerItems, text: string) =>
      items.find((item) => item.kind === 'text' && item.text === text)
    expect(find(headerItems, 'Header insert')).toMatchObject({
      style: { color: '#c69200', underline: true, strike: false },
    })
    expect(find(headerItems, 'Header delete')).toMatchObject({
      style: { color: '#0646a2', underline: false, strike: true },
    })
    expect(find(footerItems, 'Footer insert')).toMatchObject({
      style: { color: '#0646a2', underline: true, strike: false },
    })
    expect(find(footerItems, 'Footer delete')).toMatchObject({
      style: { color: '#c69200', underline: false, strike: true },
    })
  })

  it('reads builder tracked revisions in table cells and header or footer stories', async () => {
    const body = tableXml([
      tableRow([
        tableCell(
          '<w:p><w:ins w:id="1" w:author="First" w:date="2026-12-21T00:00:00Z">' +
            '<w:r><w:t>Cell add</w:t></w:r></w:ins>' +
            '<w:del w:id="2" w:author="Second" w:date="2026-12-21T00:00:00Z">' +
            '<w:r><w:delText>Cell drop</w:delText></w:r></w:del></w:p>',
        ),
      ]),
    ])
    const headerXml =
      '<w:p><w:ins w:id="3" w:author="First" w:date="2026-12-21T00:00:00Z">' +
      '<w:r><w:t>Head add</w:t></w:r></w:ins></w:p>'
    const footerXml =
      '<w:p><w:del w:id="4" w:author="Second" w:date="2026-12-21T00:00:00Z">' +
      '<w:r><w:delText>Foot drop</w:delText></w:r></w:del></w:p>'
    const { document, notices } = await readDocx(
      buildDocx({
        body,
        headerXml: headerFooterXml('header', headerXml),
        footerXml: headerFooterXml('footer', footerXml),
      }),
    )
    expect(notices).toEqual([])
    const table = document.sections[0].blocks[0]
    if (table.kind !== 'table') throw new Error('expected a table block')
    const cellItems = table.table.rows[0].cells[0].paragraphs[0].items
    expect(
      cellItems.find((item) => item.kind === 'text' && item.text === 'Cell add'),
    ).toMatchObject({ style: { color: '#c69200', underline: true, strike: false } })
    expect(
      cellItems.find((item) => item.kind === 'text' && item.text === 'Cell drop'),
    ).toMatchObject({ style: { color: '#0646a2', underline: false, strike: true } })
    expect(
      document.sections[0].headers.default!.paragraphs[0].items.find(
        (item) => item.kind === 'text' && item.text === 'Head add',
      ),
    ).toMatchObject({ style: { color: '#c69200', underline: true, strike: false } })
    expect(
      document.sections[0].footers.default!.paragraphs[0].items.find(
        (item) => item.kind === 'text' && item.text === 'Foot drop',
      ),
    ).toMatchObject({ style: { color: '#0646a2', underline: false, strike: true } })
  })

  it('reads fixture .docx tracked insertions and deletions with revision styles', async () => {
    const { document, notices } = await readDocx(loadFixture('tracked-changes.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const items = paragraphs[1].items
    expect(items.flatMap((item) => (item.kind === 'text' ? [item.text] : []))).toEqual([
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
    const item = (text: string) =>
      items.find((entry) => entry.kind === 'text' && entry.text === text)
    expect(item('Start ')).toMatchObject({
      style: { bold: false, italic: false, underline: false, strike: false },
    })
    expect(item('Start ')?.style.color).toBeUndefined()
    expect(item('AliceInsert')).toMatchObject({
      style: {
        bold: true,
        italic: false,
        color: '#c69200',
        underline: true,
        strike: false,
      },
    })
    expect(item('AliceDelete')).toMatchObject({
      style: {
        bold: false,
        italic: true,
        color: '#c69200',
        underline: false,
        strike: true,
      },
    })
    expect(item('BobInsert')).toMatchObject({
      style: { color: '#0646a2', underline: true, strike: false },
    })
    expect(item('BobDelete')).toMatchObject({
      style: { color: '#0646a2', underline: false, strike: true },
    })
  })

  it('assigns docx revision colours by first author and draws moves green', async () => {
    const body =
      '<w:p><w:r><w:t>Plain </w:t></w:r>' +
      '<w:del w:id="1" w:author="Bob" w:date="2026-12-21T00:00:00Z">' +
      '<w:r><w:delText>BobFirst</w:delText></w:r></w:del>' +
      '<w:ins w:id="2" w:author="Alice" w:date="2026-12-21T00:00:00Z">' +
      '<w:r><w:t>Alice</w:t></w:r></w:ins>' +
      '<w:ins w:id="3" w:author="Bob" w:date="2026-12-21T00:00:00Z">' +
      '<w:r><w:t>BobAgain</w:t></w:r></w:ins>' +
      '<w:moveFrom w:id="4" w:author="Carol" w:date="2026-12-21T00:00:00Z">' +
      '<w:r><w:t>Moved</w:t></w:r></w:moveFrom></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body }))
    expect(notices).toEqual([])
    const block = document.sections[0].blocks[0]
    if (block.kind !== 'paragraph') throw new Error('expected a paragraph')
    const items = block.paragraph.items
    expect(items.flatMap((item) => (item.kind === 'text' ? [item.text] : []))).toEqual([
      'Plain ',
      'BobFirst',
      'Alice',
      'BobAgain',
      'Moved',
    ])
    const item = (text: string) =>
      items.find((entry) => entry.kind === 'text' && entry.text === text)
    expect(item('BobFirst')).toMatchObject({
      style: { color: '#c69200', strike: true, underline: false },
    })
    expect(item('Alice')).toMatchObject({
      style: { color: '#0646a2', underline: true, strike: false },
    })
    expect(item('BobAgain')).toMatchObject({
      style: { color: '#c69200', underline: true, strike: false },
    })
    expect(item('Moved')).toMatchObject({
      style: {
        color: '#008000',
        strike: true,
        strikeStyle: 'double',
        underline: false,
      },
    })
  })

  it('refuses files that are not readable docx packages', async () => {
    await expect(readDocx(new Uint8Array())).rejects.toThrow(/empty, not a Word document/)
    await expect(readDocx(new TextEncoder().encode('hello'))).rejects.toThrow(/not a zip package/)
    await expect(
      readDocx(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0, 0, 0])),
    ).rejects.toThrow(/compound file/)
    await expect(
      readDocx(buildZip([{ name: '[Content_Types].xml', data: '<Types/>' }])),
    ).rejects.toThrow(/no main document part/)
    const valid = buildDocx({ body: textParagraph('hello') })
    await expect(readDocx(valid.slice(0, 120))).rejects.toThrow(/zip archive is damaged/)
  })

  it('refuses a main part that is not a Word document', async () => {
    const zip = buildZip([
      {
        name: '_rels/.rels',
        data:
          XML +
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
          '</Relationships>',
      },
      { name: 'xl/workbook.xml', data: XML + `<workbook xmlns="${W}"/>` },
    ])
    await expect(readDocx(zip)).rejects.toThrow(/main part is not a Word document/)
  })

  it('refuses a part with a DOCTYPE', async () => {
    const bytes = buildDocx({ body: textParagraph('hello') })
    const text = new TextDecoder().decode(bytes)
    expect(text).not.toContain('DOCTYPE')
    const docx = buildDocx({ body: '<!DOCTYPE x><w:p/>' })
    await expect(readDocx(docx)).rejects.toThrow(/DOCTYPE/)
  })

  it('resolves fixture theme fonts across defaults, styles and direct runs', async () => {
    const { document, notices } = await readDocx(loadFixture('theme-fonts.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const families = paragraphs.map((paragraph) => {
      const item = paragraph.items.find((candidate) => candidate.kind === 'text')
      return item?.kind === 'text' ? item.style.family : undefined
    })
    expect(families).toEqual(['Carlito', 'Calibri', 'Calibri', 'Carlito'])
  })

  it('reads automatic run color clearing over inherited colors', async () => {
    const { document, notices } = await readDocx(loadFixture('auto-color-clearing.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const colors = paragraphs.map((paragraph) => {
      const item = paragraph.items.find((candidate) => candidate.kind === 'text')
      return item?.kind === 'text' ? item.style.color : undefined
    })
    expect(colors).toEqual(['#ff0000', undefined, '#000000'])
  })

  it('prefers explicit run fonts over theme font tokens', async () => {
    const body =
      '<w:p><w:r><w:rPr>' +
      '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia" ' +
      'w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/>' +
      '</w:rPr><w:t>Explicit</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body }))
    expect(notices).toEqual([])
    const paragraph = document.sections[0].blocks.find((block) => block.kind === 'paragraph')
    if (!paragraph || paragraph.kind !== 'paragraph') throw new Error('expected a paragraph')
    const item = paragraph.paragraph.items.find((candidate) => candidate.kind === 'text')
    expect(item?.kind === 'text' ? item.style.family : undefined).toBe('Georgia')
  })
})

describe('docx table reader', () => {
  it('reads simple tables and keeps them out of the skipped-content notice', async () => {
    const { document, notices } = await readDocx(loadFixture('table-simple.docx'))
    expect(notices).toEqual([])
    expect(document.sections[0].blocks.map((block) => block.kind)).toEqual([
      'paragraph',
      'table',
      'paragraph',
      'paragraph',
    ])
    const block = document.sections[0].blocks[1]
    if (block.kind !== 'table') throw new Error('expected a table block')
    const table = block.table
    expect(table.gridTwips).toEqual([2200, 1100, 1800, 1900])
    expect(table.rows).toHaveLength(25)
    expect(table.rows[0].isHeader).toBe(true)
    const header = table.rows[0].cells[0]
    expect(header.widthTwips).toBe(2200)
    expect(header.margins).toEqual({ top: 60, right: 110, bottom: 60, left: 110 })
    expect(header.verticalAlign).toBe('center')
    expect(header.shading).toBe('#d9e2f3')
    expect(header.borders.top).toEqual({ style: 'single', widthEighths: 6, color: '#404040' })
    expect(header.borders.bottom).toEqual({ style: 'single', widthEighths: 6, color: '#808080' })
    expect(header.paragraphs[0].items[0]).toMatchObject({ kind: 'text', style: { bold: true } })
    expect(table.rows[1].cells[0].borders.left?.color).toBe('#404040')
    expect(table.rows[1].cells[0].borders.right?.color).toBe('#808080')
    const wrapped = table.rows[2].cells[0].paragraphs[0].items[0]
    expect(wrapped.kind === 'text' ? wrapped.text : '').toBe('Blue ink cartridge, pack of 10')
    expect(table.rows[5].cells[0].vMerge).toBe('restart')
    expect(table.rows[5].cells[0].shading).toBe('#fff2cc')
    expect(table.rows[6].cells[0].vMerge).toBe('continue')
    const aligned = table.rows[23]
    expect(aligned.storedHeightTwips).toBe(720)
    expect(aligned.cells.map((cell) => cell.verticalAlign)).toEqual([
      'top',
      'center',
      'bottom',
      'top',
    ])
    const subtotal = table.rows[24].cells[0]
    expect(subtotal.colSpan).toBe(3)
    expect(subtotal.widthTwips).toBe(5100)
    expect(subtotal.shading).toBe('#f2f2f2')
    expect(subtotal.paragraphs[0].props.align).toBe('right')
  })

  it('reads explicit .docx autofit table layout without notices', async () => {
    const autofit = await readDocx(
      buildDocx({
        body: tableXml(
          [tableRow([tableCell(textParagraph('Auto one')), tableCell(textParagraph('Auto two'))])],
          {
            grid: [6000, 6000],
            tblPr: '<w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="autofit"/>',
          },
        ),
      }),
    )
    expect(autofit.notices).toEqual([])
    const autoTable = autofit.document.sections[0].blocks[0]
    expect(autoTable.kind === 'table' ? autoTable.table.autoFit : undefined).toBe(true)
  })

  it('reads cantSplit flags and height rules from .docx table rows', async () => {
    const cell = tableCell(textParagraph('Cell'))
    const rows = [
      tableRow([cell], '<w:tblHeader/>'),
      tableRow([cell], '<w:cantSplit/>'),
      tableRow([cell], '<w:cantSplit w:val="0"/>'),
      tableRow([cell], '<w:trHeight w:val="720" w:hRule="atLeast"/>'),
      tableRow([cell], '<w:cantSplit/><w:trHeight w:val="1200" w:hRule="exact"/>'),
    ]
    const body = textParagraph('Before') + tableXml(rows, { grid: [2000] })
    const { document, notices } = await readDocx(buildDocx({ body }))
    expect(notices).toEqual([])
    const block = document.sections[0].blocks[1]
    if (block.kind !== 'table') throw new Error('expected a table block')
    expect(block.table.rows.map((row) => row.isHeader)).toEqual([true, false, false, false, false])
    expect(block.table.rows.map((row) => row.canSplit)).toEqual([true, false, true, true, false])
    expect(block.table.rows.map((row) => row.heightRule)).toEqual([
      undefined,
      undefined,
      undefined,
      'atLeast',
      'exact',
    ])
    expect(block.table.rows.map((row) => row.storedHeightTwips)).toEqual([
      undefined,
      undefined,
      undefined,
      720,
      1200,
    ])
  })

  it('reads split-table fixture row flags and height rules', async () => {
    const { document, notices } = await readDocx(loadFixture('table-row-splitting.docx'))
    expect(notices).toEqual([])
    const block = document.sections[0].blocks[1]
    if (block.kind !== 'table') throw new Error('expected a table block')
    expect(block.table.rows.map((row) => row.isHeader)).toEqual([true, false, false, false])
    expect(block.table.rows.map((row) => row.canSplit)).toEqual([true, true, true, false])
    expect(block.table.rows.map((row) => row.heightRule)).toEqual([
      undefined,
      'exact',
      undefined,
      undefined,
    ])
    expect(block.table.rows[1].storedHeightTwips).toBe(1200)
  })

  it('reads vertically merged cells in the split-row fixture', async () => {
    const { document, notices } = await readDocx(loadFixture('vertical-merge-row-splitting.docx'))
    expect(notices).toEqual([])
    expect(document.sections[0].blocks.map((block) => block.kind)).toEqual([
      'paragraph',
      'table',
      'paragraph',
    ])
    const block = document.sections[0].blocks[1]
    if (block.kind !== 'table') throw new Error('expected a table block')
    expect(block.table.gridTwips).toEqual([3200, 4800])
    expect(block.table.rows).toHaveLength(3)
    expect(block.table.rows[0].cells[0].vMerge).toBe('restart')
    expect(block.table.rows[0].cells[0].shading).toBe('#d9e2f3')
    expect(block.table.rows[0].cells[1].shading).toBe('#fff2cc')
    expect(block.table.rows[0].cells[1].paragraphs).toHaveLength(56)
    expect(block.table.rows[1].cells[0].vMerge).toBe('continue')
    expect(block.table.rows[2].cells[0].vMerge).toBe('none')
    expect(block.table.rows[2].cells[0].paragraphs[0].items[0]).toMatchObject({
      kind: 'text',
      text: 'After merge left',
    })
  })

  it('names a nested table and draws floating and outer tables', async () => {
    const simple = tableXml([tableRow([tableCell(textParagraph('cell'))])], { grid: [2000] })
    const nested = tableXml([tableRow([tableCell(textParagraph('inner'))])], { grid: [1000] })
    const outerWithNested = tableXml([tableRow([tableCell(textParagraph('outer') + nested)])], {
      grid: [2000],
    })
    const floating = tableXml([tableRow([tableCell(textParagraph('float'))])], {
      grid: [2000],
      tblPr: '<w:tblpPr w:leftFromText="0"/>',
    })
    const { document, notices } = await readDocx(
      buildDocx({ body: simple + outerWithNested + floating + textParagraph('after') }),
    )
    expect(notices).toEqual([{ kind: 'table', count: 1 }])
    expect(document.sections[0].blocks.map((block) => block.kind)).toEqual([
      'table',
      'table',
      'table',
      'paragraph',
    ])
    const serialized = JSON.stringify(document)
    expect(serialized).not.toContain('inner')
    expect(serialized).toContain('outer')
    expect(serialized).toContain('float')
  })

  it('falls back to stored cell widths when the table grid is missing', async () => {
    const bytes = buildDocx({
      body: tableXml([
        tableRow([
          tableCell(textParagraph('a'), '<w:tcW w:w="2000" w:type="dxa"/>'),
          tableCell(textParagraph('b'), '<w:tcW w:w="3000" w:type="dxa"/>'),
        ]),
        tableRow([tableCell(textParagraph('c'))], '<w:tblHeader w:val="0"/>'),
      ]),
    })
    const { document, notices } = await readDocx(bytes)
    expect(notices).toEqual([])
    const block = document.sections[0].blocks[0]
    if (block.kind !== 'table') throw new Error('expected a table block')
    expect(block.table.gridTwips).toEqual([2000, 3000])
    expect(block.table.rows[0].cells[0].margins).toEqual({
      top: 0,
      right: 108,
      bottom: 0,
      left: 108,
    })
    expect(block.table.rows[0].cells[0].borders).toEqual({})
    expect(block.table.rows[0].isHeader).toBe(false)
    expect(block.table.rows[1].isHeader).toBe(false)
  })
})

describe('docx list reader', () => {
  const paragraphsOf = (document: Awaited<ReturnType<typeof readDocx>>['document']) =>
    document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph'
        ? [block.paragraph]
        : block.table.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)),
    )

  it('reads list markers and indentation from the numbering part', async () => {
    const { document, notices } = await readDocx(loadFixture('lists.docx'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    const bullet = paragraphs.find((paragraph) =>
      paragraph.items.some((item) => item.kind === 'text' && item.text === 'Wireless keyboards'),
    )!
    expect(bullet.items[0]).toMatchObject({ kind: 'text', text: '\u2022' })
    expect(bullet.items[1]).toMatchObject({ kind: 'tab' })
    expect(bullet.props.indentLeft).toBe(720)
    expect(bullet.props.firstLine).toBe(-360)
    expect(bullet.props.tabs).toContainEqual({ kind: 'left', posTwips: 720 })

    const nested = paragraphs.find((paragraph) =>
      paragraph.items.some((item) => item.kind === 'text' && item.text === 'Compact layout'),
    )!
    expect(nested.items[0]).toMatchObject({ kind: 'text', text: '\u2013' })
    expect(nested.props.indentLeft).toBe(1440)
    expect(nested.props.firstLine).toBe(-360)

    const patterned = paragraphs.find((paragraph) =>
      paragraph.items.some(
        (item) => item.kind === 'text' && item.text === 'Confirm the delivery address',
      ),
    )!
    expect(patterned.items[0]).toMatchObject({ kind: 'text', text: '1.a.' })
    expect(patterned.props.indentLeft).toBe(1440)
    expect(patterned.props.firstLine).toBe(-720)
    expect(patterned.props.tabs).toContainEqual({ kind: 'left', posTwips: 1440 })

    const override = paragraphs.find((paragraph) =>
      paragraph.items.some(
        (item) => item.kind === 'text' && item.text === 'Override starts at five',
      ),
    )!
    expect(override.items[0]).toMatchObject({ kind: 'text', text: '5.' })
  })

  it('reads space and no-suffix markers and legal placeholders from .docx lists', async () => {
    const { document, notices } = await readDocx(loadFixture('list-labels.docx'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    const containsText = (text: string) =>
      paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text === text),
      )!
    const space = containsText('Space suffix item')
    expect(space.items.map((item) => item.kind)).toEqual(['text', 'text'])
    expect(space.items[0]).toMatchObject({ kind: 'text', text: 'a. ' })
    expect(space.props).toMatchObject({ indentLeft: 720, firstLine: -360 })
    const nothing = containsText('Nothing suffix item')
    expect(nothing.items.map((item) => item.kind)).toEqual(['text', 'text'])
    expect(nothing.items[0]).toMatchObject({ kind: 'text', text: 'b.a' })
    expect(nothing.props).toMatchObject({ indentLeft: 1440, firstLine: -720 })
    const legalOne = containsText('Legal nested one')
    expect(legalOne.items.map((item) => item.kind)).toEqual(['text', 'tab', 'text'])
    expect(legalOne.items[0]).toMatchObject({ kind: 'text', text: '1.1.' })
    const legalTwo = containsText('Legal nested two')
    expect(legalTwo.items[0]).toMatchObject({ kind: 'text', text: '1.2.' })
    const legalUnderSecond = containsText('Legal nested under second')
    expect(legalUnderSecond.items[0]).toMatchObject({ kind: 'text', text: '2.1.' })
    expect(containsText('Letter outer root').items[0]).toMatchObject({ kind: 'text', text: 'a.' })
    expect(containsText('Letter outer second').items[0]).toMatchObject({ kind: 'text', text: 'b.' })
  })

  it('reads enclosed-circle list markers from .docx numbering', async () => {
    const { document, notices } = await readDocx(loadFixture('list-enclosed-circle-format.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const containsText = (text: string) =>
      paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text === text),
      )!
    for (const [text, marker] of [
      ['Circle item one.', '\u2460. '],
      ['Circle item two.', '\u2461. '],
      ['Circle item three.', '\u2462. '],
      ['High item nineteen.', '\u2472. '],
      ['High item twenty.', '\u2473. '],
      ['High item twenty-one.', '\u3251. '],
      ['High item twenty-two.', '\u3252. '],
    ] as const) {
      const paragraph = containsText(text)
      expect(paragraph.items.map((item) => item.kind)).toEqual(['text', 'text'])
      expect(paragraph.items[0]).toMatchObject({ kind: 'text', text: marker })
      expect(paragraph.props).toMatchObject({ indentLeft: 720, firstLine: -360 })
    }
  })

  it('formats high and out-of-range enclosed-circle list markers', async () => {
    const numberingXml = listNumberingXml({
      abstracts: [
        {
          id: 0,
          levels: [{ format: 'decimalEnclosedCircle', text: '%1.', suff: 'space' }],
        },
      ],
      nums: [
        { id: 1, abstractId: 0, overrides: [{ ilvl: 0, start: 36 }] },
        { id: 2, abstractId: 0, overrides: [{ ilvl: 0, start: 50 }] },
        { id: 3, abstractId: 0, overrides: [{ ilvl: 0, start: 51 }] },
      ],
    })
    const body =
      listParagraph('Thirty-six item', { numId: 1 }) +
      listParagraph('Fifty item', { numId: 2 }) +
      listParagraph('Fifty-one item', { numId: 3 })
    const { document, notices } = await readDocx(buildDocx({ body, numberingXml }))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const markerOf = (text: string) =>
      paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text === text),
      )!.items[0]
    expect(markerOf('Thirty-six item')).toMatchObject({ text: '\u32b1. ' })
    expect(markerOf('Fifty item')).toMatchObject({ text: '\u32bf. ' })
    expect(markerOf('Fifty-one item')).toMatchObject({ text: '51. ' })
  })

  it('reads decimal-zero and none list markers from .docx numbering', async () => {
    const { document, notices } = await readDocx(loadFixture('list-zero-formats.docx'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    const containsText = (text: string) =>
      paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text === text),
      )!
    for (const [text, marker] of [
      ['Zero item one.', '01. '],
      ['Zero item two.', '02. '],
      ['Zero item three.', '03. '],
      ['None dot one.', '. '],
      ['None dot two.', '. '],
      ['None label one.', 'Note : '],
      ['None label two.', 'Note : '],
      ['Override nine.', '09. '],
      ['Override ten.', '10. '],
    ] as const) {
      const paragraph = containsText(text)
      expect(paragraph.items.map((item) => item.kind)).toEqual(['text', 'text'])
      expect(paragraph.items[0]).toMatchObject({ kind: 'text', text: marker })
      expect(paragraph.props).toMatchObject({ indentLeft: 720, firstLine: -360 })
    }
    for (const text of ['None bare one.', 'None bare two.'] as const) {
      const paragraph = containsText(text)
      expect(paragraph.items.map((item) => item.kind)).toEqual(['text'])
      expect(paragraph.items[0]).toMatchObject({ kind: 'text', text })
      expect(paragraph.props).toMatchObject({ indentLeft: 720, firstLine: -360 })
    }
  })

  it('reads ordinal, cardinal-text and ordinal-text markers from .docx lists', async () => {
    const { document, notices } = await readDocx(loadFixture('list-text-formats.docx'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    const containsText = (text: string) =>
      paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text === text),
      )!
    for (const [text, marker] of [
      ['First ordinal item', '1st'],
      ['Second ordinal item', '2nd'],
      ['Third ordinal item', '3rd'],
      ['Eleventh ordinal item', '11th'],
      ['Twelfth ordinal item', '12th'],
      ['Thirteenth ordinal item', '13th'],
      ['Twenty-first ordinal item', '21st'],
      ['Twenty-second ordinal item', '22nd'],
      [
        'One hundred first ordinal item with enough words to wrap onto a second line at the stored list text indent.',
        '101st',
      ],
      ['One cardinal item', 'One'],
      ['Two cardinal item', 'Two'],
      ['Twenty-one cardinal item', 'Twenty-one'],
      ['One hundred one cardinal item', 'One hundred one'],
      ['First word item', 'First'],
      ['Second word item', 'Second'],
      ['Eleventh word item', 'Eleventh'],
      ['Twenty-first word item', 'Twenty-first'],
      ['One hundredth word item', 'One hundredth'],
      ['One hundred first word item', 'One hundred first'],
    ] as const) {
      const paragraph = containsText(text)
      expect(paragraph.items.map((item) => item.kind)).toEqual(['text', 'tab', 'text'])
      expect(paragraph.items[0]).toMatchObject({ kind: 'text', text: marker })
      expect(paragraph.props).toMatchObject({ indentLeft: 720, firstLine: -360 })
    }
  })

  it('formats builder ordinal and text list markers from numbering levels', async () => {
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
      listParagraph('Ordinal item', { numId: 1, ilvl: 0 }) +
      listParagraph('Cardinal item', { numId: 2, ilvl: 0 }) +
      listParagraph('Ordinal text item', { numId: 3, ilvl: 0 })
    const { document, notices } = await readDocx(buildDocx({ body, numberingXml }))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs[0].items[0]).toMatchObject({ kind: 'text', text: '1st' })
    expect(paragraphs[1].items[0]).toMatchObject({ kind: 'text', text: 'One' })
    expect(paragraphs[2].items[0]).toMatchObject({ kind: 'text', text: 'First' })
  })

  it('reads tab, space and no-suffix builder levels with legal formatting', async () => {
    const numberingXml = listNumberingXml({
      abstracts: [
        {
          id: 0,
          levels: [
            { format: 'decimal', text: '%1.', left: 720, hanging: 360 },
            {
              format: 'lowerLetter',
              text: '%1.%2.',
              left: 1440,
              hanging: 720,
              suff: 'space',
              legal: true,
            },
            {
              format: 'lowerLetter',
              text: '%1.%2.%3',
              left: 2160,
              hanging: 1080,
              suff: 'nothing',
            },
          ],
        },
      ],
      nums: [{ id: 1, abstractId: 0 }],
    })
    const body =
      listParagraph('Tab item', { numId: 1, ilvl: 0 }) +
      listParagraph('Legal item', { numId: 1, ilvl: 1 }) +
      listParagraph('Nothing item', { numId: 1, ilvl: 2 })
    const { document, notices } = await readDocx(buildDocx({ body, numberingXml }))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs[0].items.map((item) => item.kind)).toEqual(['text', 'tab', 'text'])
    expect(paragraphs[0].items[0]).toMatchObject({ kind: 'text', text: '1.' })
    expect(paragraphs[1].items.map((item) => item.kind)).toEqual(['text', 'text'])
    expect(paragraphs[1].items[0]).toMatchObject({ kind: 'text', text: '1.1. ' })
    expect(paragraphs[2].items.map((item) => item.kind)).toEqual(['text', 'text'])
    expect(paragraphs[2].items[0]).toMatchObject({ kind: 'text', text: '1.a.a' })
  })

  it('resolves numbering from a paragraph style', async () => {
    const styles = DEFAULT_STYLES.replace(
      '</w:styles>',
      '<w:style w:type="paragraph" w:styleId="ListStyle"><w:name w:val="ListStyle"/>' +
        '<w:basedOn w:val="Normal"/>' +
        '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>' +
        '</w:style></w:styles>',
    )
    const numberingXml = listNumberingXml({
      abstracts: [{ id: 0, levels: [{ format: 'decimal', text: '%1.', left: 720, hanging: 360 }] }],
      nums: [{ id: 1, abstractId: 0 }],
    })
    const body =
      '<w:p><w:pPr><w:pStyle w:val="ListStyle"/></w:pPr><w:r><w:t>Styled item</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body, styles, numberingXml }))
    expect(notices).toEqual([])
    const paragraph = paragraphsOf(document)[0]
    expect(paragraph.items[0]).toMatchObject({ kind: 'text', text: '1.' })
    expect(paragraph.props.indentLeft).toBe(720)
  })

  it('reports missing or unsupported numbering and keeps the text unnumbered', async () => {
    const missing = await readDocx(buildDocx({ body: listParagraph('Kept text', { numId: 1 }) }))
    expect(missing.notices).toEqual([{ kind: 'numbering', count: 1 }])
    const kept = paragraphsOf(missing.document)[0]
    expect(kept.items).toHaveLength(1)
    expect(kept.items[0]).toMatchObject({ kind: 'text', text: 'Kept text' })

    const numberingXml = listNumberingXml({
      abstracts: [{ id: 0, levels: [{ format: 'chicago', text: '%1.' }] }],
      nums: [{ id: 1, abstractId: 0 }],
    })
    const unsupported = await readDocx(
      buildDocx({ body: listParagraph('Unsupported format', { numId: 1 }), numberingXml }),
    )
    expect(unsupported.notices).toEqual([{ kind: 'numbering', count: 1 }])
    expect(paragraphsOf(unsupported.document)[0].items).toHaveLength(1)

    const unsupportedSuffix = await readDocx(
      buildDocx({
        body: listParagraph('Unsupported suffix', { numId: 1 }),
        numberingXml: listNumberingXml({
          abstracts: [{ id: 0, levels: [{ format: 'decimal', text: '%1.', suff: 'square' }] }],
          nums: [{ id: 1, abstractId: 0 }],
        }),
      }),
    )
    expect(unsupportedSuffix.notices).toEqual([{ kind: 'numbering', count: 1 }])
    expect(paragraphsOf(unsupportedSuffix.document)[0].items).toHaveLength(1)
  })
})

describe('docx header and footer reader', () => {
  it('reads default header and footer parts, distances and page fields', async () => {
    const { document, notices } = await readDocx(loadFixture('header-footer.docx'))
    expect(notices).toEqual([])
    expect(document.sections[0].page.headerDistanceTwips).toBe(567)
    expect(document.sections[0].page.footerDistanceTwips).toBe(850)
    const header = document.sections[0].headers.default!.paragraphs[0]
    expect(header.props.align).toBe('center')
    const headerTitle = header.items.find(
      (item) => item.kind === 'text' && item.text === 'Quarterly report',
    )
    expect(headerTitle).toMatchObject({ kind: 'text', style: { bold: true } })
    const footer = document.sections[0].footers.default!.paragraphs[0]
    expect(footer.props.align).toBe('right')
    expect(footer.items.some((item) => item.kind === 'pageField' && item.field === 'page')).toBe(
      true,
    )
    expect(
      footer.items.some((item) => item.kind === 'pageField' && item.field === 'totalPages'),
    ).toBe(true)
  })

  it('draws .docx arbitrary field code stored results without a field notice', async () => {
    const footer = headerFooterXml(
      'footer',
      `<w:p>${textRun('Date: ')}${complexField('PRIVATE', '2026-12-19')}${textRun(' / ')}${simpleField('INCLUDEPICTURE', 'Report')}</w:p>`,
    )
    const { document, notices } = await readDocx(
      buildDocx({ body: textParagraph('Body'), footerXml: footer }),
    )
    expect(notices).toEqual([])
    const items = document.sections[0].footers.default!.paragraphs[0].items
    expect(items.some((item) => item.kind === 'text' && item.text === '2026-12-19')).toBe(true)
    expect(items.some((item) => item.kind === 'text' && item.text === 'Report')).toBe(true)
    expect(items.some((item) => item.kind === 'pageField')).toBe(false)
  })

  it('reads first-page and even-page variants with their flags', async () => {
    const { document, notices } = await readDocx(loadFixture('header-variants.docx'))
    expect(notices).toEqual([])
    expect(document.sections[0].differentFirstPage).toBe(true)
    expect(document.evenAndOddHeaders).toBe(true)
    expect(Object.keys(document.sections[0].headers).sort()).toEqual(['default', 'even', 'first'])
    expect(Object.keys(document.sections[0].footers).sort()).toEqual(['default', 'even', 'first'])
    const firstHeader = document.sections[0].headers.first!.paragraphs[0]
    expect(firstHeader.items[0]).toMatchObject({ kind: 'text', style: { bold: true } })
    const evenHeader = document.sections[0].headers.even!.paragraphs[0]
    expect(evenHeader.props.align).toBe('right')
    expect(evenHeader.items[0]).toMatchObject({ kind: 'text', style: { italic: true } })
    const defaultHeader = document.sections[0].headers.default!.paragraphs[0]
    expect(defaultHeader.props.align).toBe('center')
    expect(defaultHeader.items[0]).toMatchObject({ kind: 'text', style: { bold: true } })
    expect(
      document.sections[0].footers.even!.paragraphs[0].items.some(
        (item) => item.kind === 'pageField' && item.field === 'page',
      ),
    ).toBe(true)
  })

  it('keeps variants with flags off and reports unknown, duplicate or missing parts', async () => {
    const header = (text: string) => headerFooterXml('header', textParagraph(text))
    const footer = (text: string) => headerFooterXml('footer', textParagraph(text))
    const off = await readDocx(
      buildDocx({
        body: textParagraph('Body'),
        headerVariants: [
          { type: 'default', xml: header('Default header') },
          { type: 'first', xml: header('First header') },
        ],
        footerVariants: [
          { type: 'default', xml: footer('Default footer') },
          { type: 'even', xml: footer('Even footer') },
        ],
      }),
    )
    expect(off.notices).toEqual([])
    expect(off.document.sections[0].differentFirstPage).toBe(false)
    expect(off.document.evenAndOddHeaders).toBe(false)
    expect(off.document.sections[0].headers.first).toBeDefined()
    expect(off.document.sections[0].footers.even).toBeDefined()

    const invalid = await readDocx(
      buildDocx({
        body: textParagraph('Body'),
        headerVariants: [
          { type: 'default', xml: header('First default') },
          { type: 'default', xml: header('Second default') },
          { type: 'odd', xml: header('Odd header') },
          { type: 'first', xml: footer('Wrong root') },
        ],
        footerVariants: [{ type: 'default', xml: footer('Default footer') }],
      }),
    )
    expect(invalid.notices).toEqual([{ kind: 'headersFooters', count: 3 }])
    expect(invalid.document.sections[0].headers.default).toBeDefined()
    expect(invalid.document.sections[0].headers.first).toBeUndefined()
    expect(invalid.document.sections[0].headers.even).toBeUndefined()
    const defaultText = invalid.document.sections[0].headers
      .default!.paragraphs[0].items.filter((item) => item.kind === 'text')
      .map((item) => item.text)
      .join('')
    expect(defaultText).toBe('First default')
    expect(invalid.document.sections[0].footers.default).toBeDefined()

    const missing = await readDocx(
      buildDocx({
        body: textParagraph('Body'),
        sectExtra: '<w:headerReference w:type="default" r:id="rId99"/>',
      }),
    )
    expect(missing.notices).toEqual([{ kind: 'headersFooters', count: 1 }])
    expect(missing.document.sections[0].headers.default).toBeUndefined()
  })

  it('reads a table inside a header part as story paragraphs without notices', async () => {
    const table = tableXml([tableRow([tableCell(textParagraph('Header cell'))])], {
      grid: [2000],
    })
    const headerXml = headerFooterXml('header', textParagraph('Title') + table)
    const { document, notices } = await readDocx(
      buildDocx({ body: textParagraph('Body'), headerXml }),
    )
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].headers.default!.paragraphs
    expect(paragraphs).toHaveLength(2)
    const text = paragraphs
      .flatMap((paragraph) => paragraph.items)
      .filter((item) => item.kind === 'text')
      .map((item) => item.text)
    expect(text).toEqual(['Title', 'Header cell'])
  })
})

describe('docx stored-result field reader', () => {
  const paragraphsOf = (document: Awaited<ReturnType<typeof readDocx>>['document']) =>
    document.sections.flatMap((section) =>
      section.blocks.flatMap((block) => (block.kind === 'paragraph' ? [block.paragraph] : [])),
    )
  const textOf = (paragraph: { items: Array<{ kind: string; text?: string }> }) =>
    paragraph.items
      .filter((item) => item.kind === 'text')
      .map((item) => item.text)
      .join('')
  const tokens = [
    'IF',
    'HYPERLINK',
    'QUOTE',
    'PAGE',
    'NUMPAGES',
    'TITLE',
    'SUBJECT',
    'AUTHOR',
    'LASTSAVEDBY',
    'FILENAME',
    'DOCPROPERTY',
    'REF',
    'PAGEREF',
    'FORMTEXT',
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
    'SECTIONPAGES',
    'DOCVARIABLE',
    'TOC',
    'EMBED',
    'CONTROL',
  ]

  it('reads fixture stored-result fields in body and stories with result formatting and no notices', async () => {
    const { document, notices } = await readDocx(loadFixture('stored-result-fields.docx'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs.map(textOf)).toEqual([
      'Body merge: Acme Corp / Fixture User',
      'Body variables: North / Embedded result / Control result',
      'Body text fields: Quoted result / Yes',
      'Body form field: Form value',
      'Second page field: Fixture Report / stored-result-fields.docx',
      'Second page number: 2 of 2',
    ])
    const header = document.sections[0].headers.default!.paragraphs[0]
    expect(textOf(header)).toBe('Header field: Fixture Report / Fixture Author')
    const footer = document.sections[0].footers.default!.paragraphs[0]
    expect(textOf(footer)).toContain('Footer field: North - Page')
    expect(
      footer.items
        .filter((item) => item.kind === 'pageField')
        .map((item) => (item.kind === 'pageField' ? item.field : '')),
    ).toEqual(['page', 'totalPages'])
    expect(JSON.stringify(paragraphs)).not.toContain('instrText')
  })

  it('reads every supported token in body and story stored-result fields without notices', async () => {
    const body = `<w:p>${tokens
      .map(
        (token) =>
          simpleField(`${token} sample`, `S-${token}`) +
          complexField(`${token} sample`, `C-${token}`),
      )
      .join('')}</w:p>`
    const headerXml = headerFooterXml(
      'header',
      `<w:p>${tokens.map((token) => simpleField(`${token} sample`, `H-${token}`)).join('')}</w:p>`,
    )
    const footerXml = headerFooterXml(
      'footer',
      `<w:p>${tokens.map((token) => complexField(`${token} sample`, `F-${token}`)).join('')}</w:p>`,
    )
    const { document, notices } = await readDocx(buildDocx({ body, headerXml, footerXml }))
    expect(notices).toEqual([])
    const bodyItems = paragraphsOf(document)[0].items
    expect(
      bodyItems
        .filter((item) => item.kind === 'text')
        .map((item) => (item.kind === 'text' ? item.text : '')),
    ).toEqual(tokens.flatMap((token) => [`S-${token}`, `C-${token}`]))
    const headerItems = document.sections[0].headers.default!.paragraphs[0].items
    expect(
      headerItems
        .filter((item) => item.kind === 'pageField')
        .map((item) => (item.kind === 'pageField' ? item.field : '')),
    ).toEqual(['page', 'totalPages'])
    expect(headerItems.some((item) => item.kind === 'text' && item.text === 'H-MERGEFIELD')).toBe(
      true,
    )
    expect(headerItems.some((item) => item.kind === 'text' && item.text === 'H-PAGE')).toBe(false)
    const footerItems = document.sections[0].footers.default!.paragraphs[0].items
    expect(
      footerItems
        .filter((item) => item.kind === 'pageField')
        .map((item) => (item.kind === 'pageField' ? item.field : '')),
    ).toEqual(['page', 'totalPages'])
    expect(footerItems.some((item) => item.kind === 'text' && item.text === 'F-TITLE')).toBe(true)
    expect(JSON.stringify([bodyItems, headerItems, footerItems]).includes(' sample')).toBe(false)
  })

  it('keeps nested supported field results without notices', async () => {
    const body =
      `<w:p>` +
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
      '<w:r><w:instrText xml:space="preserve"> MERGEFIELD Outer </w:instrText></w:r>' +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
      complexField('TITLE', 'Inner') +
      '<w:r><w:t xml:space="preserve"> tail</w:t></w:r>' +
      '<w:r><w:fldChar w:fldCharType="end"/></w:r>' +
      `</w:p>`
    const { document, notices } = await readDocx(buildDocx({ body }))
    expect(notices).toEqual([])
    const items = paragraphsOf(document)[0].items
    expect(
      items
        .filter((item) => item.kind === 'text')
        .map((item) => (item.kind === 'text' ? item.text : '')),
    ).toEqual(['Inner', ' tail'])
    expect(JSON.stringify(items)).not.toContain('MERGEFIELD')
    expect(JSON.stringify(items)).not.toContain('TITLE')
  })

  it('keeps nested simple stored-result field results without notices', async () => {
    const body =
      '<w:p><w:fldSimple w:instr=" MERGEFIELD Outer ">' +
      '<w:r><w:t>Outer </w:t></w:r>' +
      '<w:fldSimple w:instr=" TITLE "><w:r><w:t>Inner simple</w:t></w:r></w:fldSimple>' +
      '</w:fldSimple></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body }))
    expect(notices).toEqual([])
    expect(textOf(paragraphsOf(document)[0])).toBe('Outer Inner simple')
  })

  it('preserves stored-result run formatting for .docx fields', async () => {
    const body =
      `<w:p>` +
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
      '<w:r><w:instrText xml:space="preserve"> TITLE </w:instrText></w:r>' +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
      '<w:r><w:rPr><w:b/></w:rPr><w:t>Bold result</w:t></w:r>' +
      '<w:r><w:fldChar w:fldCharType="end"/></w:r>' +
      `</w:p>`
    const { document, notices } = await readDocx(buildDocx({ body }))
    expect(notices).toEqual([])
    const item = paragraphsOf(document)[0].items[0]
    expect(item).toMatchObject({ kind: 'text', text: 'Bold result', style: { bold: true } })
  })

  it('keeps malformed .docx fields reported in a notice', async () => {
    const body =
      textParagraph('Visible') +
      '<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>' +
      `<w:p>` +
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
      '<w:r><w:instrText xml:space="preserve"> QUOTE Dangling </w:instrText></w:r>' +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
      '<w:r><w:t>Dangling result</w:t></w:r>' +
      '</w:p>'
    const { document, notices } = await readDocx(buildDocx({ body }))
    expect(notices).toEqual([{ kind: 'fields', count: 2 }])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs.map(textOf)).toEqual(['Visible', '', 'Dangling result'])
  })

  it('keeps result-less .docx fields reported in a notice', async () => {
    const body =
      textParagraph('Visible') +
      `<w:p>${simpleField('TITLE', '')}</w:p>` +
      `<w:p>` +
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
      '<w:r><w:instrText xml:space="preserve"> MERGEFIELD Missing </w:instrText></w:r>' +
      '<w:r><w:fldChar w:fldCharType="end"/></w:r>' +
      '</w:p>'
    const { document, notices } = await readDocx(buildDocx({ body }))
    expect(notices).toEqual([{ kind: 'fields', count: 2 }])
    expect(paragraphsOf(document).map(textOf)).toEqual(['Visible', '', ''])
  })
})

describe('docx inline image reader', () => {
  const paragraphsOf = (document: Awaited<ReturnType<typeof readDocx>>['document']) =>
    document.sections.flatMap((section) =>
      section.blocks.flatMap((block) => (block.kind === 'paragraph' ? [block.paragraph] : [])),
    )
  const imageOf = (
    paragraph: ReturnType<typeof paragraphsOf>[number],
    kind: 'image' | 'anchoredImage' = 'image',
  ) => {
    const item = paragraph.items.find((candidate) => candidate.kind === kind)
    if (!item || (item.kind !== 'image' && item.kind !== 'anchoredImage')) {
      throw new Error(`expected ${kind}`)
    }
    return item
  }

  it('reads inline PNG pictures, extents, media bytes and alt text', async () => {
    const { document, notices } = await readDocx(loadFixture('images.docx'))
    expect(notices).toEqual([])
    expect(document.assets).toHaveLength(2)
    expect(document.assets.map((asset) => asset.mediaType)).toEqual(['image/png', 'image/png'])
    expect(Array.from(document.assets[0].bytes.slice(0, 8))).toEqual([
      0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a,
    ])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const firstImage = paragraphs[1].items.find((item) => item.kind === 'image')
    expect(firstImage).toMatchObject({
      kind: 'image',
      assetId: 'image-1',
      widthTwips: 2160,
      heightTwips: 1080,
      alt: 'Red rectangle',
    })
    const secondParagraph = paragraphs[2].items
    const smallImage = secondParagraph.find((item) => item.kind === 'image')
    expect(smallImage).toMatchObject({
      kind: 'image',
      assetId: 'image-2',
      widthTwips: 720,
      heightTwips: 360,
      alt: 'Blue rectangle',
    })
    expect(
      secondParagraph.some(
        (item) => item.kind === 'text' && item.text === ' right of the picture.',
      ),
    ).toBe(true)
  })

  it('reads JPEG media and emits width and height from the stored extent', async () => {
    const body = `<w:p>${inlinePictureXml('rId5', { cx: 254000, cy: 127000 })}</w:p>`
    const { document, notices } = await readDocx(
      buildDocx({
        body,
        images: [{ id: 'rId5', bytes: jpegStub(), extension: 'jpeg' }],
      }),
    )
    expect(notices).toEqual([])
    expect(document.assets).toHaveLength(1)
    expect(document.assets[0].mediaType).toBe('image/jpeg')
    const paragraph = document.sections[0].blocks[0]
    if (paragraph.kind !== 'paragraph') throw new Error('expected a paragraph')
    const image = paragraph.paragraph.items.find((item) => item.kind === 'image')
    expect(image).toMatchObject({ kind: 'image', widthTwips: 400, heightTwips: 200 })
  })

  it('draws GIF, BMP and WebP inline pictures without a skipped notice', async () => {
    const { document, notices } = await readDocx(loadFixture('more-image-formats.docx'))
    expect(notices).toEqual([])
    expect(document.assets.map((asset) => asset.mediaType)).toEqual([
      'image/gif',
      'image/bmp',
      'image/webp',
      'image/gif',
      'image/bmp',
      'image/webp',
    ])
    expect(Array.from(document.assets[0].bytes.slice(0, 6))).toEqual([
      0x47, 0x49, 0x46, 0x38, 0x37, 0x61,
    ])
    expect(Array.from(document.assets[1].bytes.slice(0, 2))).toEqual([0x42, 0x4d])
    expect(Array.from(document.assets[2].bytes.slice(0, 4))).toEqual([0x52, 0x49, 0x46, 0x46])
    expect(Array.from(document.assets[2].bytes.slice(8, 12))).toEqual([0x57, 0x45, 0x42, 0x50])
    const paragraphs = paragraphsOf(document)
    const inline = paragraphs.flatMap((paragraph) =>
      paragraph.items.filter((item) => item.kind === 'image'),
    )
    expect(inline.map((item) => item.alt)).toEqual(['Body GIF', 'Body BMP', 'Body WebP'])
    for (const item of inline) expect(item).toMatchObject({ widthTwips: 2160, heightTwips: 1080 })
  })

  it('reads safe static SVG pictures and rejects unsafe SVG media', async () => {
    const safe = new TextEncoder().encode(
      '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 10 10"><defs><rect id="box" width="10" height="10" fill="#336699"/></defs><use href="#box"/></svg>',
    )
    const { document, notices } = await readDocx(
      buildDocx({
        body: `<w:p>${inlinePictureXml('rId5', { cx: 914400, cy: 457200 })}</w:p>`,
        images: [{ id: 'rId5', bytes: safe, extension: 'svg' }],
      }),
    )
    expect(notices).toEqual([])
    expect(document.assets.map((asset) => asset.mediaType)).toEqual(['image/svg+xml'])
    expect(paragraphsOf(document)[0].items.find((item) => item.kind === 'image')).toMatchObject({
      widthTwips: 1440,
      heightTwips: 720,
    })
    const unsafe = new TextEncoder().encode(
      '<svg xmlns="http://www.w3.org/2000/svg"><script>alert(1)</script></svg>',
    )
    const rejected = await readDocx(
      buildDocx({
        body: `<w:p>${inlinePictureXml('rId5')}</w:p>`,
        images: [{ id: 'rId5', bytes: unsafe, extension: 'svg' }],
      }),
    )
    expect(rejected.notices).toEqual([{ kind: 'drawing', count: 1 }])
    expect(rejected.document.assets).toEqual([])
  })

  it('draws GIF, BMP and WebP anchored pictures without a skipped notice', async () => {
    const { document, notices } = await readDocx(loadFixture('more-image-formats.docx'))
    expect(notices).toEqual([])
    const anchored = paragraphsOf(document).flatMap((paragraph) =>
      paragraph.items.filter((item) => item.kind === 'anchoredImage'),
    )
    expect(anchored.map((item) => item.alt)).toEqual([
      'Anchored GIF',
      'Anchored BMP',
      'Anchored WebP',
    ])
    expect(anchored.map((item) => item.widthTwips)).toEqual([1134, 1134, 1134])
    expect(anchored.map((item) => item.heightTwips)).toEqual([567, 567, 567])
    expect(anchored.map((item) => item.position.vertical.offsetTwips)).toEqual([7200, 8200, 9200])
  })

  it('reads picture flip flags from .docx inline, anchored and story pictures', async () => {
    const { document, notices } = await readDocx(loadFixture('picture-flips.docx'))
    expect(notices).toEqual([])
    const section = document.sections[0]
    const items = [
      ...section.blocks.flatMap((block) =>
        block.kind === 'paragraph' ? block.paragraph.items : [],
      ),
      ...section.headers.default!.paragraphs.flatMap((paragraph) => paragraph.items),
      ...section.footers.default!.paragraphs.flatMap((paragraph) => paragraph.items),
    ]
    const image = (alt: string) =>
      items.find(
        (item) => (item.kind === 'image' || item.kind === 'anchoredImage') && item.alt === alt,
      )!
    const header = image('Header flip vertical')
    expect(header).toMatchObject({ kind: 'image', flipV: true })
    if (header.kind !== 'image') return
    expect(header.flipH).toBeUndefined()
    const anchored = image('Anchored flip horizontal')
    expect(anchored).toMatchObject({ kind: 'anchoredImage', flipH: true })
    if (anchored.kind !== 'anchoredImage') return
    expect(anchored.flipV).toBeUndefined()
    for (const [alt, flipH, flipV] of [
      ['Inline flip horizontal', true, undefined],
      ['Inline flip vertical', undefined, true],
      ['Inline flip both', true, true],
      ['Footer flip horizontal', true, undefined],
    ] as const) {
      const item = image(alt)
      expect(item.kind).toBe('image')
      if (item.kind !== 'image') return
      expect(item.flipH).toBe(flipH)
      expect(item.flipV).toBe(flipV)
    }
    const plain = image('Inline unflipped')
    expect(plain.kind).toBe('image')
    if (plain.kind !== 'image') return
    expect(plain.flipH).toBeUndefined()
    expect(plain.flipV).toBeUndefined()
  })

  it('reads stored crop fractions and rotation angles from .docx pictures', async () => {
    const { document, notices } = await readDocx(loadFixture('picture-crops-rotations.docx'))
    expect(notices).toEqual([])
    expect(document.assets).toHaveLength(10)
    const paragraphs = paragraphsOf(document)
    const horizontal = imageOf(paragraphs[1])
    expect(horizontal).toMatchObject({
      kind: 'image',
      widthTwips: 2160,
      heightTwips: 1080,
      crop: { left: 0.25, right: 0.25, top: 0, bottom: 0 },
    })
    expect(horizontal.rotation).toBeUndefined()
    const vertical = imageOf(paragraphs[2])
    expect(vertical).toMatchObject({
      kind: 'image',
      widthTwips: 2160,
      heightTwips: 1080,
      crop: { left: 0, right: 0, top: 0.25, bottom: 0.25 },
    })
    expect(vertical.rotation).toBeUndefined()
    const rotated = imageOf(paragraphs[3])
    expect(rotated).toMatchObject({ kind: 'image', rotation: 90 })
    expect(rotated.crop).toBeUndefined()
    const cropRotated = imageOf(paragraphs[4])
    expect(cropRotated).toMatchObject({
      kind: 'image',
      rotation: 90,
      crop: { left: 0, right: 0.25, top: 0, bottom: 0 },
    })

    const behind = imageOf(paragraphs[6], 'anchoredImage')
    expect(behind).toMatchObject({
      kind: 'anchoredImage',
      behindDoc: true,
      crop: { left: 0.25, right: 0.25, top: 0, bottom: 0 },
    })
    expect(behind.rotation).toBeUndefined()
    const front = imageOf(paragraphs[7], 'anchoredImage')
    expect(front).toMatchObject({
      kind: 'anchoredImage',
      behindDoc: false,
      crop: { left: 0, right: 0, top: 0.25, bottom: 0.25 },
    })
    expect(front.rotation).toBeUndefined()
    const rotatedAnchor = imageOf(paragraphs[8], 'anchoredImage')
    expect(rotatedAnchor).toMatchObject({ kind: 'anchoredImage', rotation: 90 })
    expect(rotatedAnchor.crop).toBeUndefined()
    const wrapped = imageOf(paragraphs[9], 'anchoredImage')
    expect(wrapped).toMatchObject({
      kind: 'anchoredImage',
      wrap: 'square',
      rotation: 90,
      crop: { left: 0, right: 0.25, top: 0, bottom: 0 },
      distanceTopTwips: 0,
      distanceBottomTwips: 0,
      distanceLeftTwips: 181,
      distanceRightTwips: 181,
    })

    const headerImage = imageOf(document.sections[0].headers.default!.paragraphs[0])
    expect(headerImage).toMatchObject({
      kind: 'image',
      rotation: 90,
      crop: { left: 0.25, right: 0.25, top: 0, bottom: 0 },
    })
    const footerImage = imageOf(
      document.sections[0].footers.default!.paragraphs[0],
      'anchoredImage',
    )
    expect(footerImage).toMatchObject({
      kind: 'anchoredImage',
      rotation: 90,
      crop: { left: 0.25, right: 0.25, top: 0, bottom: 0 },
    })
  })

  it('normalizes builder picture rotations and omits absent crop values', async () => {
    const body =
      `<w:p>${inlinePictureXml('rId5', { crop: { left: 25000, right: 25000 } })}` +
      `${inlinePictureXml('rId5', { rotation: -90 })}` +
      `${inlinePictureXml('rId5', { rotation: 0 })}</w:p>` +
      `<w:p>${anchoredPictureXml('rId5', {
        crop: { top: 25000 },
        rotation: 90,
        wrap: 'square',
      })}</w:p>`
    const { document, notices } = await readDocx(
      buildDocx({ body, images: [{ id: 'rId5', bytes: pngStub() }] }),
    )
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    const images = paragraphs[0].items.filter((item) => item.kind === 'image')
    expect(images).toHaveLength(3)
    expect(images[0]).toMatchObject({
      kind: 'image',
      crop: { left: 0.25, right: 0.25, top: 0, bottom: 0 },
    })
    expect(images[0].rotation).toBeUndefined()
    expect(images[0].rotationBaseline).toBeUndefined()
    expect(images[1]).toMatchObject({
      kind: 'image',
      rotation: 270,
      rotationBaseline: 'bottom',
    })
    expect(images[1].crop).toBeUndefined()
    expect(images[2].rotation).toBeUndefined()
    expect(images[2].crop).toBeUndefined()
    const anchor = imageOf(paragraphs[1], 'anchoredImage')
    expect(anchor).toMatchObject({
      rotation: 90,
      crop: { left: 0, right: 0.25, top: 0, bottom: 0 },
      distanceLeftTwips: 181,
      distanceRightTwips: 181,
    })
  })

  it('maps stored crop sides onto 180 and 270 degree rotated picture frames', async () => {
    const crop = { left: 10000, right: 20000, top: 30000, bottom: 40000 }
    const body =
      `<w:p>${inlinePictureXml('rId5', { crop, rotation: 180 })}` +
      `${inlinePictureXml('rId5', { crop, rotation: 270 })}</w:p>`
    const { document, notices } = await readDocx(
      buildDocx({ body, images: [{ id: 'rId5', bytes: pngStub() }] }),
    )
    expect(notices).toEqual([])
    const images = paragraphsOf(document)[0].items.filter((item) => item.kind === 'image')
    expect(images[0]).toMatchObject({
      rotation: 180,
      crop: { left: 0.2, right: 0.1, top: 0.4, bottom: 0.3 },
    })
    expect(images[1]).toMatchObject({
      rotation: 270,
      crop: { left: 0.3, right: 0.4, top: 0.2, bottom: 0.1 },
    })
  })

  it('keeps malformed or unsupported .docx picture crops and rotations reported in a notice', async () => {
    const withSrcRect = (attrs: string) =>
      inlinePictureXml('rId5').replace('<a:stretch>', `${attrs}<a:stretch>`)
    const badRotation = inlinePictureXml('rId5').replace('<a:xfrm>', '<a:xfrm rot="not-a-number">')
    const body =
      textParagraph('Visible text') +
      `<w:p>${withSrcRect('<a:srcRect l="-1" r="0" t="0" b="0"/>')}</w:p>` +
      `<w:p>${withSrcRect('<a:srcRect l="60000" r="50000" t="0" b="0"/>')}</w:p>` +
      `<w:p>${badRotation}</w:p>`
    const { document, notices } = await readDocx(
      buildDocx({ body, images: [{ id: 'rId5', bytes: pngStub() }] }),
    )
    expect(notices).toEqual([{ kind: 'drawing', count: 3 }])
    expect(document.assets).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(
      paragraphs.some((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text === 'Visible text'),
      ),
    ).toBe(true)
  })

  it('reports anchored, missing and unsupported drawings without adding images', async () => {
    const body =
      textParagraph('Visible') +
      `<w:p><w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"></wp:anchor></w:drawing></w:r></w:p>` +
      `<w:p>${inlinePictureXml('rId9')}</w:p>`
    const undecodable = await readDocx(
      buildDocx({
        body: `<w:p>${inlinePictureXml('rId5')}</w:p>`,
        images: [{ id: 'rId5', bytes: new Uint8Array([1, 2, 3, 4]) }],
      }),
    )
    const missing = await readDocx(buildDocx({ body }))
    expect(missing.notices).toEqual([{ kind: 'drawing', count: 2 }])
    expect(missing.document.assets).toEqual([])
    expect(undecodable.notices).toEqual([{ kind: 'drawing', count: 1 }])
    expect(undecodable.document.assets).toEqual([])
    const paragraph = undecodable.document.sections[0].blocks[0]
    if (paragraph.kind !== 'paragraph') throw new Error('expected a paragraph')
    expect(paragraph.paragraph.items).toEqual([])
  })

  it('keeps unsupported header and footer pictures reported in a notice', async () => {
    const headerXml = headerFooterXml('header', `<w:p>${inlinePictureXml('rId5')}</w:p>`)
    const { document, notices } = await readDocx(
      buildDocx({
        body: textParagraph('Body'),
        headerXml,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
    )
    expect(notices).toEqual([{ kind: 'drawing', count: 1 }])
    expect(document.assets).toEqual([])
    expect(document.sections[0].headers.default?.paragraphs[0].items).toEqual([])
  })

  it('draws inline pictures in headers and footers', async () => {
    const { document, notices } = await readDocx(loadFixture('header-footer-images.docx'))
    expect(notices).toEqual([])
    expect(document.assets.map((asset) => asset.mediaType)).toEqual([
      'image/png',
      'image/png',
      'image/jpeg',
    ])
    const header = document.sections[0].headers.default!.paragraphs[0]
    expect(header.items.map((item) => item.kind)).toEqual(['text', 'image', 'text'])
    expect(header.items[1]).toMatchObject({
      kind: 'image',
      widthTwips: 1134,
      heightTwips: 567,
      alt: 'Header logo',
    })
  })

  it('draws anchored pictures in headers and footers', async () => {
    const { document, notices } = await readDocx(loadFixture('header-footer-images.docx'))
    expect(notices).toEqual([])
    const footer = document.sections[0].footers.default!.paragraphs[0]
    expect(footer.items.slice(0, 2).map((item) => item.kind)).toEqual([
      'anchoredImage',
      'anchoredImage',
    ])
    expect(footer.items[0]).toMatchObject({
      kind: 'anchoredImage',
      widthTwips: 1134,
      heightTwips: 567,
      behindDoc: true,
      wrap: 'none',
      position: {
        horizontal: { relativeFrom: 'page', offsetTwips: 1134 },
        vertical: { relativeFrom: 'page', offsetTwips: 14000 },
      },
      alt: 'Footer logo',
    })
    expect(footer.items[1]).toMatchObject({
      kind: 'anchoredImage',
      widthTwips: 1134,
      heightTwips: 567,
      behindDoc: false,
      wrap: 'square',
      position: {
        horizontal: { relativeFrom: 'margin', align: 'right' },
        vertical: { relativeFrom: 'page', offsetTwips: 14000 },
      },
      alt: 'Footer badge',
    })
    expect(footer.items.some((item) => item.kind === 'pageField')).toBe(true)
  })
})

describe('docx section reader', () => {
  const headerText = (paragraphs: { items: Array<{ kind: string; text?: string }> }[]) =>
    paragraphs
      .flatMap((paragraph) => paragraph.items)
      .filter((item) => item.kind === 'text')
      .map((item) => item.text)
      .join('')

  it('reads section break boundaries, per-section geometry and inherited variants', async () => {
    const { document, notices } = await readDocx(loadFixture('sections.docx'))
    expect(notices).toEqual([])
    expect(document.sections).toHaveLength(3)
    expect(document.evenAndOddHeaders).toBe(true)
    const [one, two, three] = document.sections
    expect(one.page).toMatchObject({
      widthTwips: 11906,
      heightTwips: 16838,
      marginLeft: 1440,
      headerDistanceTwips: 567,
      footerDistanceTwips: 850,
    })
    expect(one.breakAfter).toBe('nextPage')
    expect(Object.keys(one.headers).sort()).toEqual(['default', 'even'])
    expect(one.differentFirstPage).toBe(false)
    expect(two.page).toMatchObject({
      widthTwips: 16838,
      heightTwips: 11906,
      marginTop: 1080,
      marginBottom: 1080,
      marginLeft: 1800,
      headerDistanceTwips: 720,
      footerDistanceTwips: 1000,
    })
    expect(two.breakAfter).toBe('nextPage')
    expect(two.differentFirstPage).toBe(true)
    expect(Object.keys(two.headers).sort()).toEqual(['default', 'even', 'first'])
    expect(Object.keys(two.footers).sort()).toEqual(['default', 'even', 'first'])
    expect(three.breakAfter).toBeUndefined()
    expect(three.page).toMatchObject({
      widthTwips: 11906,
      heightTwips: 16838,
      marginLeft: 1440,
      headerDistanceTwips: 800,
      footerDistanceTwips: 950,
    })
    expect(three.differentFirstPage).toBe(false)
    expect(Object.keys(three.headers).sort()).toEqual(['default', 'even', 'first'])
    expect(headerText(three.headers.default!.paragraphs)).toBe('Section two default header')
    expect(headerText(three.footers.even!.paragraphs)).toContain('Section two even footer')
    expect(one.blocks).toHaveLength(2)
    expect(two.blocks).toHaveLength(2)
    expect(three.blocks).toHaveLength(1)
  })

  it('inherits unreferenced headers and footers but keeps an explicit empty part blank', async () => {
    const { document, notices } = await readDocx(
      buildDocx({
        body: '',
        sections: [
          {
            blocks: textParagraph('One'),
            headerVariants: [
              {
                type: 'default',
                xml: headerFooterXml('header', textParagraph('First header')),
              },
            ],
            footerVariants: [
              {
                type: 'default',
                xml: headerFooterXml('footer', textParagraph('First footer')),
              },
            ],
          },
          {
            blocks: textParagraph('Two'),
            headerVariants: [
              {
                type: 'default',
                xml: headerFooterXml('header', textParagraph('')),
              },
            ],
          },
        ],
      }),
    )
    expect(notices).toEqual([])
    expect(document.sections).toHaveLength(2)
    const [firstSection, secondSection] = document.sections
    expect(secondSection.breakAfter).toBeUndefined()
    expect(firstSection.breakAfter).toBe('nextPage')
    expect(headerText(secondSection.headers.default!.paragraphs)).toBe('')
    expect(headerText(secondSection.footers.default!.paragraphs)).toBe('First footer')
  })

  it('reads continuous section break types from fixture sections', async () => {
    const { document, notices } = await readDocx(loadFixture('continuous-sections.docx'))
    expect(notices).toEqual([])
    expect(document.sections).toHaveLength(3)
    expect(document.sections.map((section) => section.breakAfter)).toEqual([
      'continuous',
      'nextPage',
      undefined,
    ])
    expect(document.sections.map((section) => section.page.widthTwips)).toEqual([
      12240, 12240, 15840,
    ])
    expect(document.sections.map((section) => section.page.heightTwips)).toEqual([
      15840, 15840, 12240,
    ])
  })

  it('reports an unsupported section break type and still splits the sections', async () => {
    const { document, notices } = await readDocx(
      buildDocx({
        body: '',
        sections: [
          { blocks: textParagraph('One'), breakType: 'nextColumn' },
          { blocks: textParagraph('Two') },
        ],
      }),
    )
    expect(notices).toEqual([{ kind: 'other', count: 1 }])
    expect(document.sections).toHaveLength(2)
    expect(document.sections[0].breakAfter).toBe('nextPage')
  })

  it('reads even-page and odd-page section break types without notices', async () => {
    const { document, notices } = await readDocx(
      buildDocx({
        body: '',
        sections: [
          { blocks: textParagraph('One') },
          { blocks: textParagraph('Two'), breakType: 'evenPage' },
          { blocks: textParagraph('Three'), breakType: 'oddPage' },
        ],
      }),
    )
    expect(notices).toEqual([])
    expect(document.sections.map((section) => section.breakAfter)).toEqual([
      'evenPage',
      'oddPage',
      undefined,
    ])
  })

  it('reads section page-number formats and restart starts from .docx sections', async () => {
    const { document, notices } = await readDocx(loadFixture('page-numbering.docx'))
    expect(notices).toEqual([])
    expect(document.sections.map((section) => section.pageNumberFormat)).toEqual([
      'lowerRoman',
      'upperRoman',
      'upperLetter',
    ])
    expect(document.sections.map((section) => section.pageNumberStart)).toEqual([5, undefined, 5])
    expect(document.evenAndOddHeaders).toBe(true)
  })

  it('reads every supported section page-number format and optional restart', async () => {
    const formats = [
      'decimal',
      'upperRoman',
      'lowerRoman',
      'upperLetter',
      'lowerLetter',
      'ordinal',
      'cardinalText',
      'ordinalText',
    ]
    const { document, notices } = await readDocx(
      buildDocx({
        body: '',
        sections: [
          ...formats.map((format) => ({
            blocks: textParagraph(format),
            sectExtra: `<w:pgNumType w:fmt="${format}" w:start="3"/>`,
          })),
          { blocks: textParagraph('Start only'), sectExtra: '<w:pgNumType w:start="7"/>' },
          { blocks: textParagraph('Format only'), sectExtra: '<w:pgNumType w:fmt="decimal"/>' },
        ],
      }),
    )
    expect(notices).toEqual([])
    expect(document.sections.slice(0, 8).map((section) => section.pageNumberFormat)).toEqual(
      formats,
    )
    expect(document.sections.slice(0, 8).map((section) => section.pageNumberStart)).toEqual([
      3, 3, 3, 3, 3, 3, 3, 3,
    ])
    expect(document.sections[8].pageNumberFormat).toBeUndefined()
    expect(document.sections[8].pageNumberStart).toBe(7)
    expect(document.sections[9].pageNumberFormat).toBe('decimal')
    expect(document.sections[9].pageNumberStart).toBeUndefined()
  })

  it('reads ordinal and text page-number formats from the page-number fixture', async () => {
    const { document, notices } = await readDocx(loadFixture('page-number-text-formats.docx'))
    expect(notices).toEqual([])
    expect(document.sections.map((section) => section.pageNumberFormat)).toEqual([
      'ordinal',
      'cardinalText',
      'ordinalText',
    ])
    expect(document.sections.map((section) => section.pageNumberStart)).toEqual([5, undefined, 5])
  })

  it('reports unsupported section page-number formats and invalid restarts', async () => {
    const { document, notices } = await readDocx(
      buildDocx({
        body: '',
        sections: [
          {
            blocks: textParagraph('Unsupported format'),
            sectExtra: '<w:pgNumType w:fmt="chicago"/>',
          },
          {
            blocks: textParagraph('Zero start'),
            sectExtra: '<w:pgNumType w:fmt="upperRoman" w:start="0"/>',
          },
          {
            blocks: textParagraph('Bad start'),
            sectExtra: '<w:pgNumType w:fmt="decimal" w:start="bad"/>',
          },
        ],
      }),
    )
    expect(notices).toEqual([{ kind: 'other', count: 3 }])
    expect(document.sections[0].pageNumberFormat).toBeUndefined()
    expect(document.sections[0].pageNumberStart).toBeUndefined()
    expect(document.sections[1].pageNumberFormat).toBe('upperRoman')
    expect(document.sections[1].pageNumberStart).toBeUndefined()
    expect(document.sections[2].pageNumberFormat).toBe('decimal')
    expect(document.sections[2].pageNumberStart).toBeUndefined()
  })

  it('reads zero-padded and circled section page-number formats', async () => {
    const { document, notices } = await readDocx(loadFixture('page-number-zero-circle.docx'))
    expect(notices).toEqual([])
    expect(document.sections.map((section) => section.pageNumberFormat)).toEqual([
      'decimalZero',
      'decimalEnclosedCircle',
    ])
  })

  it('reads fixture section line numbering settings', async () => {
    const continuous = await readDocx(loadFixture('line-numbering.docx'))
    expect(continuous.notices).toEqual([])
    expect(continuous.document.sections[0].lineNumbering).toMatchObject({
      start: 1,
      countBy: 2,
      distanceTwips: 720,
      restart: 'continuous',
      style: { family: 'Calibri', sizePt: 11, bold: false, italic: false },
    })
    const restarted = await readDocx(loadFixture('line-numbering-new-page.docx'))
    expect(restarted.notices).toEqual([])
    expect(restarted.document.sections[0].lineNumbering).toMatchObject({
      start: 1,
      countBy: 2,
      distanceTwips: 720,
      restart: 'newPage',
    })
  })

  it('reads line numbering restart modes, defaults and malformed fallbacks', async () => {
    const { document, notices } = await readDocx(
      buildDocx({
        body: '',
        sections: [
          {
            blocks: textParagraph('Section restart'),
            sectExtra: '<w:lnNumType w:restart="newSection"/>',
          },
          {
            blocks: textParagraph('Bad values'),
            sectExtra:
              '<w:lnNumType w:countBy="0" w:start="-2" w:distance="bad" w:restart="bogus"/>',
          },
          {
            blocks: textParagraph('Page restart'),
            sectExtra:
              '<w:lnNumType w:countBy="3" w:start="2" w:distance="180" w:restart="newPage"/>',
          },
        ],
      }),
    )
    expect(notices).toEqual([])
    expect(document.sections[0].lineNumbering).toMatchObject({
      start: 0,
      countBy: 1,
      distanceTwips: 360,
      restart: 'newSection',
    })
    expect(document.sections[1].lineNumbering).toMatchObject({
      start: 0,
      countBy: 1,
      distanceTwips: 360,
      restart: 'newPage',
    })
    expect(document.sections[2].lineNumbering).toMatchObject({
      start: 2,
      countBy: 3,
      distanceTwips: 180,
      restart: 'newPage',
    })
  })

  it('reads fixture paragraph line number suppression', async () => {
    const { document, notices } = await readDocx(loadFixture('suppress-line-numbers.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const byText = (text: string) =>
      paragraphs.find((paragraph) =>
        paragraph.items.some((item) => item.kind === 'text' && item.text === text),
      )!
    expect(byText('One.').props.suppressLineNumbers).toBeUndefined()
    expect(byText('Direct suppressed.').props.suppressLineNumbers).toBe(true)
    expect(byText('Style suppressed.').props.suppressLineNumbers).toBe(true)
    expect(byText('Four.').props.suppressLineNumbers).toBeUndefined()
    expect(byText('Five.').props.suppressLineNumbers).toBe(true)
    expect(byText('Six.').props.suppressLineNumbers).toBeUndefined()
  })

  it('reads paragraph line number suppression toggle overrides', async () => {
    const styles = DEFAULT_STYLES.replace(
      '</w:styles>',
      '<w:style w:type="paragraph" w:styleId="SuppressedStyle">' +
        '<w:name w:val="SuppressedStyle"/><w:basedOn w:val="Normal"/>' +
        '<w:pPr><w:suppressLineNumbers/></w:pPr></w:style></w:styles>',
    )
    const body =
      '<w:p><w:pPr><w:pStyle w:val="SuppressedStyle"/></w:pPr>' +
      '<w:r><w:t>Inherited</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pStyle w:val="SuppressedStyle"/>' +
      '<w:suppressLineNumbers w:val="0"/></w:pPr>' +
      '<w:r><w:t>Disabled</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:suppressLineNumbers w:val="false"/></w:pPr>' +
      '<w:r><w:t>False</w:t></w:r></w:p>'
    const { document, notices } = await readDocx(buildDocx({ body, styles }))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    expect(paragraphs[0].props.suppressLineNumbers).toBe(true)
    expect(paragraphs[1].props.suppressLineNumbers).toBeUndefined()
    expect(paragraphs[2].props.suppressLineNumbers).toBeUndefined()
  })
})

describe('docx symbol run reader', () => {
  it('reads .docx Symbol and Wingdings symbol runs as mapped or fallback glyph text', async () => {
    const body =
      `<w:p>${textRun('Before ')}<w:r><w:sym w:font="Symbol" w:char="F061"/></w:r>` +
      '<w:r><w:sym w:font="Wingdings" w:char="F0FC"/></w:r>' +
      '<w:r><w:rPr><w:b/></w:rPr><w:sym w:font="Symbol" w:char="F0FF"/></w:r>' +
      `${textRun(' after')}</w:p>`
    const headerXml = headerFooterXml(
      'header',
      '<w:p><w:r><w:sym w:font="Symbol" w:char="F062"/></w:r></w:p>',
    )
    const footerXml = footerFooterXmlForSymbol()
    const { document, notices } = await readDocx(buildDocx({ body, headerXml, footerXml }))
    expect(notices).toEqual([])
    const block = document.sections[0].blocks[0]
    if (block.kind !== 'paragraph') throw new Error('expected a paragraph')
    const texts = block.paragraph.items.map((item) => (item.kind === 'text' ? item.text : ''))
    expect(texts).toEqual(['Before ', '\u03B1', '\u2713', '\u25A1', ' after'])
    expect(block.paragraph.items[3]).toMatchObject({ kind: 'text', style: { bold: true } })
    const header = document.sections[0].headers.default!.paragraphs[0]
    expect(header.items[0]).toMatchObject({ kind: 'text', text: '\u03B2' })
    const footer = document.sections[0].footers.default!.paragraphs[0]
    expect(footer.items[0]).toMatchObject({ kind: 'text', text: '\u2713' })
  })

  function footerFooterXmlForSymbol(): string {
    return headerFooterXml(
      'footer',
      '<w:p><w:r><w:sym w:font="Wingdings" w:char="F0FC"/></w:r></w:p>',
    )
  }
})

describe('docx header and footer drawing fallback reader', () => {
  const paragraphText = (items: Array<{ kind: string; text?: string }>) =>
    items
      .filter((item) => item.kind === 'text')
      .map((item) => item.text ?? '')
      .join('')

  it('draws text from .docx header and footer text boxes in story order', async () => {
    const headerXml = headerFooterXml(
      'header',
      `<w:p>${drawingTextBoxXml('Header box', { bold: true })}${textRun(' after')}</w:p>`,
    )
    const footerXml = headerFooterXml('footer', `<w:p>${vmlTextBoxXml('Footer VML')}</w:p>`)
    const { document, notices } = await readDocx(
      buildDocx({ body: textParagraph('Body'), headerXml, footerXml }),
    )
    expect(notices).toEqual([])
    const header = document.sections[0].headers.default!.paragraphs[0]
    expect(paragraphText(header.items)).toBe('Header box after')
    expect(header.items[0]).toMatchObject({
      kind: 'text',
      text: 'Header box',
      style: { bold: true },
    })
    const footer = document.sections[0].footers.default!.paragraphs[0]
    expect(paragraphText(footer.items)).toBe('Footer VML')
  })

  it('ignores decorative .docx header and footer drawings without text', async () => {
    const headerXml = headerFooterXml(
      'header',
      `<w:p>${drawingTextBoxXml()}${textRun('Header only')}</w:p>`,
    )
    const footerXml = headerFooterXml(
      'footer',
      `<w:p>${vmlTextBoxXml()}${textRun('Footer only')}</w:p>`,
    )
    const { document, notices } = await readDocx(
      buildDocx({ body: textParagraph('Body'), headerXml, footerXml }),
    )
    expect(notices).toEqual([])
    const header = document.sections[0].headers.default!.paragraphs[0]
    expect(paragraphText(header.items)).toBe('Header only')
    const footer = document.sections[0].footers.default!.paragraphs[0]
    expect(paragraphText(footer.items)).toBe('Footer only')
  })

  it('keeps non-picture body drawings reported in a skipped-content notice', async () => {
    const { document, notices } = await readDocx(
      buildDocx({ body: `<w:p>${drawingTextBoxXml('Body box')}</w:p>` }),
    )
    expect(notices).toEqual([{ kind: 'drawing', count: 1 }])
    const block = document.sections[0].blocks[0]
    if (block.kind !== 'paragraph') throw new Error('expected a paragraph')
    expect(paragraphText(block.paragraph.items)).toBe('')
  })
})

describe('docx anchored image reader', () => {
  it('reads supported anchored pictures, positions, z-order and media', async () => {
    const { document, notices } = await readDocx(loadFixture('anchored-images.docx'))
    expect(notices).toEqual([])
    expect(document.assets).toHaveLength(2)
    expect(document.assets.map((asset) => asset.mediaType)).toEqual(['image/png', 'image/png'])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const behind = paragraphs[0].items.find((item) => item.kind === 'anchoredImage')
    expect(behind).toMatchObject({
      kind: 'anchoredImage',
      assetId: 'image-1',
      widthTwips: 3600,
      heightTwips: 1800,
      alt: 'Background logo',
      behindDoc: true,
      position: {
        horizontal: { relativeFrom: 'page', offsetTwips: 1440 },
        vertical: { relativeFrom: 'page', offsetTwips: 1440 },
      },
    })
    const front = paragraphs[1].items.find((item) => item.kind === 'anchoredImage')
    expect(front).toMatchObject({
      kind: 'anchoredImage',
      assetId: 'image-2',
      widthTwips: 2880,
      heightTwips: 960,
      alt: 'Front badge',
      behindDoc: false,
      position: {
        horizontal: { relativeFrom: 'margin', align: 'right' },
        vertical: { relativeFrom: 'page', offsetTwips: 2000 },
      },
    })
    expect(
      paragraphs[1].items.some(
        (item) => item.kind === 'text' && item.text.startsWith('Front badge overlaps'),
      ),
    ).toBe(true)
  })

  it('reads top-and-bottom wrap with stored distances', async () => {
    const { document, notices } = await readDocx(loadFixture('top-bottom-wrap.docx'))
    expect(notices).toEqual([])
    const block = document.sections[0].blocks[0]
    if (block.kind !== 'paragraph') throw new Error('expected a paragraph')
    const anchor = block.paragraph.items.find((item) => item.kind === 'anchoredImage')
    expect(anchor).toMatchObject({
      kind: 'anchoredImage',
      assetId: 'image-1',
      widthTwips: 3600,
      heightTwips: 1080,
      alt: 'Wrapped banner',
      behindDoc: false,
      wrap: 'topAndBottom',
      distanceTopTwips: 120,
      distanceBottomTwips: 120,
      position: {
        horizontal: { relativeFrom: 'margin', align: 'center' },
        vertical: { relativeFrom: 'page', offsetTwips: 3000 },
      },
    })
  })

  it('reads square wrap with stored side distances for margin-edge pictures', async () => {
    const { document, notices } = await readDocx(loadFixture('square-wrap.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const right = paragraphs[0].items.find((item) => item.kind === 'anchoredImage')
    expect(right).toMatchObject({
      kind: 'anchoredImage',
      assetId: 'image-1',
      widthTwips: 3600,
      heightTwips: 1080,
      alt: 'Right wrapped picture',
      behindDoc: false,
      wrap: 'square',
      distanceTopTwips: 120,
      distanceBottomTwips: 120,
      distanceLeftTwips: 250,
      distanceRightTwips: 0,
      position: {
        horizontal: { relativeFrom: 'margin', align: 'right' },
        vertical: { relativeFrom: 'page', offsetTwips: 3000 },
      },
    })
    const left = paragraphs[2].items.find((item) => item.kind === 'anchoredImage')
    expect(left).toMatchObject({
      kind: 'anchoredImage',
      assetId: 'image-2',
      widthTwips: 3600,
      heightTwips: 1080,
      alt: 'Left wrapped picture',
      wrap: 'square',
      distanceTopTwips: 120,
      distanceBottomTwips: 120,
      distanceLeftTwips: 0,
      distanceRightTwips: 250,
      position: {
        horizontal: { relativeFrom: 'margin', align: 'left' },
        vertical: { relativeFrom: 'page', offsetTwips: 3000 },
      },
    })
  })

  it('reads centred, offset, column and one-sided square wraps', async () => {
    const square = (options: Parameters<typeof anchoredPictureXml>[1]) =>
      `<w:p>${anchoredPictureXml('rId5', { wrap: 'square', ...options })}${textRun('Text')}</w:p>`
    const body =
      square({ hRelative: 'margin', hAlign: 'left', squareWrapText: 'left' }) +
      square({ hRelative: 'margin', hAlign: 'right', squareWrapText: 'right' }) +
      square({ hRelative: 'margin', hAlign: 'right', squareWrapText: 'largest' }) +
      `<w:p>${anchoredPictureXml('rId5', { wrap: 'tight', hRelative: 'margin', hAlign: 'left', squareWrapText: 'left' })}${textRun('Tight')}</w:p>` +
      `<w:p>${anchoredPictureXml('rId5', { wrap: 'through', hRelative: 'margin', hAlign: 'right', squareWrapText: 'largest' })}${textRun('Through')}</w:p>` +
      square({ hRelative: 'margin', hAlign: 'center' }) +
      square({ hRelative: 'margin', hOffset: 254000 }) +
      square({ hRelative: 'page', hAlign: 'center' }) +
      square({ hRelative: 'column', hAlign: 'left', squareWrapText: '' }) +
      square({ hRelative: 'margin', hAlign: 'right' })
    const { document, notices } = await readDocx(
      buildDocx({ body, images: [{ id: 'rId5', bytes: pngStub() }] }),
    )
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const anchors = paragraphs.flatMap((paragraph) =>
      paragraph.items.filter((item) => item.kind === 'anchoredImage'),
    )
    expect(anchors).toHaveLength(10)
    expect(anchors.map((anchor) => anchor.wrap)).toEqual(Array(10).fill('square'))
    expect(anchors.map((anchor) => anchor.wrapText)).toEqual([
      'left',
      'right',
      'largest',
      'left',
      'largest',
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
    ])
    expect(anchors.map((anchor) => anchor.position.horizontal)).toEqual([
      { relativeFrom: 'margin', align: 'left' },
      { relativeFrom: 'margin', align: 'right' },
      { relativeFrom: 'margin', align: 'right' },
      { relativeFrom: 'margin', align: 'left' },
      { relativeFrom: 'margin', align: 'right' },
      { relativeFrom: 'margin', align: 'center' },
      { relativeFrom: 'margin', offsetTwips: 400 },
      { relativeFrom: 'page', align: 'center' },
      { relativeFrom: 'column', align: 'left' },
      { relativeFrom: 'margin', align: 'right' },
    ])
  })

  it('reads tight and through wrap from .docx anchored pictures with stored distances', async () => {
    const { document, notices } = await readDocx(loadFixture('tight-through-wrap.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const right = paragraphs[0].items.find((item) => item.kind === 'anchoredImage')
    expect(right).toMatchObject({
      kind: 'anchoredImage',
      assetId: 'image-1',
      widthTwips: 3600,
      heightTwips: 1080,
      alt: 'Right tight picture',
      wrap: 'square',
      distanceTopTwips: 120,
      distanceBottomTwips: 120,
      distanceLeftTwips: 250,
      distanceRightTwips: 0,
      position: {
        horizontal: { relativeFrom: 'margin', align: 'right' },
        vertical: { relativeFrom: 'page', offsetTwips: 3000 },
      },
    })
    const left = paragraphs[2].items.find((item) => item.kind === 'anchoredImage')
    expect(left).toMatchObject({
      kind: 'anchoredImage',
      assetId: 'image-2',
      widthTwips: 3600,
      heightTwips: 1080,
      alt: 'Left through picture',
      wrap: 'square',
      distanceTopTwips: 120,
      distanceBottomTwips: 120,
      distanceLeftTwips: 0,
      distanceRightTwips: 250,
      position: {
        horizontal: { relativeFrom: 'margin', align: 'left' },
        vertical: { relativeFrom: 'page', offsetTwips: 3000 },
      },
    })
  })

  it('reads square wrap with stored distances at mid-column positions', async () => {
    const { document, notices } = await readDocx(loadFixture('mid-column-wrap.docx'))
    expect(notices).toEqual([])
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    const anchors = paragraphs.flatMap((paragraph) =>
      paragraph.items.filter((item) => item.kind === 'anchoredImage'),
    )
    expect(anchors).toHaveLength(4)
    expect(anchors.map((anchor) => anchor.alt)).toEqual([
      'Mid column picture',
      'Centred picture',
      'Right aligned picture',
      'Justified picture',
    ])
    for (const anchor of anchors) {
      expect(anchor).toMatchObject({
        kind: 'anchoredImage',
        widthTwips: 3600,
        heightTwips: 1080,
        wrap: 'square',
        behindDoc: false,
        distanceTopTwips: 120,
        distanceBottomTwips: 120,
        distanceLeftTwips: 250,
        distanceRightTwips: 360,
        position: {
          horizontal: { relativeFrom: 'margin', align: 'center' },
          vertical: { relativeFrom: 'page', offsetTwips: 3000 },
        },
      })
    }
  })

  it('reads margin offsets and bottom alignment for anchored pictures', async () => {
    const body = `<w:p>${anchoredPictureXml('rId5', {
      cx: 914400,
      cy: 457200,
      description: 'Margin centered',
      hRelative: 'margin',
      hOffset: 127000,
      vRelative: 'margin',
      vAlign: 'bottom',
    })}</w:p>`
    const { document, notices } = await readDocx(
      buildDocx({ body, images: [{ id: 'rId5', bytes: pngStub() }] }),
    )
    expect(notices).toEqual([])
    const block = document.sections[0].blocks[0]
    if (block.kind !== 'paragraph') throw new Error('expected a paragraph')
    const item = block.paragraph.items[0]
    expect(item).toMatchObject({
      kind: 'anchoredImage',
      widthTwips: 1440,
      heightTwips: 720,
      alt: 'Margin centered',
      behindDoc: false,
      position: {
        horizontal: { relativeFrom: 'margin', offsetTwips: 200 },
        vertical: { relativeFrom: 'margin', align: 'bottom' },
      },
    })
  })

  it('draws .docx anchored pictures with paragraph, line and character relative positions', async () => {
    const body =
      `<w:p>${anchoredPictureXml('rId5', { hRelative: 'character', hOffset: 1270000, vRelative: 'paragraph', vOffset: 254000 })}${textRun('Character')}</w:p>` +
      `<w:p>${anchoredPictureXml('rId5', { id: 2, hRelative: 'character', hAlign: 'right', vRelative: 'line', vAlign: 'bottom' })}${textRun('Line')}</w:p>`
    const { document, notices } = await readDocx(
      buildDocx({ body, images: [{ id: 'rId5', bytes: pngStub() }] }),
    )
    expect(notices).toEqual([])
    const anchors = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph'
        ? block.paragraph.items.filter((item) => item.kind === 'anchoredImage')
        : [],
    )
    expect(anchors).toHaveLength(2)
    expect(anchors[0]).toMatchObject({
      kind: 'anchoredImage',
      position: {
        horizontal: { relativeFrom: 'margin', offsetTwips: 2000 },
        vertical: { relativeFrom: 'margin', offsetTwips: 400 },
      },
    })
    expect(anchors[1]).toMatchObject({
      kind: 'anchoredImage',
      position: {
        horizontal: { relativeFrom: 'margin', align: 'right' },
        vertical: { relativeFrom: 'margin', align: 'bottom' },
      },
    })
  })

  it('reports unsupported or missing anchored pictures while drawing one-sided wrapped pictures', async () => {
    const body =
      `<w:p>${anchoredPictureXml('rId5', { wrap: 'square', hRelative: 'margin', hAlign: 'left', squareWrapText: 'left' })}${textRun('Wrapped')}</w:p>` +
      `<w:p>${anchoredPictureXml('rId5', { hRelative: 'insideMargin' })}${textRun('Paragraph')}</w:p>` +
      `<w:p>${anchoredPictureXml('rId5', { vRelative: 'insideMargin' })}${textRun('Line')}</w:p>` +
      `<w:p>${anchoredPictureXml('rId9')}${textRun('Missing')}</w:p>`
    const { document, notices } = await readDocx(
      buildDocx({ body, images: [{ id: 'rId5', bytes: pngStub() }] }),
    )
    expect(notices).toEqual([{ kind: 'drawing', count: 3 }])
    expect(document.assets).toHaveLength(1)
    const paragraphs = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block.paragraph] : [],
    )
    expect(paragraphs[0].items.find((item) => item.kind === 'anchoredImage')).toMatchObject({
      kind: 'anchoredImage',
      wrap: 'square',
      wrapText: 'left',
    })
    for (const paragraph of paragraphs.slice(1)) {
      expect(paragraph.items.some((item) => item.kind === 'anchoredImage')).toBe(false)
      expect(paragraph.items.some((item) => item.kind === 'text')).toBe(true)
    }
  })

  it('reports anchored pictures inside table cells and headers', async () => {
    const body = tableXml([tableRow([tableCell(`<w:p>${anchoredPictureXml('rId5')}</w:p>`)])], {
      grid: [3000],
    })
    const table = await readDocx(buildDocx({ body, images: [{ id: 'rId5', bytes: pngStub() }] }))
    expect(table.notices).toEqual([{ kind: 'drawing', count: 1 }])
    expect(table.document.assets).toEqual([])

    const headerXml = headerFooterXml('header', `<w:p>${anchoredPictureXml('rId5')}</w:p>`)
    const header = await readDocx(
      buildDocx({
        body: textParagraph('Body'),
        headerXml,
        images: [{ id: 'rId5', bytes: pngStub() }],
      }),
    )
    expect(header.notices).toEqual([{ kind: 'drawing', count: 1 }])
    expect(header.document.assets).toEqual([])
    expect(header.document.sections[0].headers.default!.paragraphs[0].items).toEqual([])
  })
})

describe('docx content control fallbacks', () => {
  const placeholderPr =
    '<w:showingPlcHdr/><w:placeholder><w:docPart w:val="DefaultPlaceholder_1"/></w:placeholder>'
  const bindingPr = `<w:dataBinding w:storeItemID="{11111111-1111-1111-1111-111111111111}" w:xpath="/ns0:root/ns0:item" w:prefixMappings="xmlns:ns0='urn:test'"/>`
  const headerBindingPr = `<w:dataBinding w:storeItemID="{11111111-1111-1111-1111-111111111111}" w:xpath="/ns0:root/ns0:header" w:prefixMappings="xmlns:ns0='urn:test'"/>`
  const paragraphText = (items: Array<{ kind: string; text?: string }>) =>
    items.flatMap((item) => (item.kind === 'text' ? [item.text ?? ''] : [])).join('')

  it('shows .docx content control placeholder text from the glossary', async () => {
    const body =
      textParagraph('Before.') +
      emptyContentControl(placeholderPr) +
      `<w:p>${textRun('Inline: ')}${emptyContentControl(placeholderPr)}${textRun(' after.')}</w:p>` +
      tableXml(
        [
          tableRow([
            tableCell(emptyContentControl(placeholderPr), '<w:tcW w:w="5000" w:type="dxa"/>'),
          ]),
        ],
        { grid: [5000] },
      ) +
      textParagraph('After.')
    const { document, notices } = await readDocx(
      buildDocx({
        body,
        headerXml: headerFooterXml('header', emptyContentControl(placeholderPr)),
        footerXml: headerFooterXml('footer', emptyContentControl(placeholderPr)),
        extraEntries: contentControlFallbackEntries(),
      }),
    )
    expect(notices).toEqual([])
    const section = document.sections[0]
    const bodyParagraphs = section.blocks.flatMap((block) =>
      block.kind === 'paragraph'
        ? [block.paragraph]
        : block.table.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)),
    )
    const bodyTexts = bodyParagraphs.map((paragraph) => paragraphText(paragraph.items))
    expect(bodyTexts).toContain('Before.')
    expect(bodyTexts).toContain('Glossary placeholder text.')
    expect(bodyTexts).toContain('Inline: Glossary placeholder text. after.')
    expect(bodyTexts).toContain('After.')
    expect(paragraphText(section.headers.default!.paragraphs[0].items)).toBe(
      'Glossary placeholder text.',
    )
    expect(paragraphText(section.footers.default!.paragraphs[0].items)).toBe(
      'Glossary placeholder text.',
    )
  })

  it('shows .docx data-bound content control values from custom XML', async () => {
    const body =
      textParagraph('Before bound.') +
      emptyContentControl(bindingPr) +
      textParagraph('After bound.')
    const { document, notices } = await readDocx(
      buildDocx({
        body,
        headerXml: headerFooterXml('header', emptyContentControl(headerBindingPr)),
        extraEntries: contentControlFallbackEntries(),
      }),
    )
    expect(notices).toEqual([])
    const section = document.sections[0]
    const bodyTexts = section.blocks
      .filter((block) => block.kind === 'paragraph')
      .map((block) => (block.kind === 'paragraph' ? paragraphText(block.paragraph.items) : ''))
    expect(bodyTexts).toContain('Bound body value.')
    expect(paragraphText(section.headers.default!.paragraphs[0].items)).toBe('Bound header value.')
  })
})
