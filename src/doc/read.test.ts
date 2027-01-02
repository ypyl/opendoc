import { describe, expect, it } from 'vite-plus/test'
import { loadFixture, replaceLegacyFieldToken } from '../test/reference'
import { isCompoundFile, openCompoundFile } from './cfb'
import { readDoc } from './read'
import { legacyAnchoredLineDocument, legacyWordArtDocument } from '../test/legacy-drawing-fixture'

function findBytes(haystack: Uint8Array, needle: Uint8Array, start = 0): number {
  outer: for (let index = start; index + needle.length <= haystack.length; index += 1) {
    for (let offset = 0; offset < needle.length; offset += 1) {
      if (haystack[index + offset] !== needle[offset]) continue outer
    }
    return index
  }
  return -1
}

function paragraphsOf(document: ReturnType<typeof readDoc>['document']) {
  return document.sections[0].blocks.flatMap((block) =>
    block.kind === 'paragraph' ? [block.paragraph] : [],
  )
}

function paragraphText(paragraph: ReturnType<typeof paragraphsOf>[number]): string {
  return paragraph.items
    .map((item) => (item.kind === 'text' ? item.text : item.kind === 'tab' ? '\t' : ''))
    .join('')
}

function replaceFirstUtf16(bytes: Uint8Array, from: string, to: string): Uint8Array {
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

function headingText(paragraph: ReturnType<typeof paragraphsOf>[number]): string {
  return paragraph.items
    .map((item) =>
      item.kind === 'text'
        ? item.text
        : item.kind === 'pageField'
          ? `{${item.field}}`
          : item.kind === 'tab'
            ? '\t'
            : item.kind,
    )
    .join('')
}

function encodeU32s(values: number[]): Uint8Array {
  const bytes = new Uint8Array(values.length * 4)
  const view = new DataView(bytes.buffer)
  for (const [index, value] of values.entries()) view.setUint32(index * 4, value, true)
  return bytes
}

function hexBytes(hex: string): Uint8Array {
  const bytes = new Uint8Array(hex.length / 2)
  for (let index = 0; index < bytes.length; index += 1) {
    bytes[index] = Number.parseInt(hex.slice(index * 2, index * 2 + 2), 16)
  }
  return bytes
}

const TEST_PNG_SIGNATURE = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
const TEST_JPEG_SIGNATURE = new Uint8Array([0xff, 0xd8, 0xff])
const GIF_IMAGE = hexBytes(
  '47494638396101000100800000000000ffffff21f90401000000002c000000000100010000020144003b',
)
const BMP_IMAGE = hexBytes(
  '424d3a0000000000000036000000280000000100000001000000010018000000000004000000130b0000130b000000000000000000000000ff00',
)
const WEBP_IMAGE = hexBytes(
  '52494646220000005745425056503820160000003001009d012a010001000ec0fe25a400037000000000',
)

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

describe('legacy compound file reader', () => {
  it('reads regular and mini streams from a Word compound file', () => {
    const bytes = loadFixture('legacy-basic.doc')
    expect(isCompoundFile(bytes)).toBe(true)
    const compound = openCompoundFile(bytes)
    expect(compound.hasStream('WordDocument')).toBe(true)
    expect(compound.readStream('WordDocument')!.length).toBeGreaterThan(4096)
    expect(compound.readStream('1Table')!.length).toBeGreaterThan(0)
    expect(compound.readStream('Missing')).toBeUndefined()
  })

  it('refuses malformed, truncated, encrypted and non-Word compound files', () => {
    expect(isCompoundFile(new Uint8Array([1, 2, 3]))).toBe(false)
    expect(() => openCompoundFile(new Uint8Array([1, 2, 3]))).toThrow(/not a compound file/)
    expect(() => openCompoundFile(loadFixture('legacy-basic.doc').slice(0, 100))).toThrow(
      /compound file header is cut short/,
    )
    expect(() => readDoc(loadFixture('legacy-basic.doc').slice(0, 4096))).toThrow(
      /readable legacy \.doc document/,
    )
    const bytes = loadFixture('legacy-basic.doc')
    const word = openCompoundFile(bytes).readStream('WordDocument')!
    const wordAt = findBytes(bytes, word.slice(0, 16))
    expect(wordAt).toBeGreaterThan(0)
    const encrypted = bytes.slice()
    encrypted[wordAt + 11] |= 0x01
    expect(() => readDoc(encrypted)).toThrow(/password protected or encrypted/)
    const noWord = bytes.slice()
    const name = Array.from('WordDocument', (character) => [character.charCodeAt(0), 0]).flat()
    const nameAt = findBytes(noWord, Uint8Array.from(name))
    expect(nameAt).toBeGreaterThan(0)
    noWord[nameAt] = 0x58
    expect(() => readDoc(noWord)).toThrow(/no WordDocument stream/)
  })
})

describe('legacy Word document reader', () => {
  it('reads body paragraphs, page geometry, styles and paragraph properties', () => {
    const { document, notices } = readDoc(loadFixture('legacy-basic.doc'))
    expect(notices).toEqual([])
    expect(document.assets).toEqual([])
    expect(document.sections).toHaveLength(1)
    expect(document.sections[0].page).toMatchObject({
      widthTwips: 12240,
      heightTwips: 15840,
      marginLeft: 1800,
      marginRight: 1440,
      marginTop: 1440,
      marginBottom: 1440,
    })
    const paragraphs = paragraphsOf(document)
    expect(paragraphs).toHaveLength(9)
    expect(paragraphText(paragraphs[0])).toContain('Legacy paragraph one')
    expect(paragraphs[0].style).toMatchObject({ family: 'Calibri', sizePt: 11 })
    expect(paragraphs[0].props).toMatchObject({
      align: 'left',
      spacingBefore: 0,
      spacingAfter: 160,
      lineRule: 'auto',
    })
    expect(paragraphs[0].props.line).toBeCloseTo(256.8, 1)

    expect(paragraphs[1].props).toMatchObject({
      align: 'center',
      spacingBefore: 120,
      spacingAfter: 200,
    })
    const runs = paragraphs[1].items.filter((item) => item.kind === 'text')
    expect(runs.find((run) => run.text.includes('Centred bold'))).toMatchObject({
      style: { family: 'Calibri', sizePt: 14, bold: true, italic: false },
    })
    expect(runs.find((run) => run.text.includes('italic underlined'))).toMatchObject({
      style: { italic: true, underline: true },
    })
    expect(runs.find((run) => run.text === 'struck')).toMatchObject({
      style: { strike: true },
    })

    expect(paragraphs[2].props).toMatchObject({
      align: 'right',
      spacingBefore: 240,
      spacingAfter: 120,
      indentLeft: 720,
      indentRight: 360,
      firstLine: -360,
    })
    expect(paragraphs[3].props).toMatchObject({
      align: 'justify',
      spacingAfter: 120,
      lineRule: 'auto',
      firstLine: 720,
    })
    expect(paragraphs[3].props.line).toBe(360)
    expect(paragraphs[4].props).toMatchObject({ lineRule: 'exact', line: 360 })
    expect(paragraphs[8].props.pageBreakBefore).toBe(true)
    expect(paragraphText(paragraphs[8])).toBe(
      'Page break before starts this paragraph on a new page.',
    )
  })

  it('applies stored legacy run colours to text runs', () => {
    const { document, notices } = readDoc(loadFixture('legacy-text-colours.doc'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs).toHaveLength(4)
    const runs = paragraphs[1].items.filter((item) => item.kind === 'text')
    expect(runs.map((item) => ({ text: item.text, color: item.style.color }))).toEqual([
      { text: 'Default ink ', color: undefined },
      { text: 'red alert', color: '#ff0000' },
      { text: ' and ', color: undefined },
      { text: 'green note', color: '#00b050' },
      { text: ' and ', color: undefined },
      { text: 'blue link', color: '#0000ff' },
      { text: ' in one paragraph.', color: undefined },
    ])

    const paletteOnly = loadFixture('legacy-text-colours.doc').slice()
    const green = new Uint8Array([0x42, 0x2a, 0x0b, 0x70, 0x68, 0x00, 0xb0, 0x50, 0x00])
    const greenAt = findBytes(paletteOnly, green)
    expect(greenAt).toBeGreaterThanOrEqual(0)
    paletteOnly[greenAt + 3] = 0x71
    const paletteRun = paragraphsOf(readDoc(paletteOnly).document)[1].items.find(
      (item) => item.kind === 'text' && item.text === 'green note',
    )
    expect(paletteRun).toMatchObject({ style: { color: '#008000' } })
  })

  it('combines legacy run colours with stored character formatting', () => {
    const paragraphs = paragraphsOf(readDoc(loadFixture('legacy-text-colours.doc')).document)
    const runs = paragraphs[2].items.filter((item) => item.kind === 'text')
    expect(runs.find((item) => item.text === 'Bold orange')?.style).toMatchObject({
      color: '#ed7d31',
      bold: true,
      italic: false,
      underline: false,
      strike: false,
    })
    expect(runs.find((item) => item.text === 'italic purple')?.style).toMatchObject({
      color: '#7030a0',
      bold: false,
      italic: true,
    })
    expect(runs.find((item) => item.text === 'underlined grey')?.style).toMatchObject({
      color: '#595959',
      underline: true,
    })
    expect(runs.find((item) => item.text === 'larger teal')?.style).toMatchObject({
      color: '#008080',
      sizePt: 14,
    })
    expect(runs.find((item) => item.text === 'struck brown')?.style).toMatchObject({
      color: '#833c00',
      strike: true,
    })
    expect(
      runs.find((item) => item.text.startsWith(' words with wrapping text'))?.style,
    ).toMatchObject({ sizePt: 11 })
    expect(
      runs.find((item) => item.text.startsWith(' words with wrapping text'))?.style.color,
    ).toBeUndefined()
  })

  it('keeps default text colour for legacy runs without stored colour', () => {
    const paragraphs = paragraphsOf(readDoc(loadFixture('legacy-text-colours.doc')).document)
    const first = paragraphs[0].items.find((item) => item.kind === 'text')
    const last = paragraphs[3].items.find((item) => item.kind === 'text')
    expect(first?.kind === 'text' ? first.style.color : undefined).toBeUndefined()
    expect(last?.kind === 'text' ? last.style.color : undefined).toBeUndefined()

    const automatic = loadFixture('legacy-text-colours.doc').slice()
    const red = new Uint8Array([0x42, 0x2a, 0x06, 0x70, 0x68, 0xff, 0x00, 0x00, 0x00])
    const redAt = findBytes(automatic, red)
    expect(redAt).toBeGreaterThanOrEqual(0)
    automatic[redAt + 2] = 0
    automatic[redAt + 3] = 0x71
    const redRun = paragraphsOf(readDoc(automatic).document)[1].items.find(
      (item) => item.kind === 'text' && item.text === 'red alert',
    )
    expect(redRun?.kind === 'text' ? redRun.style.color : undefined).toBeUndefined()
  })

  it('reads legacy custom tab stops with stored positions and kinds', () => {
    const { document, notices } = readDoc(loadFixture('legacy-custom-tabs.doc'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs).toHaveLength(7)
    expect(paragraphs.map((paragraph) => paragraph.props.tabs)).toEqual([
      [],
      [{ kind: 'left', posTwips: 2880 }],
      [{ kind: 'center', posTwips: 5760 }],
      [{ kind: 'right', posTwips: 9000 }],
      [
        { kind: 'left', posTwips: 2880 },
        { kind: 'right', posTwips: 9000 },
      ],
      [],
      [],
    ])
    for (const index of [1, 2, 3, 4, 5]) {
      expect(paragraphs[index].items.map((item) => item.kind)).toContain('tab')
    }
    expect(paragraphText(paragraphs[1])).toBe('Left tab:\tvalue starts at the left tab stop.')
    expect(paragraphText(paragraphs[4])).toBe('One\tTwo\tThree')
    expect(paragraphText(paragraphs[5])).toBe('Default:\tdefault tab value')
  })

  it('reads legacy decimal tab stops with stored positions and kinds', () => {
    const { document, notices } = readDoc(loadFixture('legacy-decimal-tabs.doc'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs).toHaveLength(6)
    expect(paragraphs.map((paragraph) => paragraph.props.tabs)).toEqual([
      [],
      [{ kind: 'decimal', posTwips: 2880 }],
      [{ kind: 'decimal', posTwips: 2880 }],
      [{ kind: 'decimal', posTwips: 2880 }],
      [
        { kind: 'decimal', posTwips: 2880 },
        { kind: 'right', posTwips: 5760 },
      ],
      [],
    ])
    for (const index of [1, 2, 3, 4]) {
      expect(paragraphs[index].items.map((item) => item.kind)).toContain('tab')
    }
    expect(paragraphText(paragraphs[1])).toBe('Decimal:\t123.45 tail')
    expect(paragraphText(paragraphs[2])).toBe('Whole:\t42')
    expect(paragraphText(paragraphs[4])).toBe('Mixed:\t12.5\tright end')
  })

  it('reads legacy tab leaders with stored kinds and positions', () => {
    const { document, notices } = readDoc(loadFixture('legacy-tab-leaders.doc'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs).toHaveLength(6)
    expect(paragraphs.map((paragraph) => paragraph.props.tabs)).toEqual([
      [],
      [{ kind: 'left', posTwips: 2880, leader: 'dot' }],
      [{ kind: 'right', posTwips: 5760, leader: 'hyphen' }],
      [{ kind: 'left', posTwips: 3640, leader: 'underscore' }],
      [{ kind: 'left', posTwips: 2880 }],
      [],
    ])
    expect(paragraphText(paragraphs[1])).toBe('Dots\tvalue')
    expect(paragraphText(paragraphs[2])).toBe('Hyphens\tvalue')
    expect(paragraphText(paragraphs[3])).toBe('Underscore\tvalue')
    expect(paragraphText(paragraphs[4])).toBe('Plain\tvalue')
  })

  it('reads legacy heavy and middle-dot tab leaders', () => {
    const heavyBytes = loadFixture('legacy-tab-leaders.doc').slice()
    const leaderTab = new Uint8Array([0x00, 0x01, 0x40, 0x0b, 0x08])
    const leaderAt = findBytes(heavyBytes, leaderTab)
    expect(leaderAt).toBeGreaterThanOrEqual(0)
    heavyBytes[leaderAt + 4] = 0x20
    const heavyResult = readDoc(heavyBytes)
    expect(heavyResult.notices).toEqual([])
    expect(paragraphsOf(heavyResult.document)[1].props.tabs).toEqual([
      { kind: 'left', posTwips: 2880, leader: 'heavy' },
    ])

    const middleBytes = loadFixture('legacy-tab-leaders.doc').slice()
    const plainTab = new Uint8Array([0x00, 0x01, 0x40, 0x0b, 0x00])
    const plainAt = findBytes(middleBytes, plainTab)
    expect(plainAt).toBeGreaterThanOrEqual(0)
    middleBytes[plainAt + 4] = 0x28
    const middleResult = readDoc(middleBytes)
    expect(middleResult.notices).toEqual([])
    expect(paragraphsOf(middleResult.document)[4].props.tabs).toEqual([
      { kind: 'left', posTwips: 2880, leader: 'middleDot' },
    ])
  })

  it('ignores unknown legacy tab leader and kind codes', () => {
    const bytes = loadFixture('legacy-tab-leaders.doc').slice()
    const leaderTab = new Uint8Array([0x00, 0x01, 0x40, 0x0b, 0x08])
    const leaderAt = findBytes(bytes, leaderTab)
    expect(leaderAt).toBeGreaterThanOrEqual(0)
    bytes[leaderAt + 4] = 0x30
    const leaderResult = readDoc(bytes)
    expect(leaderResult.notices).toEqual([])
    expect(paragraphsOf(leaderResult.document)[1].props.tabs).toEqual([])
    expect(paragraphsOf(leaderResult.document)[2].props.tabs).toEqual([
      { kind: 'right', posTwips: 5760, leader: 'hyphen' },
    ])
  })

  it('reads legacy bar tab stops as bar stops', () => {
    const bytes = loadFixture('legacy-custom-tabs.doc').slice()
    const plainTab = new Uint8Array([0x00, 0x01, 0x40, 0x0b, 0x00])
    const at = findBytes(bytes, plainTab)
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at + 4] = 0x04
    const { document, notices } = readDoc(bytes)
    expect(notices).toEqual([])
    expect(paragraphsOf(document)[1].props.tabs).toEqual([{ kind: 'bar', posTwips: 2880 }])
  })

  it('applies legacy named paragraph styles to paragraph properties', () => {
    const { document, notices } = readDoc(loadFixture('legacy-paragraph-styles.doc'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs).toHaveLength(5)
    expect(paragraphs[0].props).toMatchObject({
      align: 'left',
      spacingBefore: 0,
      spacingAfter: 160,
    })
    expect(paragraphs[1].props).toMatchObject({
      align: 'center',
      spacingBefore: 240,
      spacingAfter: 160,
      indentLeft: 0,
      indentRight: 0,
    })
    expect(paragraphs[2].props).toMatchObject({
      align: 'right',
      spacingBefore: 120,
      spacingAfter: 160,
      indentLeft: 720,
      indentRight: 360,
    })
    expect(paragraphs[4].props).toMatchObject({
      align: 'left',
      spacingBefore: 0,
      spacingAfter: 160,
    })
  })

  it('applies legacy named paragraph style character formatting to text runs', () => {
    const paragraphs = paragraphsOf(readDoc(loadFixture('legacy-paragraph-styles.doc')).document)
    const notice = paragraphs[1].items.find((item) => item.kind === 'text')
    expect(notice).toMatchObject({
      style: {
        family: 'Calibri',
        sizePt: 14,
        bold: true,
        italic: false,
        underline: false,
        strike: false,
        color: '#1f4e79',
      },
    })
    const quote = paragraphs[2].items.find((item) => item.kind === 'text')
    expect(quote).toMatchObject({
      style: {
        family: 'Calibri',
        sizePt: 14,
        bold: true,
        italic: true,
        color: '#1f4e79',
      },
    })
  })

  it('inherits legacy named paragraph styles through their base style', () => {
    const paragraphs = paragraphsOf(readDoc(loadFixture('legacy-paragraph-styles.doc')).document)
    expect(paragraphs[2].props).toMatchObject({
      align: 'right',
      spacingBefore: 120,
      spacingAfter: 160,
      indentLeft: 720,
      indentRight: 360,
    })
    expect(paragraphs[2].items[0]).toMatchObject({
      style: {
        sizePt: 14,
        bold: true,
        italic: true,
        color: '#1f4e79',
      },
    })
  })

  it('lets direct legacy paragraph and character formatting override named styles', () => {
    const paragraphs = paragraphsOf(readDoc(loadFixture('legacy-paragraph-styles.doc')).document)
    const direct = paragraphs[3]
    expect(direct.props).toMatchObject({
      align: 'left',
      spacingBefore: 240,
      spacingAfter: 40,
    })
    const runs = direct.items.filter((item) => item.kind === 'text')
    expect(runs).toHaveLength(2)
    expect(runs[0]).toMatchObject({
      text: 'Direct overrides keep style size but use red regular text',
      style: { sizePt: 14, bold: false, color: '#ff0000' },
    })
    expect(runs[1]).toMatchObject({
      text: ' and inherited notice style.',
      style: { sizePt: 14, bold: true, color: '#1f4e79' },
    })
  })

  it('applies legacy named character styles to text runs', () => {
    const { document, notices } = readDoc(loadFixture('legacy-character-styles.doc'))
    expect(notices).toEqual([])
    const blocks = document.sections[0].blocks
    const styled = paragraphsOf(document).find((paragraph) =>
      paragraphText(paragraph).startsWith('Strong style text'),
    )
    const strong = styled?.items.find(
      (item) => item.kind === 'text' && item.text === 'Strong style text',
    )
    expect(strong).toMatchObject({
      kind: 'text',
      text: 'Strong style text',
      style: {
        family: 'Calibri',
        sizePt: 11,
        bold: true,
        italic: false,
        underline: false,
        strike: false,
        color: '#c00000',
      },
    })
    const tableBlock = blocks.find((block) => block.kind === 'table')
    if (!tableBlock || tableBlock.kind !== 'table') throw new Error('missing table')
    expect(tableBlock.table.rows[0].cells[0].paragraphs[0].items[0]).toMatchObject({
      kind: 'text',
      text: 'Strong table cell',
      style: { bold: true, italic: false, color: '#c00000' },
    })
  })

  it('inherits legacy named character styles through their base style', () => {
    const { document, notices } = readDoc(loadFixture('legacy-character-styles.doc'))
    expect(notices).toEqual([])
    const paragraph = paragraphsOf(document).find((candidate) =>
      paragraphText(candidate).includes('Emphasis inherits bold colour'),
    )!
    const emphasis = paragraph.items.find(
      (item) => item.kind === 'text' && item.text.startsWith('Emphasis inherits'),
    )
    expect(emphasis).toMatchObject({
      kind: 'text',
      text: 'Emphasis inherits bold colour and adds italic',
      style: {
        family: 'Calibri',
        sizePt: 11,
        bold: true,
        italic: true,
        color: '#c00000',
      },
    })
    const tableBlock = document.sections[0].blocks.find((block) => block.kind === 'table')
    if (!tableBlock || tableBlock.kind !== 'table') throw new Error('missing table')
    expect(tableBlock.table.rows[0].cells[1].paragraphs[0].items[0]).toMatchObject({
      kind: 'text',
      text: 'Emphasis table cell',
      style: { bold: true, italic: true, color: '#c00000' },
    })
  })

  it('lets direct legacy character formatting override named character styles', () => {
    const { document, notices } = readDoc(loadFixture('legacy-character-styles.doc'))
    expect(notices).toEqual([])
    const paragraph = paragraphsOf(document).find((candidate) =>
      paragraphText(candidate).includes('direct blue regular override'),
    )!
    const direct = paragraph.items.find(
      (item) => item.kind === 'text' && item.text === 'direct blue regular override',
    )
    expect(direct).toMatchObject({
      kind: 'text',
      text: 'direct blue regular override',
      style: {
        family: 'Calibri',
        sizePt: 11,
        bold: false,
        italic: false,
        underline: false,
        strike: false,
        color: '#0000ff',
      },
    })
  })

  it('draws supported legacy body field result text', () => {
    const { document, notices } = readDoc(loadFixture('legacy-body-fields.doc'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs.map(paragraphText)).toEqual([
      'Before legacy body fields.',
      'Start IF true result middle Example link and Quoted body result end.',
      'After legacy body fields.',
    ])
    const text = paragraphs.map(paragraphText).join('\n')
    expect(text).not.toContain('FORMULA')
    expect(text).not.toContain('false result')
    expect(text).not.toContain('example.com')
    expect(text).not.toContain('QUOTE')
  })

  it('keeps formatting and surrounding text around supported legacy body fields', () => {
    const { document, notices } = readDoc(loadFixture('legacy-body-fields.doc'))
    expect(notices).toEqual([])
    const paragraph = paragraphsOf(document)[1]
    const runs = paragraph.items.filter((item) => item.kind === 'text')
    expect(runs.map((item) => item.text)).toEqual([
      'Start ',
      'IF true result middle ',
      'Example link',
      ' and ',
      'Quoted body result',
      ' end.',
    ])
    expect(runs[0]).toMatchObject({ style: { bold: true } })
    expect(runs[2]).toMatchObject({
      text: 'Example link',
      style: { italic: true, bold: false, color: '#0000ff' },
    })
    expect(runs[4]).toMatchObject({
      text: 'Quoted body result',
      style: { underline: true, bold: false },
    })
    expect(runs[5]).toMatchObject({ style: { bold: true } })
  })

  it('draws stored legacy body page number fields without field notices', () => {
    const { document, notices } = readDoc(loadFixture('legacy-body-page-fields.doc'))
    expect(notices).toEqual([])
    expect(paragraphsOf(document).map(paragraphText)).toEqual([
      'First page body field: 1 of 3.',
      'Second page body field: 2 of 3.',
      'Third page body field: 3 of 3.',
    ])
    const text = paragraphsOf(document).map(paragraphText).join('\n')
    expect(text).not.toContain('PAGE')
    expect(text).not.toContain('NUMPAGES')
  })

  it('draws legacy stored-result body fields with arbitrary field codes', () => {
    const patched = replaceFirstUtf16(
      loadFixture('legacy-body-page-fields.doc'),
      ' PAGE ',
      ' TC   ',
    )
    const { document, notices } = readDoc(patched)
    expect(notices).toEqual([])
    expect(paragraphText(paragraphsOf(document)[0])).toBe('First page body field: 1 of 3.')
  })

  it('draws stored legacy body document-information fields without field notices', () => {
    const { document, notices } = readDoc(loadFixture('legacy-body-document-info-fields.doc'))
    expect(notices).toEqual([])
    expect(paragraphsOf(document).map(paragraphText)).toEqual([
      'Title and subject: Fixture Info Title / Fixture Info Subject.',
      'Author and editor: Fixture Info Author / Fixture Info Editor.',
      'File and properties: legacy-body-document-info-fields.doc / Fixture Info Title / Fixture Info Company.',
    ])
    const text = paragraphsOf(document).map(paragraphText).join('\n')
    for (const token of ['TITLE', 'SUBJECT', 'AUTHOR', 'LASTSAVEDBY', 'FILENAME', 'DOCPROPERTY']) {
      expect(text).not.toContain(token)
    }
  })

  it('draws legacy body fields with arbitrary document-information field codes', () => {
    const patched = replaceFirstUtf16(
      loadFixture('legacy-body-document-info-fields.doc'),
      ' TITLE ',
      ' TC    ',
    )
    const { document, notices } = readDoc(patched)
    expect(notices).toEqual([])
    expect(paragraphText(paragraphsOf(document)[0])).toBe(
      'Title and subject: Fixture Info Title / Fixture Info Subject.',
    )
  })

  it('draws stored legacy body reference fields without field notices', () => {
    const { document, notices } = readDoc(loadFixture('legacy-body-reference-fields.doc'))
    expect(notices).toEqual([])
    expect(paragraphsOf(document).map(paragraphText)).toEqual([
      'Reference target text.',
      'Body references: Reference target text. / 1.',
      'Repeated references: Reference target text. / 1.',
    ])
    const text = paragraphsOf(document).map(paragraphText).join('\n')
    expect(text).not.toContain('PAGEREF')
    expect(text).not.toContain('Stale reference')
  })

  it('draws legacy body fields with arbitrary reference field codes', () => {
    const patched = replaceFirstUtf16(
      loadFixture('legacy-body-reference-fields.doc'),
      ' REF ',
      ' TC  ',
    )
    const { document, notices } = readDoc(patched)
    expect(notices).toEqual([])
    expect(paragraphText(paragraphsOf(document)[1])).toBe(
      'Body references: Reference target text. / 1.',
    )
  })

  it('draws stored legacy body form text fields without field notices', () => {
    const { document, notices } = readDoc(loadFixture('legacy-body-form-text-fields.doc'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs.map(paragraphText)).toEqual([
      'Form text: Filled form text end.',
      'Second field: Another value.',
    ])
    expect(
      paragraphs[0].items.find((item) => item.kind === 'text' && item.text === 'Filled form text'),
    ).toMatchObject({ kind: 'text', text: 'Filled form text', style: { bold: true } })
    const text = paragraphs.map(paragraphText).join('\n')
    expect(text).not.toContain('FORMTEXT')
  })

  it('draws legacy body form fields with arbitrary field codes', () => {
    const patched = replaceFirstUtf16(
      loadFixture('legacy-body-form-text-fields.doc'),
      ' FORMTEXT ',
      ' PRIVATE  ',
    )
    const { document, notices } = readDoc(patched)
    expect(notices).toEqual([])
    expect(paragraphText(paragraphsOf(document)[0])).toBe('Form text: Filled form text end.')
  })

  it('draws stored legacy body fields for remaining stored-result codes without field notices', () => {
    const bytes = loadFixture('legacy-stored-result-fields.doc')
    const expected = [
      'Merge and user: Merge value / User value.',
      'Created and saved: 1/2/2026 3:04:05 AM / 1/2/2026 3:04:05 AM.',
      'Variable and object: Variable value / Embed result / Control result.',
    ]
    const { document, notices } = readDoc(bytes)
    expect(notices).toEqual([])
    expect(paragraphsOf(document).map(paragraphText)).toEqual(expected)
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
      const patched = readDoc(replaceLegacyFieldToken(bytes, ' DOCVARIABLE Version ', token))
      expect(patched.notices).toEqual([])
      expect(paragraphsOf(patched.document).map(paragraphText)).toEqual(expected)
    }
  })

  it('draws stored legacy header and footer fields for remaining stored-result codes without field notices', () => {
    const bytes = loadFixture('legacy-stored-result-fields.doc')
    const footerText = (read: ReturnType<typeof readDoc>) =>
      read.document.sections[0].footers.default!.paragraphs.map(headingText)
    const original = readDoc(bytes)
    expect(original.notices).toEqual([])
    expect(footerText(original)).toEqual(['Footer: Story variable / 1.'])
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
      const patched = readDoc(replaceLegacyFieldToken(bytes, ' DOCVARIABLE StoryVar ', token))
      expect(patched.notices).toEqual([])
      expect(footerText(patched)).toEqual(['Footer: Story variable / 1.'])
    }
  })

  it('draws legacy stored-result header and footer fields with arbitrary field codes', () => {
    const bytes = loadFixture('legacy-stored-result-fields.doc')
    const body = readDoc(replaceLegacyFieldToken(bytes, ' DOCVARIABLE Version ', 'FORMCHECKBOX'))
    expect(body.notices).toEqual([])
    expect(paragraphText(paragraphsOf(body.document)[2])).toContain('Variable value')
    const story = readDoc(replaceLegacyFieldToken(bytes, ' DOCVARIABLE StoryVar ', 'PRIVATE'))
    expect(story.notices).toEqual([])
    expect(story.document.sections[0].footers.default!.paragraphs.map(headingText)).toEqual([
      'Footer: Story variable / 1.',
    ])
  })

  it('keeps malformed or result-less legacy body fields reported in a notice', () => {
    const patched = replaceFirstUtf16(
      loadFixture('legacy-body-fields.doc'),
      'Quoted body result',
      '\x15uoted body result',
    )
    const { document, notices } = readDoc(patched)
    expect(notices).toEqual([{ kind: 'fields', count: 1 }])
    expect(paragraphText(paragraphsOf(document)[1])).toContain('uoted body result')
  })

  it('reports malformed legacy body fields with missing delimiters', () => {
    const bytes = loadFixture('legacy-body-fields.doc')
    const missingSeparator = replaceFirstUtf16(
      bytes,
      '"\u0014IF true result\u0015',
      '" IF true result\u0015',
    )
    const missingSeparatorResult = readDoc(missingSeparator)
    expect(missingSeparatorResult.notices).toEqual([{ kind: 'fields', count: 1 }])
    expect(paragraphText(paragraphsOf(missingSeparatorResult.document)[1])).toBe(
      'Start  middle Example link and Quoted body result end.',
    )

    const unclosed = replaceFirstUtf16(bytes, 'Quoted body result\u0015', 'Quoted body result ')
    const unclosedResult = readDoc(unclosed)
    expect(unclosedResult.notices).toEqual([{ kind: 'fields', count: 1 }])
    expect(paragraphText(paragraphsOf(unclosedResult.document)[1])).toContain(
      'Quoted body result  end.',
    )
  })

  it('builds legacy table rows and cells and keeps lists reported', () => {
    const { document, notices } = readDoc(loadFixture('legacy-table.doc'))
    expect(notices).toEqual([])
    const blocks = document.sections[0].blocks
    expect(blocks.map((block) => block.kind)).toEqual(['paragraph', 'table', 'paragraph'])
    const table = blocks[1].kind === 'table' ? blocks[1].table : undefined
    expect(table).toMatchObject({
      gridTwips: [3600, 5400],
      margins: { top: 0, right: 108, bottom: 0, left: 108 },
    })
    expect(table?.rows).toHaveLength(2)
    expect(
      table?.rows[0].cells.map((cell) => ({
        colStart: cell.colStart,
        widthTwips: cell.widthTwips,
        margins: cell.margins,
      })),
    ).toEqual([
      { colStart: 0, widthTwips: 3600, margins: { top: 0, right: 108, bottom: 0, left: 108 } },
      { colStart: 1, widthTwips: 5400, margins: { top: 0, right: 108, bottom: 0, left: 108 } },
    ])
    const cellText = (row: number, column: number) => {
      const cell = table!.rows[row].cells[column]
      return cell.paragraphs.map(paragraphText).join('|')
    }
    expect(cellText(0, 0)).toBe('Cell A1 wraps across several words in its narrower column.')
    expect(cellText(0, 1)).toBe('Cell B1 is centred in the wider column.')
    expect(table!.rows[0].cells[1].paragraphs[0].props.align).toBe('center')
    expect(cellText(1, 0)).toBe('Cell A2 bold italic')
    expect(
      table!.rows[1].cells[0].paragraphs[0].items.find(
        (item) => item.kind === 'text' && item.text === 'bold',
      ),
    ).toMatchObject({ style: { bold: true } })
    expect(
      table!.rows[1].cells[0].paragraphs[0].items.find(
        (item) => item.kind === 'text' && item.text === 'italic',
      ),
    ).toMatchObject({ style: { italic: true } })
    expect(cellText(1, 1)).toBe(
      'Cell B2 wraps onto a second line because its column stores more text than fits on one line.',
    )

    const unsupported = readDoc(loadFixture('legacy-unsupported.doc'))
    expect(unsupported.notices).toEqual([])
    const unsupportedBlocks = unsupported.document.sections[0].blocks
    expect(unsupportedBlocks.map((block) => block.kind)).toEqual([
      'paragraph',
      'table',
      'paragraph',
      'paragraph',
      'paragraph',
      'paragraph',
      'paragraph',
    ])
    const unsupportedTable =
      unsupportedBlocks[1].kind === 'table' ? unsupportedBlocks[1].table : undefined
    expect(unsupportedTable).toMatchObject({ gridTwips: [4500, 4500] })
    expect(
      unsupportedTable?.rows.map((row) =>
        row.cells.map((cell) => cell.paragraphs.map(paragraphText).join('')),
      ),
    ).toEqual([
      ['Cell A1', 'Cell B1'],
      ['Cell A2', 'Cell B2'],
    ])
  })

  it('reads legacy bullet and decimal lists with markers and indents', () => {
    const { document, notices } = readDoc(loadFixture('legacy-lists.doc'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs).toHaveLength(9)
    const bullets = paragraphs.slice(1, 4)
    for (const [index, paragraph] of bullets.entries()) {
      expect(paragraph.items[0]).toMatchObject({
        kind: 'text',
        text: '\u2022',
        style: { family: 'Calibri', sizePt: 11 },
      })
      expect(paragraph.items[1]).toMatchObject({ kind: 'tab' })
      expect(paragraph.items[2]).toMatchObject({
        kind: 'text',
        text: ['First bullet', 'Second bullet', 'Third bullet'][index],
      })
      expect(paragraph.props).toMatchObject({
        indentLeft: 720,
        firstLine: -360,
        tabs: [{ kind: 'left', posTwips: 720 }],
      })
    }
    const numbers = paragraphs.slice(5, 8)
    expect(numbers.map((paragraph) => paragraphText(paragraph))).toEqual([
      '2.\tFirst number',
      '3.\tSecond number',
      '4.\tThird number',
    ])
    for (const paragraph of numbers) {
      expect(paragraph.items[0]).toMatchObject({
        kind: 'text',
        style: { family: 'Calibri', sizePt: 11 },
      })
      expect(paragraph.items[1]).toMatchObject({ kind: 'tab' })
      expect(paragraph.props).toMatchObject({
        indentLeft: 720,
        firstLine: -360,
        tabs: [{ kind: 'left', posTwips: 720 }],
      })
    }
    expect(paragraphText(paragraphs[0])).toBe('Before the legacy lists.')
    expect(paragraphText(paragraphs[4])).toBe('Between the legacy lists.')
    expect(paragraphText(paragraphs[8])).toBe('After the legacy lists.')
  })

  const withoutLegacyListDefinitions = () => {
    const bytes = loadFixture('legacy-lists.doc').slice()
    const at = findBytes(bytes, hexBytes('03000000010000000000000000000000'))
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at] = 0
    bytes[at + 1] = 0
    bytes[at + 2] = 0
    bytes[at + 3] = 0
    return bytes
  }

  it('draws legacy paragraphs with malformed list forms without list markers', () => {
    const { document, notices } = readDoc(withoutLegacyListDefinitions())
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs).toHaveLength(9)
    expect(paragraphs.slice(1, 4).map((paragraph) => paragraph.items)).toEqual([
      [expect.objectContaining({ kind: 'text', text: 'First bullet' })],
      [expect.objectContaining({ kind: 'text', text: 'Second bullet' })],
      [expect.objectContaining({ kind: 'text', text: 'Third bullet' })],
    ])
    expect(paragraphs.slice(5, 8).map(paragraphText)).toEqual([
      'First number',
      'Second number',
      'Third number',
    ])
  })

  it('preserves legacy paragraph text and surrounding layout around malformed list forms', () => {
    const original = paragraphsOf(readDoc(loadFixture('legacy-lists.doc')).document)
    const patched = paragraphsOf(readDoc(withoutLegacyListDefinitions()).document)
    expect(patched.map(paragraphText)).toEqual([
      'Before the legacy lists.',
      'First bullet',
      'Second bullet',
      'Third bullet',
      'Between the legacy lists.',
      'First number',
      'Second number',
      'Third number',
      'After the legacy lists.',
    ])
    for (const [index, paragraph] of patched.entries()) {
      expect(paragraph.props.spacingBefore).toBe(original[index].props.spacingBefore)
      expect(paragraph.props.spacingAfter).toBe(original[index].props.spacingAfter)
    }
  })

  it('draws legacy malformed list forms without a skipped-content notice', () => {
    const { document, notices } = readDoc(withoutLegacyListDefinitions())
    expect(notices).toEqual([])
    expect(paragraphsOf(document)).toHaveLength(9)
  })

  it('draws decimal fallback markers for unsupported legacy number formats', () => {
    const bytes = loadFixture('legacy-lists.doc').slice()
    const at = findBytes(
      bytes,
      hexBytes('01000000000001000000000000000000000000000000000000100000'),
    )
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at + 4] = 0x2a
    const { document, notices } = readDoc(bytes)
    expect(notices).toEqual([])
    const numbers = paragraphsOf(document).slice(5, 8)
    expect(numbers.map(paragraphText)).toEqual([
      '2.\tFirst number',
      '3.\tSecond number',
      '4.\tThird number',
    ])
  })

  it('draws base markers for legacy lists with stored overrides', () => {
    const bytes = loadFixture('legacy-lists.doc').slice()
    const at = findBytes(bytes, hexBytes('03000000010000000000000000000000'))
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at + 12] = 1
    const { document, notices } = readDoc(bytes)
    expect(notices).toEqual([])
    const bullets = paragraphsOf(document).slice(1, 4)
    expect(bullets.map((paragraph) => paragraph.items[0])).toEqual([
      expect.objectContaining({ kind: 'text', text: '\u2022' }),
      expect.objectContaining({ kind: 'text', text: '\u2022' }),
      expect.objectContaining({ kind: 'text', text: '\u2022' }),
    ])
  })

  it('draws supported legacy list format fallbacks and overrides without a skipped-content notice', () => {
    const formatBytes = loadFixture('legacy-lists.doc').slice()
    const levelAt = findBytes(
      formatBytes,
      hexBytes('01000000000001000000000000000000000000000000000000100000'),
    )
    expect(levelAt).toBeGreaterThanOrEqual(0)
    formatBytes[levelAt + 4] = 0x2a
    expect(readDoc(formatBytes).notices).toEqual([])
    const overrideBytes = loadFixture('legacy-lists.doc').slice()
    const lfoAt = findBytes(overrideBytes, hexBytes('03000000010000000000000000000000'))
    expect(lfoAt).toBeGreaterThanOrEqual(0)
    overrideBytes[lfoAt + 12] = 1
    expect(readDoc(overrideBytes).notices).toEqual([])
  })

  it('reads legacy multi-level and letter/Roman list markers', () => {
    const { document, notices } = readDoc(loadFixture('legacy-list-levels.doc'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs).toHaveLength(12)
    expect(paragraphs.map(paragraphText)).toEqual([
      'Before multilevel lists.',
      '1.\tTop one',
      '1.a.\tSub one',
      '1.a.i.\tSubsub one',
      '1.b.\tSub two',
      '2.\tTop two',
      '2.a.\tSub three',
      'Between the lists.',
      'IV.\tRoman four',
      'V.\tRoman five',
      'A)\tSub letter A',
      'After the lists.',
    ])
    expect(paragraphs[2].props).toMatchObject({
      indentLeft: 1440,
      firstLine: -720,
      tabs: [{ kind: 'left', posTwips: 1440 }],
    })
    expect(paragraphs[3].props).toMatchObject({
      indentLeft: 2160,
      firstLine: -1080,
      tabs: [{ kind: 'left', posTwips: 2160 }],
    })
    expect(paragraphs[10].props).toMatchObject({
      indentLeft: 1080,
      firstLine: -720,
      tabs: [{ kind: 'left', posTwips: 1080 }],
    })
    for (const index of [1, 2, 3, 4, 5, 6, 8, 9, 10]) {
      expect(paragraphs[index].items[0]).toMatchObject({
        kind: 'text',
        style: { family: 'Calibri', sizePt: 11 },
      })
      expect(paragraphs[index].items[1]).toMatchObject({ kind: 'tab' })
    }
  })

  it('places legacy list markers with a space suffix', () => {
    const { document, notices } = readDoc(loadFixture('legacy-list-labels.doc'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs[1].items).toHaveLength(2)
    expect(paragraphs[1].items[0]).toMatchObject({
      kind: 'text',
      text: 'a. ',
      style: { family: 'Calibri', sizePt: 11 },
    })
    expect(paragraphs[1].items[1]).toMatchObject({ kind: 'text', text: 'Space suffix item' })
    expect(paragraphText(paragraphs[1])).toBe('a. Space suffix item')
    expect(paragraphText(paragraphs[2])).toContain('b. Space suffix wraps onto following lines')
  })

  it('places legacy list markers with no suffix', () => {
    const { document, notices } = readDoc(loadFixture('legacy-list-labels.doc'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs[3].items).toHaveLength(2)
    expect(paragraphs[3].items[0]).toMatchObject({ kind: 'text', text: 'b.a' })
    expect(paragraphs[3].items[1]).toMatchObject({ kind: 'text', text: 'Nothing suffix item' })
    expect(paragraphText(paragraphs[3])).toBe('b.aNothing suffix item')
    expect(paragraphText(paragraphs[4])).toContain('b.bNothing suffix wraps onto following lines')
  })

  it('keeps legacy list marker tab suffixes unchanged', () => {
    const { document, notices } = readDoc(loadFixture('legacy-list-labels.doc'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs[6].items.map((item) => item.kind)).toEqual(['text', 'tab', 'text'])
    expect(paragraphs[6].items[0]).toMatchObject({ kind: 'text', text: 'a.' })
    expect(paragraphs[6].items[1]).toMatchObject({ kind: 'tab' })
    expect(paragraphText(paragraphs[6])).toBe('a.\tLetter outer root')
    expect(paragraphText(paragraphs[9])).toBe('b.\tLetter outer second')
  })

  it('renders legacy legal list placeholders in decimal', () => {
    const { document, notices } = readDoc(loadFixture('legacy-list-labels.doc'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs.slice(7, 9).map(paragraphText)).toEqual([
      '1.1.\tLegal nested one',
      '1.2.\tLegal nested two',
    ])
    expect(paragraphText(paragraphs[10])).toBe('2.1.\tLegal nested under second')
    for (const index of [7, 8, 10]) {
      expect(paragraphs[index].items.map((item) => item.kind)).toEqual(['text', 'tab', 'text'])
      expect(paragraphs[index].props).toMatchObject({
        indentLeft: 1440,
        firstLine: -720,
        tabs: [{ kind: 'left', posTwips: 1440 }],
      })
    }
  })

  it('keeps non-legal legacy list placeholders in their stored formats', () => {
    const { document, notices } = readDoc(loadFixture('legacy-list-labels.doc'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphText(paragraphs[6])).toBe('a.\tLetter outer root')
    expect(paragraphText(paragraphs[9])).toBe('b.\tLetter outer second')
  })

  it('reads legacy ordinal and text list formats', () => {
    const { document, notices } = readDoc(loadFixture('legacy-list-text-formats.doc'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs).toHaveLength(32)
    expect(paragraphText(paragraphs[1])).toBe('1st First ordinal item')
    expect(paragraphs[1].items).toHaveLength(2)
    expect(paragraphs[1].items[0]).toMatchObject({
      kind: 'text',
      text: '1st ',
      style: { family: 'Calibri', sizePt: 11 },
    })
    expect(paragraphs[1].props).toMatchObject({
      indentLeft: 720,
      firstLine: -360,
      tabs: [{ kind: 'left', posTwips: 720 }],
    })
    expect(paragraphText(paragraphs[7])).toBe('21st Twenty-first ordinal item')
    expect(paragraphText(paragraphs[9])).toBe(
      '101st One hundred first ordinal item with enough words to wrap onto a second line at the stored list text indent.',
    )
    expect(paragraphText(paragraphs[11])).toBe('One One item')
    expect(paragraphText(paragraphs[14])).toBe('Twenty-one Twenty-one item')
    expect(paragraphText(paragraphs[17])).toBe('One hundred one One hundred one item')
    expect(paragraphText(paragraphs[18])).toBe('One thousand One thousand item')
    expect(paragraphText(paragraphs[20])).toBe('First First word item')
    expect(paragraphText(paragraphs[27])).toBe('Twenty-first Twenty-first word item')
    expect(paragraphText(paragraphs[29])).toBe('One hundredth One hundredth word item')
    expect(paragraphText(paragraphs[31])).toBe('One thousandth One thousandth word item')
  })

  it('draws readable fallback markers for legacy private-use bullet list text', () => {
    const bytes = loadFixture('legacy-lists.doc').slice()
    const at = findBytes(bytes, hexBytes('2220'))
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at] = 0xb7
    bytes[at + 1] = 0xf0
    const { document, notices } = readDoc(bytes)
    expect(notices).toEqual([])
    const bullets = paragraphsOf(document).filter((paragraph) =>
      paragraph.items.some((item) => item.kind === 'text' && item.text === '\u2022'),
    )
    expect(bullets.length).toBeGreaterThan(0)
  })

  it('keeps unsupported legacy list suffix values reported without markers', () => {
    const bytes = loadFixture('legacy-list-labels.doc').slice()
    const anchor = hexBytes('0100000004000100000000000000000100000000000000000c100000')
    const at = findBytes(bytes, anchor)
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at + 15] = 3
    const { document, notices } = readDoc(bytes)
    expect(notices).toEqual([{ kind: 'numbering', count: 1 }])
    const paragraphs = paragraphsOf(document)
    const first = paragraphs.find((paragraph) =>
      paragraphText(paragraph).includes('Space suffix item'),
    )!
    expect(first.items.map((item) => item.kind)).toEqual(['text'])
    expect(paragraphText(first)).toBe('Space suffix item')
  })

  it('formats legacy headers and footers as stored', () => {
    const { document, notices } = readDoc(loadFixture('legacy-header-footer.doc'))
    expect(notices).toEqual([])
    expect(document.evenAndOddHeaders).toBe(false)
    const section = document.sections[0]
    expect(section.differentFirstPage).toBe(false)
    expect(section.page).toMatchObject({
      headerDistanceTwips: 567,
      footerDistanceTwips: 850,
    })
    const header = section.headers.default!.paragraphs
    expect(header).toHaveLength(1)
    expect(header[0].props.align).toBe('center')
    expect(header[0].items).toEqual([
      expect.objectContaining({
        kind: 'text',
        text: 'Legacy header',
        style: expect.objectContaining({ family: 'Calibri', sizePt: 11, bold: true }),
      }),
    ])
    const footer = section.footers.default!.paragraphs
    expect(footer).toHaveLength(1)
    expect(footer[0].props.align).toBe('right')
    expect(
      footer[0].items.map((item) =>
        item.kind === 'text'
          ? item.text
          : item.kind === 'pageField'
            ? `{${item.field}}`
            : item.kind,
      ),
    ).toEqual(['Page ', '{page}', ' of ', '{totalPages}'])
    for (const item of footer[0].items) {
      expect(item.style).toMatchObject({ family: 'Calibri', sizePt: 11 })
    }
  })

  it('reads legacy header and footer variants and flags', () => {
    const { document, notices } = readDoc(loadFixture('legacy-header-variants.doc'))
    expect(notices).toEqual([])
    expect(document.evenAndOddHeaders).toBe(true)
    const section = document.sections[0]
    expect(section.differentFirstPage).toBe(true)
    expect(section.page).toMatchObject({
      headerDistanceTwips: 567,
      footerDistanceTwips: 850,
    })
    const headerText = (variant: 'default' | 'first' | 'even') =>
      section.headers[variant]!.paragraphs.map(paragraphText).join('|')
    expect(headerText('default')).toBe('Default legacy header')
    expect(headerText('first')).toBe('First legacy header')
    expect(headerText('even')).toBe('Even legacy header')
    expect(section.headers.first!.paragraphs[0].props.align).toBe('right')
    expect(section.headers.first!.paragraphs[0].items[0]).toMatchObject({
      style: { italic: true },
    })
    expect(section.headers.even!.paragraphs[0].props.align).toBe('left')
    const footerText = (variant: 'default' | 'first' | 'even') =>
      section.footers[variant]!.paragraphs.map(headingText).join('|')
    expect(footerText('default')).toBe('Default footer - Page {page} of {totalPages}')
    expect(footerText('first')).toBe('First footer - Page {page} of {totalPages}')
    expect(footerText('even')).toBe('Even footer - Page {page} of {totalPages}')
  })

  it('draws legacy inline pictures in headers and footers', () => {
    const { document, notices } = readDoc(loadFixture('legacy-header-footer-pictures.doc'))
    expect(notices).toEqual([])
    const header = document.sections[0].headers.default!.paragraphs[0]
    expect(header.props.align).toBe('center')
    expect(header.items.map((item) => item.kind)).toEqual(['image', 'text'])
    expect(header.items[0]).toMatchObject({
      kind: 'image',
      assetId: 'image-1',
      widthTwips: 1440,
      heightTwips: 720,
      style: { family: 'Calibri', sizePt: 11 },
    })
    expect(header.items[1]).toMatchObject({ kind: 'text', text: 'Legacy header text' })
    const asset = document.assets.find((candidate) => candidate.id === 'image-1')!
    expect(asset.mediaType).toBe('image/png')
    expect(Array.from(asset.bytes.slice(0, 8))).toEqual([
      0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a,
    ])
  })

  it('draws legacy header and footer GIF, BMP and WebP pictures', () => {
    const base = loadFixture('legacy-header-footer-pictures.doc')
    let gifBmpBytes = patchImage(base.slice(), TEST_PNG_SIGNATURE, 0, GIF_IMAGE)
    gifBmpBytes = patchImage(gifBmpBytes, TEST_JPEG_SIGNATURE, 0, BMP_IMAGE)
    const gifBmp = readDoc(gifBmpBytes)
    expect(gifBmp.notices).toEqual([])
    expect(
      gifBmp.document.assets.map((asset) => ({
        id: asset.id,
        mediaType: asset.mediaType,
        length: asset.bytes.length,
      })),
    ).toEqual([
      { id: 'image-1', mediaType: 'image/gif', length: 42 },
      { id: 'image-2', mediaType: 'image/bmp', length: 58 },
    ])
    const section = gifBmp.document.sections[0]
    expect(section.headers.default!.paragraphs[0].items[0]).toMatchObject({
      kind: 'image',
      assetId: 'image-1',
      widthTwips: 1440,
      heightTwips: 720,
    })
    expect(section.footers.default!.paragraphs[0].items[0]).toMatchObject({
      kind: 'anchoredImage',
      assetId: 'image-2',
      widthTwips: 1080,
      heightTwips: 540,
    })

    let webpGifBytes = patchImage(base.slice(), TEST_PNG_SIGNATURE, 0, WEBP_IMAGE)
    webpGifBytes = patchImage(webpGifBytes, TEST_JPEG_SIGNATURE, 0, GIF_IMAGE)
    const webpGif = readDoc(webpGifBytes)
    expect(webpGif.notices).toEqual([])
    expect(webpGif.document.assets.map((asset) => asset.mediaType)).toEqual([
      'image/webp',
      'image/gif',
    ])
  })

  it('draws legacy anchored no-wrap pictures in headers and footers', () => {
    const { document, notices } = readDoc(loadFixture('legacy-header-footer-pictures.doc'))
    expect(notices).toEqual([])
    const footer = document.sections[0].footers.default!.paragraphs[0]
    expect(footer.props.align).toBe('center')
    expect(footer.items.map((item) => item.kind)).toEqual([
      'anchoredImage',
      'text',
      'pageField',
      'text',
      'pageField',
    ])
    expect(footer.items[0]).toMatchObject({
      kind: 'anchoredImage',
      assetId: 'image-2',
      widthTwips: 1080,
      heightTwips: 540,
      behindDoc: true,
      wrap: 'none',
      position: {
        horizontal: { relativeFrom: 'margin', align: 'right' },
        vertical: { relativeFrom: 'page', offsetTwips: 14400 },
      },
      distanceTopTwips: 0,
      distanceBottomTwips: 0,
      distanceLeftTwips: 0,
      distanceRightTwips: 0,
      style: { family: 'Calibri', sizePt: 11 },
    })
    expect(footer.items[1]).toMatchObject({ kind: 'text', text: 'Footer note - Page ' })
    expect(footer.items[2]).toMatchObject({ kind: 'pageField', field: 'page' })
    expect(footer.items[3]).toMatchObject({ kind: 'text', text: ' of ' })
    expect(footer.items[4]).toMatchObject({ kind: 'pageField', field: 'totalPages' })
    const asset = document.assets.find((candidate) => candidate.id === 'image-2')!
    expect(asset.mediaType).toBe('image/jpeg')
    expect(Array.from(asset.bytes.slice(0, 3))).toEqual([0xff, 0xd8, 0xff])
  })

  const withoutDrawableFooterPicture = () => {
    const bytes = loadFixture('legacy-header-footer-pictures.doc').slice()
    const wrappedRecord = hexBytes('01040000f01e000040380000272300005b3a0000744000000000')
    const at = findBytes(bytes, wrappedRecord)
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at + 20] = 0xb4
    return bytes
  }

  it('draws placeholders for unsupported legacy header and footer pictures', () => {
    const { document, notices } = readDoc(withoutDrawableFooterPicture())
    expect(notices).toEqual([])
    const section = document.sections[0]
    expect(
      section.headers.default!.paragraphs[0].items.find((item) => item.kind === 'image'),
    ).toMatchObject({ kind: 'image', assetId: 'image-1' })
    const footer = section.footers.default!.paragraphs[0]
    expect(footer.items.some((item) => item.kind === 'anchoredImage')).toBe(false)
    expect(footer.items.map((item) => item.kind)).toEqual([
      'text',
      'pageField',
      'text',
      'pageField',
    ])
    expect(headingText(footer)).toBe('[Picture]Footer note - Page {page} of {totalPages}')
  })

  it('preserves legacy header and footer text around picture placeholders', () => {
    const { document } = readDoc(withoutDrawableFooterPicture())
    const section = document.sections[0]
    expect(headingText(section.headers.default!.paragraphs[0])).toBe('imageLegacy header text')
    expect(headingText(section.footers.default!.paragraphs[0])).toBe(
      '[Picture]Footer note - Page {page} of {totalPages}',
    )
  })

  it('draws legacy header and footer picture placeholders without a skipped-content notice', () => {
    const { document, notices } = readDoc(withoutDrawableFooterPicture())
    expect(notices).toEqual([])
    expect(
      document.sections[0].footers.default!.paragraphs[0].items.some(
        (item) => item.kind === 'text' && item.text.includes('[Picture]'),
      ),
    ).toBe(true)
  })

  it('draws a readable placeholder for unsupported legacy header and footer pictures', () => {
    const bytes = loadFixture('legacy-header-footer-pictures.doc').slice()
    const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
    const at = findBytes(bytes, png)
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at] = 0
    const { document, notices } = readDoc(bytes)
    expect(notices).toEqual([])
    const section = document.sections[0]
    expect(headingText(section.headers.default!.paragraphs[0])).toContain('[Picture]')
    expect(
      section.footers.default!.paragraphs[0].items.some((item) => item.kind === 'anchoredImage'),
    ).toBe(true)
  })

  it('reads legacy wrapped header and footer pictures with stored positions', () => {
    const { document, notices } = readDoc(loadFixture('legacy-header-footer-wrapped-pictures.doc'))
    expect(notices).toEqual([])
    expect(document.assets.map((asset) => ({ id: asset.id, mediaType: asset.mediaType }))).toEqual([
      { id: 'image-1', mediaType: 'image/png' },
      { id: 'image-2', mediaType: 'image/png' },
      { id: 'image-3', mediaType: 'image/png' },
      { id: 'image-4', mediaType: 'image/jpeg' },
    ])
    const section = document.sections[0]
    const header = section.headers.default!.paragraphs[0]
    expect(header.items.map((item) => item.kind)).toEqual([
      'anchoredImage',
      'anchoredImage',
      'text',
      'pageField',
    ])
    expect(header.items[0]).toMatchObject({
      kind: 'anchoredImage',
      assetId: 'image-1',
      widthTwips: 1440,
      heightTwips: 720,
      behindDoc: true,
      wrap: 'topAndBottom',
      position: {
        horizontal: { relativeFrom: 'margin', align: 'left' },
        vertical: { relativeFrom: 'page', offsetTwips: 567 },
      },
    })
    expect(header.items[1]).toMatchObject({
      kind: 'anchoredImage',
      assetId: 'image-2',
      widthTwips: 1440,
      heightTwips: 720,
      behindDoc: true,
      wrap: 'square',
      position: {
        horizontal: { relativeFrom: 'margin', align: 'right' },
        vertical: { relativeFrom: 'page', offsetTwips: 567 },
      },
    })
    const footer = section.footers.default!.paragraphs[0]
    expect(footer.items.map((item) => item.kind)).toEqual([
      'anchoredImage',
      'anchoredImage',
      'text',
      'pageField',
      'text',
      'pageField',
    ])
    expect(footer.items[0]).toMatchObject({
      kind: 'anchoredImage',
      assetId: 'image-3',
      widthTwips: 1440,
      heightTwips: 720,
      behindDoc: false,
      wrap: 'square',
      position: {
        horizontal: { relativeFrom: 'margin', align: 'left' },
        vertical: { relativeFrom: 'page', offsetTwips: 14173 },
      },
    })
    expect(footer.items[1]).toMatchObject({
      kind: 'anchoredImage',
      assetId: 'image-4',
      widthTwips: 1080,
      heightTwips: 540,
      behindDoc: false,
      wrap: 'square',
      position: {
        horizontal: { relativeFrom: 'margin', align: 'right' },
        vertical: { relativeFrom: 'page', offsetTwips: 14400 },
      },
    })
  })

  it('reads legacy tight and through wrapped pictures as margin wrap', () => {
    const { document, notices } = readDoc(loadFixture('legacy-tight-through-wrap.doc'))
    expect(notices).toEqual([])
    expect(
      document.assets.map((asset) => ({
        id: asset.id,
        mediaType: asset.mediaType,
        length: asset.bytes.length,
        head: Array.from(asset.bytes.slice(0, 4)),
      })),
    ).toEqual([
      { id: 'image-1', mediaType: 'image/png', length: 125, head: [0x89, 0x50, 0x4e, 0x47] },
      { id: 'image-2', mediaType: 'image/png', length: 125, head: [0x89, 0x50, 0x4e, 0x47] },
    ])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs).toHaveLength(4)
    expect(paragraphs[0].items[0]).toMatchObject({
      kind: 'anchoredImage',
      assetId: 'image-1',
      widthTwips: 3600,
      heightTwips: 1080,
      behindDoc: false,
      wrap: 'square',
      distanceTopTwips: 120,
      distanceBottomTwips: 120,
      distanceLeftTwips: 249,
      distanceRightTwips: 0,
      position: {
        horizontal: { relativeFrom: 'margin', align: 'right' },
        vertical: { relativeFrom: 'page', offsetTwips: 3000 },
      },
    })
    expect(paragraphs[2].items[0]).toMatchObject({
      kind: 'anchoredImage',
      assetId: 'image-2',
      widthTwips: 3600,
      heightTwips: 1080,
      behindDoc: false,
      wrap: 'square',
      distanceTopTwips: 120,
      distanceBottomTwips: 120,
      distanceLeftTwips: 0,
      distanceRightTwips: 249,
      position: {
        horizontal: { relativeFrom: 'margin', align: 'left' },
        vertical: { relativeFrom: 'page', offsetTwips: 3000 },
      },
    })
    expect(paragraphText(paragraphs[0])).toContain('Tight1')
    expect(paragraphText(paragraphs[1])).toContain('Follow1')
    expect(paragraphText(paragraphs[2])).toContain('Through1')
    expect(paragraphText(paragraphs[3])).toBe('After tight and through wrap.')
  })

  it('draws a printable placeholder instead of unsupported legacy header and footer wrap codes', () => {
    const { document, notices } = readDoc(withoutDrawableFooterPicture())
    expect(notices).toEqual([])
    const footer = document.sections[0].footers.default!
    expect(footer.paragraphs[0].items.some((item) => item.kind === 'anchoredImage')).toBe(false)
    expect(headingText(footer.paragraphs[0])).toContain('[Picture]')
  })

  it('draws legacy bullet and numbered list markers in headers and footers', () => {
    const { document, notices } = readDoc(loadFixture('legacy-header-footer-lists.doc'))
    expect(notices).toEqual([])
    const section = document.sections[0]
    const header = section.headers.default!.paragraphs
    expect(header).toHaveLength(5)
    expect(header.slice(0, 4).map(headingText)).toEqual([
      '\u2022Header bullet one',
      '\u2022Header bullet two',
      '4.\tHeader number four',
      '5.\tHeader number five',
    ])
    expect(header[1].items.map((item) => item.kind)).toEqual(['text', 'text'])
    expect(header[2].items.map((item) => item.kind)).toEqual(['text', 'tab', 'text'])
    expect(header[0].items[0]).toMatchObject({
      kind: 'text',
      text: '\u2022',
      style: { family: 'Calibri', sizePt: 11 },
    })
    expect(header[2].props).toMatchObject({
      indentLeft: 720,
      firstLine: -360,
      tabs: [{ kind: 'left', posTwips: 720 }],
    })
    expect(headingText(header[4])).toBe('Header list note - Page {page}')
    const footer = section.footers.default!.paragraphs
    expect(footer).toHaveLength(3)
    expect(footer.map(headingText)).toEqual([
      'b. Footer letter b',
      'c. Footer letter c',
      'Footer list note - Page {page} of {totalPages}',
    ])
    expect(footer[0].items.map((item) => item.kind)).toEqual(['text', 'text'])
    expect(footer[0].props).toMatchObject({ indentLeft: 720, firstLine: -360 })
  })

  it('draws stored document-information fields in legacy headers and footers without field notices', () => {
    const { document, notices } = readDoc(
      loadFixture('legacy-header-footer-document-info-fields.doc'),
    )
    expect(notices).toEqual([])
    const section = document.sections[0]
    expect(section.headers.default!.paragraphs.map(headingText)).toEqual([
      'Header: Fixture Info Title / legacy-header-footer-document-info-fields.doc.',
    ])
    expect(section.footers.default!.paragraphs.map(headingText)).toEqual([
      'Footer info: Fixture Info Subject / Fixture Info Author.',
      'Footer details: Fixture Info Editor / Fixture Info Title.',
    ])
    const text = [
      ...section.headers.default!.paragraphs.map(headingText),
      ...section.footers.default!.paragraphs.map(headingText),
    ].join('\n')
    for (const token of ['TITLE', 'SUBJECT', 'AUTHOR', 'LASTSAVEDBY', 'FILENAME', 'DOCPROPERTY']) {
      expect(text).not.toContain(token)
    }
  })

  it('draws legacy header and footer fields with arbitrary document-information field codes', () => {
    const patched = replaceFirstUtf16(
      loadFixture('legacy-header-footer-document-info-fields.doc'),
      ' TITLE ',
      ' TC    ',
    )
    const { document, notices } = readDoc(patched)
    expect(notices).toEqual([])
    expect(document.sections[0].headers.default!.paragraphs.map(headingText)).toEqual([
      'Header: Fixture Info Title / legacy-header-footer-document-info-fields.doc.',
    ])
  })

  it('draws stored reference and link fields in legacy headers and footers without field notices', () => {
    const { document, notices } = readDoc(loadFixture('legacy-header-footer-reference-fields.doc'))
    expect(notices).toEqual([])
    const section = document.sections[0]
    expect(section.headers.default!.paragraphs.map(headingText)).toEqual([
      'Header: Example link / Reference target text. / 1.',
    ])
    expect(section.footers.default!.paragraphs.map(headingText)).toEqual([
      'Footer: 1 / Reference target text. / Example link.',
    ])
    const text = [
      ...section.headers.default!.paragraphs.map(headingText),
      ...section.footers.default!.paragraphs.map(headingText),
    ].join('\n')
    expect(text).not.toContain('PAGEREF')
    expect(text).not.toContain('HYPERLINK')
    expect(text).not.toContain('example.com')
  })

  it('draws legacy header and footer fields with arbitrary reference field codes', () => {
    const patched = replaceFirstUtf16(
      loadFixture('legacy-header-footer-reference-fields.doc'),
      ' REF ',
      ' XE  ',
    )
    const { document, notices } = readDoc(patched)
    expect(notices).toEqual([])
    expect(document.sections[0].headers.default!.paragraphs.map(headingText)).toEqual([
      'Header: Example link / Reference target text. / 1.',
    ])
  })

  it('draws legacy body column breaks as page breaks', () => {
    const patched = replaceFirstUtf16(
      loadFixture('legacy-basic.doc'),
      'Legacy paragraph one',
      'Legacy\x0eparagraph one',
    )
    const { document, notices } = readDoc(patched)
    expect(notices).toEqual([])
    const paragraph = paragraphsOf(document)[0]
    expect(paragraph.items.map((item) => item.kind)).toEqual(['text', 'pageBreak', 'text'])
    for (const item of paragraph.items) {
      if (item.kind === 'text') expect(item.style).toMatchObject({ family: 'Calibri', sizePt: 11 })
    }
  })

  it('draws legacy header and footer column breaks as line breaks', () => {
    const patched = replaceFirstUtf16(
      replaceFirstUtf16(
        loadFixture('legacy-header-footer.doc'),
        'Legacy header',
        'Legacy\x0eheader',
      ),
      'Page ',
      'P\x0eage',
    )
    const { document, notices } = readDoc(patched)
    expect(notices).toEqual([])
    const section = document.sections[0]
    expect(section.headers.default!.paragraphs[0].items.map((item) => item.kind)).toEqual([
      'text',
      'break',
      'text',
    ])
    expect(section.footers.default!.paragraphs[0].items.map((item) => item.kind)).toContain('break')
  })

  it('draws legacy header and footer section breaks as line breaks', () => {
    const patched = replaceFirstUtf16(
      replaceFirstUtf16(
        loadFixture('legacy-header-footer.doc'),
        'Legacy header',
        'Legacy\x0cheader',
      ),
      'Page ',
      'P\x0cage',
    )
    const { document, notices } = readDoc(patched)
    expect(notices).toEqual([])
    const section = document.sections[0]
    expect(section.headers.default!.paragraphs[0].items.map((item) => item.kind)).toEqual([
      'text',
      'break',
      'text',
    ])
    expect(section.footers.default!.paragraphs[0].items.map((item) => item.kind)).toContain('break')
  })

  it('preserves legacy header and footer story order around section breaks', () => {
    const patched = replaceFirstUtf16(
      replaceFirstUtf16(
        loadFixture('legacy-header-footer.doc'),
        'Legacy header',
        'Legacy\x0cheader',
      ),
      'Page ',
      'P\x0cage',
    )
    const { document } = readDoc(patched)
    const section = document.sections[0]
    expect(headingText(section.headers.default!.paragraphs[0])).toBe('Legacybreakheader')
    expect(section.footers.default!.paragraphs[0].items.map((item) => item.kind)).toEqual([
      'text',
      'break',
      'text',
      'pageField',
      'text',
      'pageField',
    ])
  })

  it('draws legacy header and footer note and comment references without marker characters', () => {
    const patched = replaceFirstUtf16(
      replaceFirstUtf16(
        loadFixture('legacy-header-footer.doc'),
        'Legacy header',
        'Legacy\x02header',
      ),
      'Page ',
      'Page\x05',
    )
    const { document, notices } = readDoc(patched)
    expect(notices).toEqual([])
    const section = document.sections[0]
    expect(headingText(section.headers.default!.paragraphs[0])).toBe('Legacyheader')
    expect(headingText(section.footers.default!.paragraphs[0])).toBe('Page{page} of {totalPages}')
    const story = [
      ...section.headers.default!.paragraphs.map(headingText),
      ...section.footers.default!.paragraphs.map(headingText),
    ].join('')
    expect(story).not.toContain('\u0002')
    expect(story).not.toContain('\u0005')
  })

  it('preserves legacy header and footer text and page fields around note and comment references', () => {
    const patched = replaceFirstUtf16(
      replaceFirstUtf16(
        loadFixture('legacy-header-footer.doc'),
        'Legacy header',
        'Legacy\x02header',
      ),
      'Page ',
      'Page\x05',
    )
    const { document } = readDoc(patched)
    const section = document.sections[0]
    expect(section.headers.default!.paragraphs[0].items).toEqual([
      expect.objectContaining({ kind: 'text', text: 'Legacyheader' }),
    ])
    expect(section.footers.default!.paragraphs[0].items.map((item) => item.kind)).toEqual([
      'text',
      'pageField',
      'text',
      'pageField',
    ])
  })

  it('draws legacy header and footer note, comment and break fallbacks without a skipped-content notice', () => {
    const patched = replaceFirstUtf16(
      replaceFirstUtf16(
        replaceFirstUtf16(
          loadFixture('legacy-header-footer.doc'),
          'Legacy header',
          'Legacy\x0cheader',
        ),
        'Page ',
        'P\x02age',
      ),
      ' of ',
      ' \x05f ',
    )
    const { document, notices } = readDoc(patched)
    expect(notices).toEqual([])
    expect(headingText(document.sections[0].headers.default!.paragraphs[0])).toBe(
      'Legacybreakheader',
    )
  })

  it('names malformed or result-less legacy headers and footers in a notice', () => {
    const patched = replaceFirstUtf16(
      loadFixture('legacy-header-footer-document-info-fields.doc'),
      'Fixture Info Title',
      '\x15ixture Info Title',
    )
    const { document, notices } = readDoc(patched)
    expect(notices).toEqual([{ kind: 'fields', count: 1 }])
    expect(document.sections[0].headers.default!.paragraphs.map(headingText)).toEqual([
      'Header: ixture Info Title / legacy-header-footer-document-info-fields.doc.',
    ])
  })

  it('draws legacy header and footer table cell text in story order', () => {
    const patched = replaceFirstUtf16(
      replaceFirstUtf16(
        loadFixture('legacy-header-footer.doc'),
        'Legacy header',
        'Legacy\x07header',
      ),
      'Page ',
      'P\x07age',
    )
    const { document, notices } = readDoc(patched)
    expect(notices).toEqual([])
    const section = document.sections[0]
    expect(section.headers.default!.paragraphs.map(headingText)).toEqual(['Legacy', 'header'])
    expect(section.footers.default!.paragraphs.map(headingText)).toEqual([
      'P',
      'age{page} of {totalPages}',
    ])
  })

  it('skips blank legacy header and footer table delimiter paragraphs', () => {
    const patched = replaceFirstUtf16(
      replaceFirstUtf16(
        loadFixture('legacy-header-footer.doc'),
        'Legacy header',
        'Legacy\x07\x07heade',
      ),
      'Page ',
      '\x07Page',
    )
    const { document, notices } = readDoc(patched)
    expect(notices).toEqual([])
    const section = document.sections[0]
    expect(section.headers.default!.paragraphs.map(headingText)).toEqual(['Legacy', 'heade'])
    expect(section.footers.default!.paragraphs.map(headingText)).toEqual([
      'Page{page} of {totalPages}',
    ])
  })

  it('keeps the headersFooters notice when the legacy header table is malformed', () => {
    const bytes = loadFixture('legacy-header-footer.doc').slice()
    const cps = [0, 0, 0, 0, 0, 0, 0, 2, 17, 19, 54, 69, 104, 106]
    const needle = new Uint8Array(cps.length * 4)
    const view = new DataView(needle.buffer)
    for (const [index, cp] of cps.entries()) view.setUint32(index * 4, cp, true)
    const at = findBytes(bytes, needle)
    expect(at).toBeGreaterThanOrEqual(0)
    new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).setUint32(at + 12 * 4, 200, true)
    const { document, notices } = readDoc(bytes)
    expect(notices).toContainEqual({ kind: 'headersFooters', count: 1 })
    expect(document.sections[0].headers).toEqual({})
    expect(document.sections[0].footers).toEqual({})
    expect(paragraphsOf(document)).toHaveLength(2)
  })

  it('reads legacy table rows with vertically merged split cells', () => {
    const { document, notices } = readDoc(loadFixture('legacy-table-merge-split.doc'))
    expect(notices).toEqual([])
    const blocks = document.sections[0].blocks
    expect(blocks.map((block) => block.kind)).toEqual(['paragraph', 'table', 'paragraph'])
    const table = blocks[1].kind === 'table' ? blocks[1].table : undefined
    expect(table?.gridTwips).toEqual([3200, 4800])
    expect(table?.rows).toHaveLength(3)
    if (!table) throw new Error('missing table')
    const first = table.rows[0]
    expect(first.canSplit).toBe(true)
    expect(first.cells.map((cell) => cell.vMerge)).toEqual(['restart', 'none'])
    expect(first.cells[0].shading).toBe('#d9e2f3')
    expect(paragraphText(first.cells[0].paragraphs[0])).toBe('Merged top')
    expect(first.cells[1].shading).toBe('#fff2cc')
    expect(first.cells[1].paragraphs).toHaveLength(56)
    expect(paragraphText(first.cells[1].paragraphs[0])).toBe('Split line 1.')
    expect(paragraphText(first.cells[1].paragraphs[55])).toBe('Split line 56.')
    const second = table.rows[1]
    expect(second.cells.map((cell) => cell.vMerge)).toEqual(['continue', 'none'])
    expect(paragraphText(second.cells[1].paragraphs[0])).toBe('Second right')
    const third = table.rows[2]
    expect(third.cells.map((cell) => paragraphText(cell.paragraphs[0]))).toEqual([
      'After merge left',
      'After merge right',
    ])
  })

  it('reads legacy section geometry and per-section headers and footers', () => {
    const { document, notices } = readDoc(loadFixture('legacy-sections.doc'))
    expect(notices).toEqual([])
    expect(document.sections).toHaveLength(3)
    const [first, second, third] = document.sections
    expect(first.page).toMatchObject({
      widthTwips: 11906,
      heightTwips: 16838,
      marginTop: 1440,
      marginRight: 1440,
      marginBottom: 1440,
      marginLeft: 1800,
      headerDistanceTwips: 567,
      footerDistanceTwips: 850,
    })
    expect(second.page).toMatchObject({
      widthTwips: 16838,
      heightTwips: 11906,
      marginTop: 1080,
      marginRight: 1440,
      marginBottom: 1080,
      marginLeft: 1800,
      headerDistanceTwips: 720,
      footerDistanceTwips: 1000,
    })
    expect(third.page).toMatchObject({
      widthTwips: 11906,
      heightTwips: 16838,
      marginTop: 1440,
      marginRight: 1440,
      marginBottom: 1440,
      marginLeft: 1800,
      headerDistanceTwips: 900,
      footerDistanceTwips: 800,
    })
    expect(first.differentFirstPage).toBe(false)
    expect(second.differentFirstPage).toBe(true)
    expect(third.differentFirstPage).toBe(false)
    expect(first.breakAfter).toBe('nextPage')
    expect(second.breakAfter).toBe('nextPage')
    expect(third.breakAfter).toBeUndefined()
    const blockTexts = (section: (typeof document.sections)[number]) =>
      section.blocks.map((block) =>
        block.kind === 'paragraph' ? paragraphText(block.paragraph) : block.kind,
      )
    expect(blockTexts(first)).toEqual(['Legacy section one page.'])
    expect(blockTexts(second)).toEqual([
      'Legacy section two page one.',
      'Legacy section two page two.',
    ])
    expect(blockTexts(third)).toEqual(['Legacy section three page.'])
    const storyText = (story: { paragraphs: ReturnType<typeof paragraphsOf> } | undefined) =>
      story?.paragraphs.map(headingText).join('|')
    expect(storyText(first.headers.default)).toBe('Legacy section one header')
    expect(first.headers.default!.paragraphs[0].props.align).toBe('center')
    expect(first.headers.default!.paragraphs[0].items[0]).toMatchObject({
      style: { family: 'Calibri', sizePt: 11, bold: true },
    })
    expect(storyText(first.footers.default)).toBe(
      'Section one footer - Page {page} of {totalPages}',
    )
    expect(storyText(second.headers.default)).toBe('Legacy section two default header')
    expect(storyText(second.headers.first)).toBe('Legacy section two first header')
    expect(second.headers.first!.paragraphs[0].items[0]).toMatchObject({
      style: { italic: true },
    })
    expect(storyText(second.footers.default)).toBe(
      'Section two default footer - Page {page} of {totalPages}',
    )
    expect(storyText(second.footers.first)).toBe(
      'Section two first footer - Page {page} of {totalPages}',
    )
    expect(storyText(third.headers.default)).toBe('Legacy section two default header')
    expect(storyText(third.footers.default)).toBe(
      'Section two default footer - Page {page} of {totalPages}',
    )
  })

  it('reads legacy inline picture crops and cropped frame sizes', () => {
    const { document, notices } = readDoc(loadFixture('legacy-inline-picture-cropping.doc'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs).toHaveLength(5)
    const imageAt = (index: number) =>
      paragraphs[index].items.find((item) => item.kind === 'image')!
    expect(imageAt(1)).toMatchObject({
      kind: 'image',
      widthTwips: 2160,
      heightTwips: 1080,
      crop: { left: 0.25, right: 0.25, top: 0, bottom: 0 },
    })
    expect(imageAt(2)).toMatchObject({
      kind: 'image',
      widthTwips: 2160,
      heightTwips: 1080,
      crop: { left: 0, right: 0, top: 0.25, bottom: 0.25 },
    })
    expect(imageAt(3)).toMatchObject({
      kind: 'image',
      widthTwips: 1440,
      heightTwips: 720,
      crop: { left: 0.25, right: 0.25, top: 0.25, bottom: 0.25 },
    })
    expect(paragraphs[1].items.map((item) => item.kind)).toEqual(['text', 'image', 'text'])
    expect(document.assets).toHaveLength(3)
  })

  it('draws placeholders for unsupported or malformed legacy body pictures', () => {
    const bytes = loadFixture('legacy-inline-picture-cropping.doc').slice()
    const at = findBytes(bytes, hexBytes('b4000000b4000000'))
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at] = 0x1c
    bytes[at + 1] = 0x02
    const { document, notices } = readDoc(bytes)
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs).toHaveLength(5)
    expect(paragraphs[1].items.some((item) => item.kind === 'image')).toBe(false)
    expect(paragraphText(paragraphs[1])).toContain('[Picture]')
    expect(paragraphs[2].items.some((item) => item.kind === 'image')).toBe(true)
  })

  it('preserves legacy body paragraph text around picture placeholders', () => {
    const bytes = loadFixture('legacy-pictures.doc').slice()
    const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
    const at = findBytes(bytes, png)
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at] = 0
    const { document, notices } = readDoc(bytes)
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs.map(paragraphText)).toEqual([
      'Legacy figures follow.',
      '[Picture]',
      'Left  right of the picture.',
      'Photo  after the photo.',
      'After the pictures.',
    ])
  })

  it('reads rotated legacy header and footer pictures', () => {
    const { document, notices } = readDoc(loadFixture('legacy-header-footer-rotated-pictures.doc'))
    expect(notices).toEqual([])
    expect(document.sections).toHaveLength(1)
    const section = document.sections[0]
    const headerItems = section.headers.default?.paragraphs[0].items ?? []
    expect(headerItems.map((item) => item.kind)).toEqual(['text', 'image', 'text'])
    expect(headerItems[1]).toMatchObject({
      kind: 'image',
      rotation: 90,
      widthTwips: 1441,
      heightTwips: 721,
    })
    const footerItems = section.footers.default?.paragraphs[0].items ?? []
    expect(footerItems.map((item) => item.kind)).toEqual([
      'anchoredImage',
      'text',
      'pageField',
      'text',
      'pageField',
    ])
    expect(footerItems[0]).toMatchObject({
      kind: 'anchoredImage',
      rotation: 90,
      widthTwips: 1081,
      heightTwips: 541,
    })
    const footerImage = footerItems[0]
    expect(footerImage.kind === 'anchoredImage' ? footerImage.crop : undefined).toMatchObject({
      right: 0,
      top: 0,
      bottom: 0,
    })
    expect(footerImage.kind === 'anchoredImage' ? footerImage.crop!.left : 0).toBeCloseTo(0.25, 2)
    expect(document.assets).toHaveLength(2)
  })

  it('reads legacy header and footer inline rotated pictures with stored crops', () => {
    const { document, notices } = readDoc(
      loadFixture('legacy-header-footer-inline-picture-crop-rotation.doc'),
    )
    expect(notices).toEqual([])
    const section = document.sections[0]
    const headerImage = section.headers.default!.paragraphs[0].items.find(
      (item) => item.kind === 'image',
    )
    expect(headerImage).toMatchObject({
      kind: 'image',
      rotation: 90,
      widthTwips: 1441,
      heightTwips: 721,
    })
    expect(headerImage?.kind === 'image' ? headerImage.crop : undefined).toMatchObject({
      top: 0,
      bottom: 0,
    })
    expect(headerImage?.kind === 'image' ? headerImage.crop!.left : 0).toBeCloseTo(0.25, 2)
    expect(headerImage?.kind === 'image' ? headerImage.crop!.right : 0).toBeCloseTo(0.25, 2)
    const footerImage = section.footers.default!.paragraphs[0].items.find(
      (item) => item.kind === 'image',
    )
    expect(footerImage).toMatchObject({
      kind: 'image',
      rotation: 180,
      widthTwips: 1441,
      heightTwips: 721,
    })
    expect(footerImage?.kind === 'image' ? footerImage.crop : undefined).toMatchObject({
      left: 0,
      right: 0,
    })
    expect(footerImage?.kind === 'image' ? footerImage.crop!.top : 0).toBeCloseTo(0.25, 2)
    expect(footerImage?.kind === 'image' ? footerImage.crop!.bottom : 0).toBeCloseTo(0.25, 2)
  })

  it('reads inline rotated legacy pictures and their line text', () => {
    const { document, notices } = readDoc(loadFixture('legacy-inline-picture-rotation.doc'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs).toHaveLength(6)
    expect(paragraphs.map((paragraph) => paragraph.items.map((item) => item.kind))).toEqual([
      ['text'],
      ['text', 'image', 'text'],
      ['text', 'image', 'text'],
      ['text', 'image', 'text'],
      ['image'],
      ['text'],
    ])
    const images = paragraphs.flatMap((paragraph) =>
      paragraph.items.filter((item) => item.kind === 'image'),
    )
    expect(images).toHaveLength(4)
    expect(images.map((item) => item.rotation)).toEqual([90, 180, 45, 270])
    expect(images.map((item) => [item.widthTwips, item.heightTwips])).toEqual([
      [2161, 1081],
      [2161, 1081],
      [2161, 1081],
      [2161, 1081],
    ])
    expect(document.assets).toHaveLength(4)
  })

  it('reads inline cropped rotated legacy pictures and their line text', () => {
    const { document, notices } = readDoc(loadFixture('legacy-inline-picture-crop-rotation.doc'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs).toHaveLength(6)
    const images = paragraphs.flatMap((paragraph) =>
      paragraph.items.filter((item) => item.kind === 'image'),
    )
    expect(images).toHaveLength(4)
    expect(images.map((item) => item.rotation)).toEqual([90, 45, 180, 270])
    expect(images[0].crop).toMatchObject({ top: 0, bottom: 0 })
    expect(images[0].crop!.left).toBeCloseTo(0.25, 2)
    expect(images[0].crop!.right).toBeCloseTo(0.25, 2)
    expect(images[1].crop!.left).toBeCloseTo(0.25, 2)
    expect(images[1].crop!.right).toBeCloseTo(0.25, 2)
    expect(images[1].crop!.top).toBeCloseTo(0.25, 2)
    expect(images[1].crop!.bottom).toBeCloseTo(0.25, 2)
    expect(images[2].crop).toMatchObject({ left: 0, right: 0 })
    expect(images[2].crop!.top).toBeCloseTo(0.25, 2)
    expect(images[2].crop!.bottom).toBeCloseTo(0.25, 2)
    expect(images[3].crop).toMatchObject({ left: 0, right: 0, bottom: 0 })
    expect(images[3].crop!.top).toBeCloseTo(0.25, 2)
    expect(paragraphs.map(paragraphText)).toEqual([
      'Before inline cropped rotated pictures.',
      'Before 90:  after 90.',
      'Before 45:  after 45.',
      'Before 180:  after 180.',
      '',
      'After inline cropped rotated pictures.',
    ])
    expect(document.assets).toHaveLength(4)
  })

  it('reads legacy anchored picture crops', () => {
    const { document, notices } = readDoc(loadFixture('legacy-anchored-picture-cropping.doc'))
    expect(notices).toEqual([])
    const anchored = document.sections
      .flatMap((section) => section.blocks)
      .flatMap((block) => (block.kind === 'paragraph' ? block.paragraph.items : []))
      .filter((item) => item.kind === 'anchoredImage')
    expect(anchored).toHaveLength(3)
    expect(anchored[0]).toMatchObject({
      widthTwips: 2160,
      heightTwips: 1080,
      behindDoc: true,
      wrap: 'none',
      crop: { left: 0.25, right: 0.25, top: 0, bottom: 0 },
    })
    expect(anchored[1]).toMatchObject({
      widthTwips: 2160,
      heightTwips: 1080,
      behindDoc: false,
      wrap: 'none',
      crop: { left: 0, right: 0, top: 0.25, bottom: 0.25 },
    })
    expect(anchored[2]).toMatchObject({
      widthTwips: 2160,
      heightTwips: 1080,
      behindDoc: false,
      wrap: 'square',
      crop: { left: 0.25, right: 0.25, top: 0.25, bottom: 0.25 },
    })
    expect(document.assets).toHaveLength(3)
  })

  it('draws legacy body picture and drawing placeholders without a skipped-content notice', () => {
    const bytes = loadFixture('legacy-anchored-picture-cropping.doc').slice()
    const at = findBytes(bytes, hexBytes('020100400000'))
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at + 3] = 0xc0
    const { document, notices } = readDoc(bytes)
    expect(notices).toEqual([])
    const anchored = document.sections
      .flatMap((section) => section.blocks)
      .flatMap((block) => (block.kind === 'paragraph' ? block.paragraph.items : []))
      .filter((item) => item.kind === 'anchoredImage')
    expect(anchored).toHaveLength(2)
    expect(
      paragraphsOf(document).some((paragraph) => paragraphText(paragraph).includes('[Picture]')),
    ).toBe(true)
  })

  it('reads legacy anchored picture rotations', () => {
    const { document, notices } = readDoc(loadFixture('legacy-anchored-picture-rotation.doc'))
    expect(notices).toEqual([])
    const anchored = document.sections
      .flatMap((section) => section.blocks)
      .flatMap((block) => (block.kind === 'paragraph' ? block.paragraph.items : []))
      .filter((item) => item.kind === 'anchoredImage')
    expect(anchored).toHaveLength(3)
    expect(anchored.map((item) => item.rotation)).toEqual([90, 180, 45])
    expect(anchored.map((item) => item.wrap)).toEqual(['none', 'none', 'none'])
    expect(anchored.map((item) => item.behindDoc)).toEqual([true, false, false])
    expect(anchored.map((item) => [item.widthTwips, item.heightTwips])).toEqual([
      [2161, 1081],
      [2161, 1081],
      [2161, 1081],
    ])
  })

  it('reads legacy wrapped rotated anchored pictures with default wrap distances', () => {
    const { document, notices } = readDoc(
      loadFixture('legacy-anchored-picture-wrapped-rotation.doc'),
    )
    expect(notices).toEqual([])
    const anchored = document.sections
      .flatMap((section) => section.blocks)
      .flatMap((block) => (block.kind === 'paragraph' ? block.paragraph.items : []))
      .filter((item) => item.kind === 'anchoredImage')
    expect(anchored).toHaveLength(3)
    expect(anchored.map((item) => item.rotation)).toEqual([90, 45, 90])
    expect(anchored.map((item) => item.wrap)).toEqual(['square', 'square', 'topAndBottom'])
    expect(anchored.map((item) => [item.widthTwips, item.heightTwips])).toEqual([
      [2161, 1081],
      [2161, 1081],
      [2161, 1081],
    ])
    expect(anchored.map((item) => item.position.horizontal)).toEqual([
      { relativeFrom: 'margin', align: 'left' },
      { relativeFrom: 'margin', align: 'right' },
      { relativeFrom: 'margin', align: 'left' },
    ])
    expect(
      anchored.map((item) => [
        item.distanceTopTwips,
        item.distanceBottomTwips,
        item.distanceLeftTwips,
        item.distanceRightTwips,
      ]),
    ).toEqual([
      [0, 0, 181, 181],
      [0, 0, 181, 181],
      [0, 0, 181, 181],
    ])
  })

  it('reads legacy cropped rotated anchored pictures', () => {
    const { document, notices } = readDoc(loadFixture('legacy-anchored-picture-crop-rotation.doc'))
    expect(notices).toEqual([])
    const anchored = document.sections
      .flatMap((section) => section.blocks)
      .flatMap((block) => (block.kind === 'paragraph' ? block.paragraph.items : []))
      .filter((item) => item.kind === 'anchoredImage')
    expect(anchored).toHaveLength(4)
    expect(anchored.map((item) => item.rotation)).toEqual([90, 45, 90, 90])
    expect(anchored.map((item) => item.wrap)).toEqual(['none', 'none', 'square', 'topAndBottom'])
    expect(anchored.map((item) => item.behindDoc)).toEqual([true, false, false, false])
    expect(anchored[0].crop).toMatchObject({ top: 0, bottom: 0 })
    expect(anchored[0].crop!.left).toBeCloseTo(0.25, 2)
    expect(anchored[0].crop!.right).toBeCloseTo(0.25, 2)
    expect(anchored[1].crop!.left).toBeCloseTo(0.25, 2)
    expect(anchored[1].crop!.right).toBeCloseTo(0.25, 2)
    expect(anchored[1].crop!.top).toBeCloseTo(0.25, 2)
    expect(anchored[1].crop!.bottom).toBeCloseTo(0.25, 2)
    expect(anchored[2].crop).toMatchObject({ right: 0, top: 0, bottom: 0 })
    expect(anchored[2].crop!.left).toBeCloseTo(0.25, 2)
    expect(anchored[3].crop!.left).toBeCloseTo(0.25, 2)
    expect(anchored[3].crop!.right).toBeCloseTo(0.25, 2)
    expect(anchored[3].crop!.top).toBeCloseTo(0.25, 2)
    expect(anchored[3].crop!.bottom).toBeCloseTo(0.25, 2)
    expect(document.assets).toHaveLength(4)
  })

  it('draws a placeholder for a malformed rotated legacy anchored picture crop', () => {
    const bytes = loadFixture('legacy-anchored-picture-crop-rotation.doc').slice()
    const at = findBytes(bytes, hexBytes('020119400000'))
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at + 2] = 0x00
    bytes[at + 3] = 0xc0
    const { document, notices } = readDoc(bytes)
    expect(notices).toEqual([])
    const anchored = document.sections
      .flatMap((section) => section.blocks)
      .flatMap((block) => (block.kind === 'paragraph' ? block.paragraph.items : []))
      .filter((item) => item.kind === 'anchoredImage')
    expect(anchored).toHaveLength(3)
    expect(
      paragraphsOf(document).some((paragraph) => paragraphText(paragraph).includes('[Picture]')),
    ).toBe(true)
  })

  it('reads a legacy page number restart from section properties', () => {
    const { document, notices } = readDoc(loadFixture('legacy-page-number-restarts.doc'))
    expect(notices).toEqual([])
    expect(document.sections).toHaveLength(3)
    expect(document.evenAndOddHeaders).toBe(true)
    expect(document.sections.map((section) => section.pageNumberStart)).toEqual([
      undefined,
      5,
      undefined,
    ])
    const blockTexts = (section: (typeof document.sections)[number]) =>
      section.blocks.map((block) =>
        block.kind === 'paragraph' ? paragraphText(block.paragraph) : block.kind,
      )
    expect(blockTexts(document.sections[0])).toEqual(['Restart section one page.'])
    expect(blockTexts(document.sections[1])).toEqual([
      'Restart section two page one.',
      'Restart section two page two.',
    ])
    expect(blockTexts(document.sections[2])).toEqual(['Restart section three page.'])
    const storyText = (story: { paragraphs: ReturnType<typeof paragraphsOf> } | undefined) =>
      story?.paragraphs.map(headingText).join('|')
    expect(storyText(document.sections[2].headers.default)).toBe('Odd restart header')
    expect(storyText(document.sections[2].headers.even)).toBe('Even restart header')
    expect(storyText(document.sections[0].footers.default)).toBe('Restart footer - Page {page}')
    expect(storyText(document.sections[1].footers.even)).toBe('Even restart footer - Page {page}')
  })

  it('defaults a legacy page number restart without a stored start to 1', () => {
    const bytes = loadFixture('legacy-page-number-restarts.doc').slice()
    const restart = hexBytes('1130011c500500')
    const at = findBytes(bytes, restart)
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at + 5] = 0x00
    bytes[at + 6] = 0x00
    const { document, notices } = readDoc(bytes)
    expect(notices).toEqual([])
    expect(document.sections.map((section) => section.pageNumberStart)).toEqual([
      undefined,
      1,
      undefined,
    ])
  })

  it('reads legacy page number formats from section properties', () => {
    const { document, notices } = readDoc(loadFixture('legacy-page-number-formats.doc'))
    expect(notices).toEqual([])
    expect(document.sections).toHaveLength(5)
    expect(document.sections.map((section) => section.pageNumberFormat)).toEqual([
      'decimal',
      'upperRoman',
      'lowerRoman',
      'upperLetter',
      'lowerLetter',
    ])
    expect(document.sections.map((section) => section.pageNumberStart)).toEqual([
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
    ])
    const blockTexts = (section: (typeof document.sections)[number]) =>
      section.blocks.map((block) =>
        block.kind === 'paragraph' ? paragraphText(block.paragraph) : block.kind,
      )
    expect(blockTexts(document.sections[0])).toEqual(['Decimal page.'])
    expect(blockTexts(document.sections[1])).toEqual(['Upper Roman page.'])
    expect(blockTexts(document.sections[2])).toEqual(['Lower Roman page.'])
    expect(blockTexts(document.sections[3])).toEqual(['Upper Letter page.'])
    expect(blockTexts(document.sections[4])).toEqual(['Lower Letter page.'])
    const storyText = (story: { paragraphs: ReturnType<typeof paragraphsOf> } | undefined) =>
      story?.paragraphs.map(headingText).join('|')
    expect(storyText(document.sections[1].footers.default)).toBe(
      'Formatted footer - Page {page} of {totalPages}',
    )
  })

  it('draws unsupported legacy page number formats as decimal fallback without a notice', () => {
    const bytes = loadFixture('legacy-page-number-formats.doc').slice()
    const at = findBytes(bytes, hexBytes('0e3001'))
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at + 2] = 0x08
    const { document, notices } = readDoc(bytes)
    expect(notices).toEqual([])
    expect(document.sections).toHaveLength(5)
    expect(document.sections[1].pageNumberFormat).toBe('decimal')
    expect(document.sections[2].pageNumberFormat).toBe('lowerRoman')
  })

  it('reads extended legacy page number formats', () => {
    const bytes = loadFixture('legacy-page-number-formats.doc').slice()
    const occurrences: number[] = []
    for (let index = 0; index + 2 < bytes.length; index += 1) {
      if (bytes[index] === 0x0e && bytes[index + 1] === 0x30) occurrences.push(index)
    }
    expect(occurrences).toHaveLength(5)
    const formats = [5, 6, 7, 18, 22]
    occurrences.forEach((at, index) => {
      bytes[at + 2] = formats[index]
    })
    const { document, notices } = readDoc(bytes)
    expect(notices).toEqual([])
    expect(document.sections.map((section) => section.pageNumberFormat)).toEqual([
      'ordinal',
      'cardinalText',
      'ordinalText',
      'decimalEnclosedCircle',
      'decimalZero',
    ])
  })

  it('inherits previous legacy section headers and footers when a section stores none', () => {
    const bytes = loadFixture('legacy-sections.doc').slice()
    const cps = [
      0, 0, 0, 0, 0, 0, 0, 2, 29, 31, 87, 114, 170, 172, 207, 209, 273, 306, 368, 370, 405, 407,
      471, 473, 475, 477,
    ]
    const at = findBytes(bytes, encodeU32s(cps))
    expect(at).toBeGreaterThanOrEqual(0)
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
    for (let index = 19; index <= 24; index += 1) view.setUint32(at + index * 4, cps[18], true)
    const { document, notices } = readDoc(bytes)
    expect(notices).toEqual([])
    const second = document.sections[1]
    const third = document.sections[2]
    const storyText = (story: { paragraphs: ReturnType<typeof paragraphsOf> } | undefined) =>
      story?.paragraphs.map(headingText).join('|')
    expect(storyText(second.headers.default)).toBe('Legacy section two default header')
    expect(storyText(third.headers.default)).toBe(storyText(second.headers.default))
    expect(storyText(third.headers.first)).toBe(storyText(second.headers.first))
    expect(storyText(third.footers.default)).toBe(storyText(second.footers.default))
    expect(storyText(third.headers.first)).toBe('Legacy section two first header')
  })

  it('draws legacy unknown section break codes as next page sections without a notice', () => {
    const bytes = loadFixture('legacy-sections.doc').slice()
    const sepx = hexBytes(
      '3c300040500000425002001fb0822e20b0c64121b0080722b0a00517b084032390a00518b020032490a0053250000031906400307000000000335000002832000e3000',
    )
    const at = findBytes(bytes, sepx)
    expect(at).toBeGreaterThanOrEqual(0)
    const end = at + sepx.length
    bytes[end - 3] = 0x09
    bytes[end - 2] = 0x30
    bytes[end - 1] = 0x05
    const { document, notices } = readDoc(bytes)
    expect(notices).toEqual([])
    expect(document.sections).toHaveLength(3)
    expect(document.sections[0].breakAfter).toBe('nextPage')
    expect(document.sections[2].blocks).toHaveLength(1)
    expect(document.sections[2].headers.default).toBeDefined()
  })

  it('reads legacy next-column section breaks as next-page sections without notices', () => {
    const sepx = hexBytes(
      '3c300040500000425002001fb0822e20b0c64121b0080722b0a00517b037022390a00518b052032490a0053250000031906400307000000000335000002832000e3000',
    )
    const bytes = loadFixture('legacy-sections.doc').slice()
    const at = findBytes(bytes, sepx)
    expect(at).toBeGreaterThanOrEqual(0)
    const end = at + sepx.length
    bytes[end - 3] = 0x09
    bytes[end - 2] = 0x30
    bytes[end - 1] = 0x02
    const { document, notices } = readDoc(bytes)
    expect(notices).toEqual([])
    expect(document.sections).toHaveLength(3)
    expect(document.sections[0].breakAfter).toBe('nextPage')
  })

  it('reads legacy multi-column sections without a columns notice', () => {
    const bytes = loadFixture('legacy-sections.doc').slice()
    const at = findBytes(bytes, hexBytes('32500000'))
    expect(at).toBeGreaterThanOrEqual(0)
    bytes.set(hexBytes('0b500100'), at)
    const { document, notices } = readDoc(bytes)
    expect(notices).toEqual([])
    expect(document.sections).toHaveLength(3)
  })

  it('reads legacy continuous, even-page and odd-page section breaks without notices', () => {
    const sepx = hexBytes(
      '3c300040500000425002001fb0822e20b0c64121b0080722b0a00517b037022390a00518b052032490a0053250000031906400307000000000335000002832000e3000',
    )
    for (const [code, expected] of [
      [0x00, 'continuous'],
      [0x03, 'evenPage'],
      [0x04, 'oddPage'],
    ] as const) {
      const bytes = loadFixture('legacy-sections.doc').slice()
      const at = findBytes(bytes, sepx)
      expect(at).toBeGreaterThanOrEqual(0)
      const end = at + sepx.length
      bytes[end - 3] = 0x09
      bytes[end - 2] = 0x30
      bytes[end - 1] = code
      const { document, notices } = readDoc(bytes)
      expect(notices).toEqual([])
      expect(document.sections[0].breakAfter).toBe(expected)
    }
  })

  it('reads legacy picture flips in body, table cells and stories', () => {
    const { document, notices } = readDoc(loadFixture('legacy-picture-flips.doc'))
    expect(notices).toEqual([])
    const section = document.sections[0]
    const bodyImages = section.blocks.flatMap((block) =>
      block.kind === 'paragraph'
        ? block.paragraph.items.filter((item) => item.kind === 'image')
        : [],
    )
    expect(bodyImages).toHaveLength(4)
    expect(bodyImages[0]).toMatchObject({ kind: 'image', flipH: true, widthTwips: 2160 })
    expect(bodyImages[0].kind === 'image' ? bodyImages[0].flipV : undefined).toBeUndefined()
    expect(bodyImages[1]).toMatchObject({ kind: 'image', rotation: 180, widthTwips: 1441 })
    const anchored = section.blocks
      .flatMap((block) =>
        block.kind === 'paragraph'
          ? block.paragraph.items.filter((item) => item.kind === 'anchoredImage')
          : [],
      )
      .at(0)
    expect(anchored).toMatchObject({ kind: 'anchoredImage', flipH: true, widthTwips: 2880 })
    const table = section.blocks.find((block) => block.kind === 'table')
    expect(table?.kind).toBe('table')
    if (table?.kind !== 'table') return
    const cellImages = table.table.rows[0].cells.map((cell) =>
      cell.paragraphs[0].items.find((item) => item.kind === 'image')!,
    )
    expect(cellImages[0]).toMatchObject({ kind: 'image', flipH: true })
    expect(cellImages[1]).toMatchObject({ kind: 'image', rotation: 180 })
    expect(cellImages[2]).toMatchObject({ kind: 'image', rotation: 180 })
    expect(cellImages[3].kind === 'image' ? cellImages[3].flipH : undefined).toBeUndefined()
    const headerImage = section.headers.default!.paragraphs[0].items.find(
      (item) => item.kind === 'image',
    )
    expect(headerImage).toMatchObject({ kind: 'image', rotation: 180 })
    const footerImage = section.footers.default!.paragraphs[0].items.find(
      (item) => item.kind === 'image',
    )
    expect(footerImage).toMatchObject({ kind: 'image', flipH: true })
  })

  it('reads legacy inline PNG and JPEG pictures with stored extents', () => {
    const { document, notices } = readDoc(loadFixture('legacy-pictures.doc'))
    expect(notices).toEqual([])
    expect(
      document.assets.map((asset) => ({
        id: asset.id,
        mediaType: asset.mediaType,
        length: asset.bytes.length,
        head: Array.from(asset.bytes.slice(0, 4)),
      })),
    ).toEqual([
      { id: 'image-1', mediaType: 'image/png', length: 109, head: [0x89, 0x50, 0x4e, 0x47] },
      { id: 'image-2', mediaType: 'image/png', length: 76, head: [0x89, 0x50, 0x4e, 0x47] },
      { id: 'image-3', mediaType: 'image/jpeg', length: 290, head: [0xff, 0xd8, 0xff, 0xe0] },
    ])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs).toHaveLength(5)
    expect(paragraphs[0].items).toEqual([
      expect.objectContaining({ kind: 'text', text: 'Legacy figures follow.' }),
    ])
    expect(paragraphs[1].items).toEqual([
      expect.objectContaining({
        kind: 'image',
        assetId: 'image-1',
        widthTwips: 2160,
        heightTwips: 1080,
      }),
    ])
    expect(paragraphs[2].items.map((item) => item.kind)).toEqual(['text', 'image', 'text'])
    expect(paragraphs[2].items[0]).toMatchObject({ kind: 'text', text: 'Left ' })
    expect(paragraphs[2].items[1]).toMatchObject({
      kind: 'image',
      assetId: 'image-2',
      widthTwips: 720,
      heightTwips: 360,
    })
    expect(paragraphs[2].items[2]).toMatchObject({
      kind: 'text',
      text: ' right of the picture.',
    })
    expect(paragraphs[3].items.map((item) => item.kind)).toEqual(['text', 'image', 'text'])
    expect(paragraphs[3].items[1]).toMatchObject({
      kind: 'image',
      assetId: 'image-3',
      widthTwips: 1440,
      heightTwips: 720,
    })
    expect(paragraphs[4].items).toEqual([
      expect.objectContaining({ kind: 'text', text: 'After the pictures.' }),
    ])
  })

  it('draws legacy inline GIF, BMP and WebP pictures', () => {
    const base = loadFixture('legacy-pictures.doc')
    let bytes = patchImage(base.slice(), TEST_PNG_SIGNATURE, 0, GIF_IMAGE)
    bytes = patchImage(bytes, TEST_PNG_SIGNATURE, 0, BMP_IMAGE)
    bytes = patchImage(bytes, TEST_JPEG_SIGNATURE, 0, WEBP_IMAGE)
    const { document, notices } = readDoc(bytes)
    expect(notices).toEqual([])
    expect(
      document.assets.map((asset) => ({
        id: asset.id,
        mediaType: asset.mediaType,
        length: asset.bytes.length,
        head: Array.from(asset.bytes.slice(0, 4)),
      })),
    ).toEqual([
      { id: 'image-1', mediaType: 'image/gif', length: 42, head: [0x47, 0x49, 0x46, 0x38] },
      { id: 'image-2', mediaType: 'image/bmp', length: 58, head: [0x42, 0x4d, 0x3a, 0x00] },
      { id: 'image-3', mediaType: 'image/webp', length: 42, head: [0x52, 0x49, 0x46, 0x46] },
    ])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs[1].items[0]).toMatchObject({
      kind: 'image',
      assetId: 'image-1',
      widthTwips: 2160,
      heightTwips: 1080,
    })
    expect(paragraphs[2].items[1]).toMatchObject({
      kind: 'image',
      assetId: 'image-2',
      widthTwips: 720,
      heightTwips: 360,
    })
    expect(paragraphs[3].items[1]).toMatchObject({
      kind: 'image',
      assetId: 'image-3',
      widthTwips: 1440,
      heightTwips: 720,
    })
  })

  it('draws legacy anchored PNG, JPEG, GIF, BMP and WebP pictures at their stored positions', () => {
    const { document, notices } = readDoc(loadFixture('legacy-anchored-pictures.doc'))
    expect(notices).toEqual([])
    expect(
      document.assets.map((asset) => ({
        id: asset.id,
        mediaType: asset.mediaType,
        length: asset.bytes.length,
        head: Array.from(asset.bytes.slice(0, 4)),
      })),
    ).toEqual([
      { id: 'image-1', mediaType: 'image/png', length: 152, head: [0x89, 0x50, 0x4e, 0x47] },
      { id: 'image-2', mediaType: 'image/jpeg', length: 290, head: [0xff, 0xd8, 0xff, 0xe0] },
    ])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs).toHaveLength(3)
    expect(paragraphs[0].items).toEqual([
      expect.objectContaining({
        kind: 'anchoredImage',
        assetId: 'image-1',
        widthTwips: 3600,
        heightTwips: 1800,
        behindDoc: true,
        wrap: 'none',
        distanceTopTwips: 0,
        distanceBottomTwips: 0,
        distanceLeftTwips: 0,
        distanceRightTwips: 0,
        position: {
          horizontal: { relativeFrom: 'page', offsetTwips: 1440 },
          vertical: { relativeFrom: 'page', offsetTwips: 1440 },
        },
      }),
      expect.objectContaining({
        kind: 'text',
        text: 'Legacy anchored logo sits behind this text.',
      }),
    ])
    expect(paragraphs[1].items[0]).toMatchObject({
      kind: 'anchoredImage',
      assetId: 'image-2',
      widthTwips: 2880,
      heightTwips: 960,
      behindDoc: false,
      wrap: 'none',
      position: {
        horizontal: { relativeFrom: 'margin', align: 'right' },
        vertical: { relativeFrom: 'page', offsetTwips: 2000 },
      },
    })
    expect(paragraphs[1].items[1]).toMatchObject({
      kind: 'text',
      text: 'A legacy badge overlaps this paragraph text on the right side of the page.',
    })
    expect(paragraphs[2].items).toEqual([
      expect.objectContaining({ kind: 'text', text: 'After the anchored pictures.' }),
    ])
  })

  it('draws legacy anchored GIF, BMP and WebP pictures', () => {
    const base = loadFixture('legacy-anchored-pictures.doc')
    let gifBmpBytes = patchImage(base.slice(), TEST_PNG_SIGNATURE, 0, GIF_IMAGE)
    gifBmpBytes = patchImage(gifBmpBytes, TEST_JPEG_SIGNATURE, 0, BMP_IMAGE)
    const gifBmp = readDoc(gifBmpBytes)
    expect(gifBmp.notices).toEqual([])
    expect(
      gifBmp.document.assets.map((asset) => ({
        mediaType: asset.mediaType,
        length: asset.bytes.length,
      })),
    ).toEqual([
      { mediaType: 'image/gif', length: 42 },
      { mediaType: 'image/bmp', length: 58 },
    ])
    const gifBmpParagraphs = paragraphsOf(gifBmp.document)
    expect(gifBmpParagraphs[0].items[0]).toMatchObject({
      kind: 'anchoredImage',
      assetId: 'image-1',
      widthTwips: 3600,
      heightTwips: 1800,
    })
    expect(gifBmpParagraphs[1].items[0]).toMatchObject({
      kind: 'anchoredImage',
      assetId: 'image-2',
      widthTwips: 2880,
      heightTwips: 960,
    })

    let webpGifBytes = patchImage(base.slice(), TEST_PNG_SIGNATURE, 0, WEBP_IMAGE)
    webpGifBytes = patchImage(webpGifBytes, TEST_JPEG_SIGNATURE, 0, GIF_IMAGE)
    const webpGif = readDoc(webpGifBytes)
    expect(webpGif.notices).toEqual([])
    expect(webpGif.document.assets.map((asset) => asset.mediaType)).toEqual([
      'image/webp',
      'image/gif',
    ])
    expect(paragraphsOf(webpGif.document)[0].items[0]).toMatchObject({
      kind: 'anchoredImage',
      assetId: 'image-1',
    })
  })

  it('draws placeholders for undrawable legacy body drawings', () => {
    const bytes = loadFixture('legacy-anchored-pictures.doc').slice()
    const anchor = new Uint8Array([
      0x02, 0x04, 0x00, 0x00, 0xa0, 0x05, 0x00, 0x00, 0xa0, 0x05, 0x00, 0x00, 0xaf, 0x13, 0x00,
      0x00, 0xa7, 0x0c, 0x00, 0x00, 0x74, 0x00, 0x00, 0x00, 0x00, 0x00,
    ])
    const at = findBytes(bytes, anchor)
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at + 20] = 0xb4
    const { document, notices } = readDoc(bytes)
    expect(notices).toEqual([])
    expect(document.assets.map((asset) => asset.mediaType)).toEqual(['image/jpeg'])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs).toHaveLength(3)
    expect(paragraphs[0].items.map((item) => item.kind)).toEqual(['text'])
    expect(paragraphs[0].items[0]).toMatchObject({
      kind: 'text',
      text: '[Picture]Legacy anchored logo sits behind this text.',
    })
    expect(paragraphs[1].items[0]).toMatchObject({
      kind: 'anchoredImage',
      assetId: 'image-1',
      behindDoc: false,
    })
    expect(paragraphs[2].items[0]).toMatchObject({
      kind: 'text',
      text: 'After the anchored pictures.',
    })

    const malformed = loadFixture('legacy-anchored-pictures.doc').slice()
    const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
    const pngAt = findBytes(malformed, png)
    expect(pngAt).toBeGreaterThanOrEqual(0)
    malformed[pngAt] = 0
    const broken = readDoc(malformed)
    expect(broken.notices).toEqual([])
    expect(broken.document.assets.map((asset) => asset.mediaType)).toEqual(['image/jpeg'])
    expect(paragraphsOf(broken.document)).toHaveLength(3)
  })

  it('reads legacy top-and-bottom wrapped pictures with stored clearances', () => {
    const { document, notices } = readDoc(loadFixture('legacy-top-bottom-wrap.doc'))
    expect(notices).toEqual([])
    expect(
      document.assets.map((asset) => ({
        id: asset.id,
        mediaType: asset.mediaType,
        length: asset.bytes.length,
        head: Array.from(asset.bytes.slice(0, 4)),
      })),
    ).toEqual([
      { id: 'image-1', mediaType: 'image/png', length: 125, head: [0x89, 0x50, 0x4e, 0x47] },
    ])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs).toHaveLength(3)
    expect(paragraphs[0].items[0]).toMatchObject({
      kind: 'anchoredImage',
      assetId: 'image-1',
      widthTwips: 3600,
      heightTwips: 1080,
      behindDoc: false,
      wrap: 'topAndBottom',
      distanceTopTwips: 120,
      distanceBottomTwips: 120,
      distanceLeftTwips: 0,
      distanceRightTwips: 0,
      position: {
        horizontal: { relativeFrom: 'margin', align: 'center' },
        vertical: { relativeFrom: 'page', offsetTwips: 3000 },
      },
    })
    expect(paragraphText(paragraphs[0])).toContain('Word1 sample text fills the line')
    expect(paragraphs[1].items[0]).toMatchObject({
      kind: 'text',
      text: 'Following paragraph below the wrapped image.',
    })
    expect(paragraphs[2].items[0]).toMatchObject({
      kind: 'text',
      text: 'Second page starts normally.',
    })
  })

  it('draws placeholders for unsupported legacy top-bottom wrapped pictures', () => {
    const square = loadFixture('legacy-top-bottom-wrap.doc').slice()
    const anchor = new Uint8Array([
      0x02, 0x04, 0x00, 0x00, 0x99, 0x0a, 0x00, 0x00, 0xb8, 0x0b, 0x00, 0x00, 0xa8, 0x18, 0x00,
      0x00, 0xef, 0x0f, 0x00, 0x00, 0x34, 0x00, 0x00, 0x00, 0x00, 0x00,
    ])
    const at = findBytes(square, anchor)
    expect(at).toBeGreaterThanOrEqual(0)
    square[at + 20] = 0xb4
    const wrapped = readDoc(square)
    expect(wrapped.notices).toEqual([])
    expect(wrapped.document.assets).toHaveLength(0)
    const wrappedParagraphs = paragraphsOf(wrapped.document)
    expect(wrappedParagraphs).toHaveLength(3)
    expect(wrappedParagraphs[0].items.map((item) => item.kind)).toEqual(['text'])
    expect(paragraphText(wrappedParagraphs[0])).toContain('Word1 sample text fills')
    expect(wrappedParagraphs[2].items[0]).toMatchObject({
      kind: 'text',
      text: 'Second page starts normally.',
    })

    const malformed = loadFixture('legacy-top-bottom-wrap.doc').slice()
    const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
    const pngAt = findBytes(malformed, png)
    expect(pngAt).toBeGreaterThanOrEqual(0)
    malformed[pngAt] = 0
    const broken = readDoc(malformed)
    expect(broken.notices).toEqual([])
    expect(broken.document.assets).toHaveLength(0)
    expect(paragraphText(paragraphsOf(broken.document)[0])).toContain('[Picture]')
    expect(paragraphsOf(broken.document)[0].items.map((item) => item.kind)).toEqual(['text'])
  })

  it('reads legacy square-wrapped pictures with stored clearances', () => {
    const { document, notices } = readDoc(loadFixture('legacy-square-wrap.doc'))
    expect(notices).toEqual([])
    expect(
      document.assets.map((asset) => ({
        id: asset.id,
        mediaType: asset.mediaType,
        length: asset.bytes.length,
        head: Array.from(asset.bytes.slice(0, 4)),
      })),
    ).toEqual([
      { id: 'image-1', mediaType: 'image/png', length: 125, head: [0x89, 0x50, 0x4e, 0x47] },
      { id: 'image-2', mediaType: 'image/png', length: 124, head: [0x89, 0x50, 0x4e, 0x47] },
    ])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs).toHaveLength(4)
    expect(paragraphs[0].items[0]).toMatchObject({
      kind: 'anchoredImage',
      assetId: 'image-1',
      widthTwips: 3600,
      heightTwips: 1080,
      behindDoc: false,
      wrap: 'square',
      distanceTopTwips: 120,
      distanceBottomTwips: 120,
      distanceLeftTwips: 249,
      distanceRightTwips: 0,
      position: {
        horizontal: { relativeFrom: 'margin', align: 'right' },
        vertical: { relativeFrom: 'page', offsetTwips: 3000 },
      },
    })
    expect(paragraphs[1].items[0]).toMatchObject({
      kind: 'text',
      text: expect.stringContaining('Follow1'),
    })
    expect(paragraphs[2].items[0]).toMatchObject({
      kind: 'anchoredImage',
      assetId: 'image-2',
      widthTwips: 3600,
      heightTwips: 1080,
      behindDoc: false,
      wrap: 'square',
      distanceTopTwips: 120,
      distanceBottomTwips: 120,
      distanceLeftTwips: 0,
      distanceRightTwips: 249,
      position: {
        horizontal: { relativeFrom: 'margin', align: 'left' },
        vertical: { relativeFrom: 'page', offsetTwips: 3000 },
      },
    })
    expect(paragraphText(paragraphs[3])).toContain('Third page keeps normal width')
  })

  it('draws legacy floating pictures with wrap code zero as square-wrapped anchored pictures', () => {
    const bytes = loadFixture('legacy-square-wrap.doc').slice()
    for (const record of [
      '0304000032150000b80b000041230000ef0f0000540000000000',
      '0204000000000000b80b00000f0e0000ef0f0000540000000000',
    ]) {
      const at = findBytes(bytes, hexBytes(record))
      expect(at).toBeGreaterThanOrEqual(0)
      bytes[at + 20] = 0x14
    }
    const { document, notices } = readDoc(bytes)
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs[0].items[0]).toMatchObject({
      kind: 'anchoredImage',
      wrap: 'square',
      widthTwips: 3600,
      heightTwips: 1080,
      distanceTopTwips: 120,
      distanceBottomTwips: 120,
      distanceLeftTwips: 249,
      distanceRightTwips: 0,
    })
    expect(paragraphs[2].items[0]).toMatchObject({
      kind: 'anchoredImage',
      wrap: 'square',
      distanceLeftTwips: 0,
      distanceRightTwips: 249,
    })
  })

  it('reads legacy mid-column square-wrapped pictures with stored clearances', () => {
    const { document, notices } = readDoc(loadFixture('legacy-mid-column-wrap.doc'))
    expect(notices).toEqual([])
    expect(
      document.assets.map((asset) => ({
        id: asset.id,
        mediaType: asset.mediaType,
        length: asset.bytes.length,
        head: Array.from(asset.bytes.slice(0, 4)),
      })),
    ).toEqual([
      { id: 'image-1', mediaType: 'image/png', length: 125, head: [0x89, 0x50, 0x4e, 0x47] },
    ])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs).toHaveLength(5)
    for (const index of [0, 2, 3, 4]) {
      expect(paragraphs[index].items[0]).toMatchObject({
        kind: 'anchoredImage',
        assetId: 'image-1',
        widthTwips: 3600,
        heightTwips: 1080,
        behindDoc: false,
        wrap: 'square',
        distanceTopTwips: 120,
        distanceBottomTwips: 120,
        distanceLeftTwips: 249,
        distanceRightTwips: 360,
        position: {
          horizontal: { relativeFrom: 'margin', align: 'center' },
          vertical: { relativeFrom: 'page', offsetTwips: 3000 },
        },
      })
    }
    expect(paragraphText(paragraphs[0])).toContain('Mid1')
    expect(paragraphText(paragraphs[1])).toContain('Follow1')
    expect(paragraphText(paragraphs[2])).toContain('Center1')
    expect(paragraphText(paragraphs[3])).toContain('Edge1')
    expect(paragraphText(paragraphs[4])).toContain('Justify1')
  })

  it('draws placeholders for unsupported legacy square wrapped pictures', () => {
    const wrappedBytes = loadFixture('legacy-square-wrap.doc').slice()
    const anchor = new Uint8Array([
      0x03, 0x04, 0x00, 0x00, 0x32, 0x15, 0x00, 0x00, 0xb8, 0x0b, 0x00, 0x00, 0x41, 0x23, 0x00,
      0x00, 0xef, 0x0f, 0x00, 0x00, 0x54, 0x00, 0x00, 0x00, 0x00, 0x00,
    ])
    const at = findBytes(wrappedBytes, anchor)
    expect(at).toBeGreaterThanOrEqual(0)
    wrappedBytes[at + 20] = 0xb4
    const wrapped = readDoc(wrappedBytes)
    expect(wrapped.notices).toEqual([])
    expect(wrapped.document.assets).toHaveLength(1)
    const wrappedParagraphs = paragraphsOf(wrapped.document)
    expect(wrappedParagraphs).toHaveLength(4)
    expect(paragraphText(wrappedParagraphs[0])).toContain('Right1')
    expect(paragraphText(wrappedParagraphs[1])).toContain('Follow1')
    expect(paragraphText(wrappedParagraphs[2])).toContain('Left1')
    expect(paragraphText(wrappedParagraphs[3])).toContain('Third page keeps normal width')

    const malformed = loadFixture('legacy-square-wrap.doc').slice()
    const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
    const pngAt = findBytes(malformed, png)
    expect(pngAt).toBeGreaterThanOrEqual(0)
    malformed[pngAt] = 0
    const broken = readDoc(malformed)
    expect(broken.notices).toEqual([])
    expect(broken.document.assets).toHaveLength(1)
    expect(
      paragraphsOf(broken.document).some((paragraph) =>
        paragraphText(paragraph).includes('[Picture]'),
      ),
    ).toBe(true)
    expect(paragraphsOf(broken.document)).toHaveLength(4)
  })

  it('draws placeholders for unsupported legacy inline pictures', () => {
    const bytes = loadFixture('legacy-pictures.doc').slice()
    const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
    const at = findBytes(bytes, png)
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at] = 0
    const { document, notices } = readDoc(bytes)
    expect(notices).toEqual([])
    expect(document.assets).toHaveLength(2)
    const paragraphs = paragraphsOf(document)
    expect(paragraphs).toHaveLength(5)
    expect(paragraphs[1].items).toEqual([
      expect.objectContaining({ kind: 'text', text: '[Picture]' }),
    ])
    expect(paragraphs[2].items.map((item) => item.kind)).toEqual(['text', 'image', 'text'])
    expect(paragraphs[3].items.map((item) => item.kind)).toEqual(['text', 'image', 'text'])
    expect(paragraphs[4].items[0]).toMatchObject({ kind: 'text', text: 'After the pictures.' })
  })

  it('draws fallback markers for legacy unsupported-form bullet lists', () => {
    const { document, notices } = readDoc(loadFixture('legacy-unsupported.doc'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    const firstItem = paragraphs.find((paragraph) =>
      paragraphText(paragraph).includes('First bullet'),
    )!
    expect(firstItem.items[0]).toMatchObject({ kind: 'text' })
    expect((firstItem.items[0] as { text: string }).text.startsWith('\u2022')).toBe(true)
  })

  it('draws legacy inline WordArt text instead of a picture placeholder', () => {
    const { document, notices } = readDoc(legacyWordArtDocument())
    expect(notices).toEqual([])
    const paragraph = paragraphsOf(document).find((candidate) =>
      candidate.items.some((item) => item.kind === 'text' && item.text === 'WordArt Sample'),
    )
    expect(paragraph).toBeDefined()
    expect(paragraph?.items).toEqual([
      {
        kind: 'text',
        text: 'WordArt Sample',
        style: {
          family: 'Arial',
          sizePt: 35.87,
          bold: true,
          italic: false,
          underline: false,
          strike: false,
          color: '#0000ff',
        },
      },
    ])
    expect(paragraphText(paragraph!)).not.toContain('[Picture]')
  })

  it('draws anchored legacy line and arrow drawings at stored positions', () => {
    const { document, notices } = readDoc(legacyAnchoredLineDocument())
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    const lines = paragraphs.flatMap((paragraph) =>
      paragraph.items.filter(
        (item): item is Extract<typeof item, { kind: 'anchoredLine' }> =>
          item.kind === 'anchoredLine',
      ),
    )
    expect(lines).toHaveLength(2)
    expect(lines[0]).toMatchObject({
      xTwips: 357,
      yTwips: 8,
      widthTwips: 0,
      heightTwips: 4181,
      color: '#000000',
      strokeWidthTwips: 45,
    })
    expect(lines[1]).toMatchObject({
      xTwips: 8000,
      yTwips: 8,
      widthTwips: 3,
      heightTwips: 4361,
      color: '#000000',
      strokeWidthTwips: 45,
      arrowEnd: true,
    })
    expect(paragraphs.map(paragraphText).join('\n')).not.toContain('[Picture]')
  })

  it('sizes legacy empty paragraphs from their paragraph mark formatting', () => {
    const { document, notices } = readDoc(loadFixture('legacy-flow-formatting.doc'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs.map(paragraphText)).toEqual([
      'Before mark.',
      '',
      'After mark.',
      '\t\t\tAfter three tabs.',
      'Times line one.Times line two.',
      'Arial line one.Arial line two.',
      'Final paragraph.',
    ])
    expect(paragraphs[1].style).toMatchObject({ family: 'Calibri', sizePt: 15, bold: true })
    expect(paragraphs[2].style).toMatchObject({ family: 'Calibri', sizePt: 11, bold: false })
  })

  it('sizes legacy whitespace-only paragraphs from their paragraph mark formatting', () => {
    const { document, notices } = readDoc(loadFixture('legacy-whitespace-paragraph-textbox.doc'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs.map(paragraphText)).toEqual([
      'Before whitespace paragraph.',
      '   ',
      'After whitespace paragraph.',
      'Before empty textbox.',
      'After empty textbox.',
    ])
    expect(paragraphs[1].style).toMatchObject({ family: 'Arial Narrow', sizePt: 2 })
    expect(paragraphs[2].style).toMatchObject({ family: 'Calibri', sizePt: 11 })
  })

  it('draws legacy empty textbox stories without a skipped-content notice', () => {
    const { notices } = readDoc(loadFixture('legacy-whitespace-paragraph-textbox.doc'))
    expect(notices).toEqual([])
  })

  it('keeps skipped-content notice for legacy textbox stories with content', () => {
    const { notices } = readDoc(loadFixture('legacy-textbox-content.doc'))
    expect(notices).toEqual([{ kind: 'drawing', count: 1 }])
  })

  it('draws legacy table rows with different column boundaries at their stored positions', () => {
    const { document, notices } = readDoc(loadFixture('legacy-table-mixed-rows.doc'))
    expect(notices).toEqual([])
    const blocks = document.sections[0].blocks
    expect(blocks.map((block) => block.kind)).toEqual([
      'paragraph',
      'table',
      'paragraph',
      'table',
      'paragraph',
    ])
    const tables = blocks.flatMap((block) => (block.kind === 'table' ? [block.table] : []))
    expect(tables).toHaveLength(2)
    const [mixed, merged] = tables
    expect(mixed).toMatchObject({
      gridTwips: [5013, 4527],
      indentTwips: 720,
    })
    expect(mixed.rows).toHaveLength(3)
    expect(mixed.rows[0].gridTwips).toBeUndefined()
    expect(mixed.rows[1].gridTwips).toEqual([1844, 1176, 3736, 1110, 1674])
    expect(mixed.rows[1].cells.map((cell) => [cell.colStart, cell.widthTwips])).toEqual([
      [0, 1844],
      [1, 1176],
      [2, 3736],
      [3, 1110],
      [4, 1674],
    ])
    expect(mixed.rows[2].gridTwips).toEqual([4958, 4582])
    expect(mixed.rows[2].cells.map((cell) => cell.widthTwips)).toEqual([4958, 4582])

    expect(merged.rows).toHaveLength(4)
    expect(merged.rows[0].cells[1]).toMatchObject({ vMerge: 'restart', widthTwips: 3303 })
    expect(merged.rows[1].cells[4]).toMatchObject({ vMerge: 'continue', widthTwips: 3303 })
    expect(merged.rows[2].cells[4]).toMatchObject({ vMerge: 'continue', widthTwips: 3303 })
    expect(merged.rows[3].cells[4].vMerge).toBe('none')
    expect(merged.rows[1].gridTwips).toEqual([1256, 1624, 1623, 1734, 3303])
  })

  it('spans and merges legacy table cells as stored', () => {
    const { document, notices } = readDoc(loadFixture('legacy-table-properties.doc'))
    expect(notices).toEqual([])
    const blocks = document.sections[0].blocks
    expect(blocks.map((block) => block.kind)).toEqual(['paragraph', 'table', 'paragraph'])
    const before = blocks[0].kind === 'paragraph' ? paragraphText(blocks[0].paragraph) : ''
    const after = blocks[2].kind === 'paragraph' ? paragraphText(blocks[2].paragraph) : ''
    expect(before).toBe('Legacy formatted table follows.')
    expect(after).toBe('After the formatted table.')
    const table = blocks[1].kind === 'table' ? blocks[1].table : undefined
    expect(table).toMatchObject({
      gridTwips: [2200, 1099, 1801, 1900],
      margins: { top: 60, right: 110, bottom: 60, left: 110 },
    })
    expect(table?.rows).toHaveLength(25)
    if (!table) throw new Error('missing table')
    const header = table.rows[0]
    expect(header.isHeader).toBe(true)
    expect(header.cells).toHaveLength(4)
    for (const cell of header.cells) {
      expect(cell.margins).toEqual({ top: 60, right: 110, bottom: 60, left: 110 })
      expect(cell.shading).toBe('#d9e2f3')
      expect(cell.verticalAlign).toBe('center')
    }
    expect(header.cells[0].borders).toEqual({
      top: { style: 'single', widthEighths: 6, color: '#404040' },
      left: { style: 'single', widthEighths: 6, color: '#404040' },
      bottom: { style: 'single', widthEighths: 6, color: '#808080' },
      right: { style: 'single', widthEighths: 6, color: '#808080' },
    })
    expect(header.cells[3].borders).toMatchObject({
      top: { color: '#404040' },
      left: { color: '#808080' },
      bottom: { color: '#808080' },
      right: { color: '#404040' },
    })
    const merged = table.rows[5].cells[0]
    expect(merged).toMatchObject({
      vMerge: 'restart',
      verticalAlign: 'center',
      shading: '#fff2cc',
    })
    expect(paragraphText(merged.paragraphs[0])).toBe('Stock note: deliveries arrive on Tuesday.')
    const continuation = table.rows[6].cells[0]
    expect(continuation.vMerge).toBe('continue')
    expect(continuation.shading).toBeUndefined()
    expect(paragraphText(continuation.paragraphs[0])).toBe('')
    const aligned = table.rows[23]
    expect(aligned.storedHeightTwips).toBe(720)
    expect(aligned.cells.map((cell) => cell.verticalAlign)).toEqual([
      'top',
      'center',
      'bottom',
      'top',
    ])
    expect(aligned.cells.map((cell) => paragraphText(cell.paragraphs[0]))).toEqual([
      'Top aligned',
      'Centred',
      'Bottom aligned',
      'Default top',
    ])
    const subtotal = table.rows[24]
    expect(subtotal.isHeader).toBe(false)
    expect(
      subtotal.cells.map((cell) => ({
        colStart: cell.colStart,
        colSpan: cell.colSpan,
        widthTwips: cell.widthTwips,
        shading: cell.shading,
        margins: cell.margins,
        text: paragraphText(cell.paragraphs[0]),
      })),
    ).toEqual([
      {
        colStart: 0,
        colSpan: 3,
        widthTwips: 5100,
        shading: '#f2f2f2',
        margins: { top: 60, right: 110, bottom: 60, left: 110 },
        text: 'Subtotal for the spring order',
      },
      {
        colStart: 3,
        colSpan: 1,
        widthTwips: 1900,
        shading: '#f2f2f2',
        margins: { top: 60, right: 110, bottom: 60, left: 110 },
        text: '389.05',
      },
    ])
  })

  it('reads legacy table alignment, row split flags and exact row heights', () => {
    const { document, notices } = readDoc(loadFixture('legacy-table-row-layout.doc'))
    expect(notices).toEqual([])
    const tables = document.sections[0].blocks.flatMap((block) =>
      block.kind === 'table' ? [block.table] : [],
    )
    expect(tables).toHaveLength(3)
    const [center, right, left] = tables
    expect(center.alignment).toBe('center')
    expect(center.gridTwips).toEqual([4800, 3200])
    expect(center.rows).toHaveLength(4)
    expect(center.rows[0]).toMatchObject({ isHeader: true, canSplit: false })
    expect(center.rows[1]).toMatchObject({
      canSplit: false,
      storedHeightTwips: 1200,
      heightRule: 'exact',
    })
    expect(center.rows[2]).toMatchObject({ canSplit: true })
    expect(center.rows[2].storedHeightTwips).toBeUndefined()
    expect(center.rows[2].cells.map((cell) => paragraphText(cell.paragraphs[0]))).toEqual([
      'Split cell line 1.',
      'Split B',
    ])
    expect(center.rows[3]).toMatchObject({ canSplit: false })
    expect(right.alignment).toBe('right')
    expect(left.alignment).toBeUndefined()
  })

  it('keeps unsupported legacy table forms reported without dropping text', () => {
    const bytes = loadFixture('legacy-table.doc').slice()
    const at = findBytes(bytes, hexBytes('08d6300002000010'))
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at + 4] = 0
    const { document, notices } = readDoc(bytes)
    expect(notices).toEqual([{ kind: 'table', count: 1 }])
    const table = document.sections[0].blocks[1]
    expect(table.kind).toBe('table')
    if (table.kind !== 'table') return
    expect(table.table.rows).toHaveLength(2)
    expect(paragraphText(table.table.rows[0].cells[0].paragraphs[0])).toBe(
      'Cell A1 wraps across several words in its narrower column.',
    )
  })

  it('reads legacy note reference markers in body text as superscripts and omits comment markers', () => {
    const { document, notices } = readDoc(loadFixture('legacy-notes-comments.doc'))
    expect(notices).toEqual([])
    const paragraphs = paragraphsOf(document)
    expect(paragraphs.map(paragraphText)).toEqual([
      'Body before1 body after note.',
      'Commented body text.',
      'Body before endnotei body after endnote.',
      'Final body paragraph.',
      'iEndnote text content.',
    ])
    const footnoteMarker = paragraphs[0].items.find(
      (item) => item.kind === 'text' && item.text === '1',
    )
    expect(footnoteMarker?.kind === 'text' ? footnoteMarker.style : undefined).toMatchObject({
      verticalAlign: 'superscript',
    })
    const endnoteMarker = paragraphs[2].items.find(
      (item) => item.kind === 'text' && item.text === 'i',
    )
    expect(endnoteMarker?.kind === 'text' ? endnoteMarker.style : undefined).toMatchObject({
      verticalAlign: 'superscript',
    })
    for (const paragraph of paragraphs) {
      expect(paragraphText(paragraph)).not.toContain('\u0002')
      expect(paragraphText(paragraph)).not.toContain('\u0005')
    }
  })

  it('reads legacy footnote and endnote stories with markers and omits comment stories', () => {
    const { document, notices } = readDoc(loadFixture('legacy-notes-comments.doc'))
    expect(notices).toEqual([])
    const footnotes = document.sections[0].footnotes ?? []
    expect(footnotes).toHaveLength(1)
    expect(paragraphText(footnotes[0])).toBe('1Footnote text content.')
    expect(footnotes[0].items[0]).toMatchObject({
      kind: 'text',
      text: '1',
      style: { verticalAlign: 'superscript' },
    })
    expect(footnotes[0].props.borders).toMatchObject({
      top: { style: 'single', widthEighths: 4, color: '#000000', spacePt: 4.9 },
    })
    expect(footnotes[0].props.indentRight).toBe(6480)
    const paragraphs = paragraphsOf(document).map(paragraphText)
    expect(paragraphs).not.toContain('Comment text content.')
    expect(paragraphs).not.toContain('Comment: Comment text content.')
    const endnote = paragraphsOf(document).at(-1)!
    expect(paragraphText(endnote)).toBe('iEndnote text content.')
    expect(endnote.items[0]).toMatchObject({
      kind: 'text',
      text: 'i',
      style: { verticalAlign: 'superscript' },
    })
    expect(endnote.props.borders).toMatchObject({
      top: { style: 'single', widthEighths: 4, color: '#000000', spacePt: 4.9 },
    })
    expect(endnote.props.spacingBefore).toBe(-17)
  })

  it('preserves legacy body text around note and comment references', () => {
    const { document } = readDoc(loadFixture('legacy-notes-comments.doc'))
    const body = paragraphsOf(document).slice(0, 4).map(paragraphText)
    expect(body).toEqual([
      'Body before1 body after note.',
      'Commented body text.',
      'Body before endnotei body after endnote.',
      'Final body paragraph.',
    ])
  })

  it('draws legacy notes and omitted comments without a skipped-content notice', () => {
    const { document, notices } = readDoc(loadFixture('legacy-notes-comments.doc'))
    expect(notices).toEqual([])
    expect(document.sections[0].footnotes).toHaveLength(1)
    expect(paragraphsOf(document)).toHaveLength(5)
  })

  it('draws legacy tables with stored table styles using stored table and cell formatting', () => {
    const { document, notices } = readDoc(loadFixture('legacy-table-style.doc'))
    expect(notices).toEqual([])
    const blocks = document.sections[0].blocks
    expect(blocks.map((block) => block.kind)).toEqual(['paragraph', 'table', 'paragraph'])
    expect(blocks[0].kind === 'paragraph' ? paragraphText(blocks[0].paragraph) : '').toBe(
      'Before styled table.',
    )
    const table = blocks[1]
    expect(table.kind).toBe('table')
    if (table.kind !== 'table') return
    expect(table.table.gridTwips).toEqual([3000, 3000])
    expect(table.table.rows).toHaveLength(2)
    expect(
      table.table.rows.map((row) => row.cells.map((cell) => paragraphText(cell.paragraphs[0]))),
    ).toEqual([
      ['Styled header A', 'Styled header B'],
      ['Styled body A', 'Styled body B'],
    ])
    const headerCell = table.table.rows[0].cells[0]
    expect(headerCell).toMatchObject({
      widthTwips: 3000,
      shading: '#d9e2f3',
      borders: {
        top: { style: 'single', widthEighths: 4, color: '#4472c4' },
        left: { style: 'single', widthEighths: 4, color: '#4472c4' },
        bottom: { style: 'single', widthEighths: 4, color: '#4472c4' },
        right: { style: 'single', widthEighths: 4, color: '#4472c4' },
      },
    })
    expect(headerCell.paragraphs[0].items[0]).toMatchObject({ kind: 'text', style: { bold: true } })
    const bodyCell = table.table.rows[1].cells[0]
    expect(bodyCell.shading).toBeUndefined()
    expect(bodyCell.borders).toEqual(headerCell.borders)
    expect(bodyCell.paragraphs[0].items[0]).toMatchObject({ kind: 'text', style: { bold: false } })
    expect(blocks[2].kind === 'paragraph' ? paragraphText(blocks[2].paragraph) : '').toBe(
      'After styled table.',
    )
  })

  it('draws a legacy floating table at its stored horizontal offset', () => {
    const { document, notices } = readDoc(loadFixture('legacy-floating-table.doc'))
    expect(notices).toEqual([])
    const blocks = document.sections[0].blocks
    expect(blocks.map((block) => block.kind)).toEqual(['paragraph', 'table', 'paragraph'])
    expect(blocks[0].kind === 'paragraph' ? paragraphText(blocks[0].paragraph) : '').toBe(
      'Paragraph before floating table.',
    )
    const table = blocks[1]
    expect(table.kind).toBe('table')
    if (table.kind !== 'table') return
    expect(table.table).toMatchObject({
      gridTwips: [2160, 2160],
      margins: { top: 60, right: 108, bottom: 60, left: 108 },
      floating: {
        offsetLeftTwips: 602,
        offsetTopTwips: 0,
        distanceLeftTwips: 180,
        distanceRightTwips: 180,
      },
    })
    expect(table.table.rows).toHaveLength(2)
    expect(
      table.table.rows.map((row) => row.cells.map((cell) => paragraphText(cell.paragraphs[0]))),
    ).toEqual([
      ['Floating left', 'Floating right'],
      ['Second row left', 'Second row right'],
    ])
    for (const cell of table.table.rows[0].cells) {
      expect(cell).toMatchObject({
        widthTwips: 2160,
        borders: {
          top: { style: 'single', widthEighths: 8, color: '#404040' },
          left: { style: 'single', widthEighths: 8, color: '#404040' },
          bottom: { style: 'single', widthEighths: 8, color: '#404040' },
          right: { style: 'single', widthEighths: 8, color: '#404040' },
        },
      })
    }
    expect(blocks[2].kind === 'paragraph' ? paragraphText(blocks[2].paragraph) : '').toContain(
      'Paragraph after floating table:',
    )
  })

  it('reads a legacy centered floating table with huge row property records', () => {
    const { document, notices } = readDoc(loadFixture('legacy-floating-table-wide.doc'))
    expect(notices).toEqual([])
    const blocks = document.sections[0].blocks
    expect(blocks.map((block) => block.kind)).toEqual([
      'paragraph',
      'table',
      'paragraph',
      'paragraph',
    ])
    const table = blocks[1]
    expect(table.kind).toBe('table')
    if (table.kind !== 'table') return
    expect(table.table.floating).toMatchObject({
      horizontalAlign: 'center',
      offsetLeftTwips: 0,
      offsetTopTwips: 0,
      distanceLeftTwips: 180,
      distanceRightTwips: 180,
    })
    expect(table.table.gridTwips).toHaveLength(24)
    expect(table.table.rows).toHaveLength(2)
    expect(table.table.rows.map((row) => row.cells.length)).toEqual([24, 24])
    expect(table.table.rows[0].cells[0].paragraphs.map(paragraphText)).toEqual(['A'])
    expect(table.table.rows[1].cells[0].paragraphs.map(paragraphText)).toEqual(['B'])
    expect(blocks[2].kind === 'paragraph' ? paragraphText(blocks[2].paragraph) : '').toBe(
      'After floating table.',
    )
  })

  it('reads a legacy right-aligned floating table horizontal alignment', () => {
    const { document, notices } = readDoc(loadFixture('legacy-floating-table-right.doc'))
    expect(notices).toEqual([])
    const table = document.sections[0].blocks[1]
    expect(table.kind).toBe('table')
    if (table.kind !== 'table') return
    expect(table.table.floating).toMatchObject({
      horizontalAlign: 'right',
      offsetLeftTwips: 0,
      distanceLeftTwips: 180,
      distanceRightTwips: 180,
    })
    expect(table.table.rows).toHaveLength(2)
  })

  it('draws a legacy nested table inside the enclosing table cell at stored columns', () => {
    const { document } = readDoc(loadFixture('legacy-nested-table.doc'))
    const blocks = document.sections[0].blocks
    const table = blocks[1]
    expect(table.kind).toBe('table')
    if (table.kind !== 'table') return
    expect(table.table.rows).toHaveLength(1)
    expect(table.table.rows[0].cells).toHaveLength(1)
    const cell = table.table.rows[0].cells[0]
    expect(cell.paragraphs.map(paragraphText)).toEqual([
      'Outer before nested.',
      'Outer after nested.',
    ])
    expect(cell.blocks?.map((block) => block.kind)).toEqual(['paragraph', 'table', 'paragraph'])
    const nested = cell.blocks?.[1]
    expect(nested?.kind).toBe('table')
    if (nested?.kind !== 'table') return
    expect(nested.table.gridTwips).toEqual([2400, 2400])
    expect(nested.table.rows).toHaveLength(1)
    expect(
      nested.table.rows[0].cells.map((nestedCell) => paragraphText(nestedCell.paragraphs[0])),
    ).toEqual(['Inner A', 'Inner B'])
    expect(nested.table.rows[0].cells.map((nestedCell) => nestedCell.widthTwips)).toEqual([
      2400, 2400,
    ])
    expect(nested.table.rows[0].cells[0].borders).toEqual({
      top: { style: 'single', widthEighths: 4, color: '#000000' },
      left: { style: 'single', widthEighths: 4, color: '#000000' },
      bottom: { style: 'single', widthEighths: 4, color: '#000000' },
    })
    expect(nested.table.rows[0].cells[1].borders).toEqual({
      top: { style: 'single', widthEighths: 4, color: '#000000' },
      bottom: { style: 'single', widthEighths: 4, color: '#000000' },
      right: { style: 'single', widthEighths: 4, color: '#000000' },
    })
  })

  it('places enclosing cell text before and after a nested table in document order', () => {
    const { document } = readDoc(loadFixture('legacy-nested-table.doc'))
    const table = document.sections[0].blocks[1]
    expect(table.kind).toBe('table')
    if (table.kind !== 'table') return
    const blocks = table.table.rows[0].cells[0].blocks ?? []
    expect(blocks.map((block) => block.kind)).toEqual(['paragraph', 'table', 'paragraph'])
    expect(blocks[0].kind === 'paragraph' ? paragraphText(blocks[0].paragraph) : '').toBe(
      'Outer before nested.',
    )
    expect(blocks[2].kind === 'paragraph' ? paragraphText(blocks[2].paragraph) : '').toBe(
      'Outer after nested.',
    )
  })

  it('preserves enclosing legacy table layout around a nested table', () => {
    const { document } = readDoc(loadFixture('legacy-nested-table.doc'))
    const blocks = document.sections[0].blocks
    expect(blocks.map((block) => block.kind)).toEqual(['paragraph', 'table', 'paragraph'])
    expect(blocks[0].kind === 'paragraph' ? paragraphText(blocks[0].paragraph) : '').toBe(
      'Before outer table.',
    )
    expect(blocks[2].kind === 'paragraph' ? paragraphText(blocks[2].paragraph) : '').toBe(
      'After outer table.',
    )
    const table = blocks[1]
    expect(table.kind).toBe('table')
    if (table.kind !== 'table') return
    expect(table.table.gridTwips).toEqual([7200])
    expect(table.table.rows).toHaveLength(1)
    expect(table.table.rows[0].cells[0]).toMatchObject({
      colStart: 0,
      colSpan: 1,
      widthTwips: 7200,
    })
  })

  it('draws supported legacy nested tables without a skipped-content notice', () => {
    const { document, notices } = readDoc(loadFixture('legacy-nested-table.doc'))
    expect(notices).toEqual([])
    expect(document.sections[0].blocks.map((block) => block.kind)).toEqual([
      'paragraph',
      'table',
      'paragraph',
    ])
  })

  it('draws legacy inserted text with author colour and underline', () => {
    const { document, notices } = readDoc(loadFixture('legacy-tracked-changes.doc'))
    expect(notices).toEqual([])
    const paragraph = paragraphsOf(document)[1]
    const inserted = paragraph.items.find(
      (item) => item.kind === 'text' && item.text === 'AliceInsert',
    )
    expect(inserted).toMatchObject({
      kind: 'text',
      text: 'AliceInsert',
      style: {
        family: 'Calibri',
        sizePt: 11,
        bold: false,
        italic: false,
        underline: true,
        strike: false,
        color: '#0646a2',
      },
    })
  })

  it('draws legacy deleted text with author colour and strike-through', () => {
    const paragraph = paragraphsOf(readDoc(loadFixture('legacy-tracked-changes.doc')).document)[1]
    const deleted = paragraph.items.find(
      (item) => item.kind === 'text' && item.text === 'AliceDelete',
    )
    expect(deleted).toMatchObject({
      kind: 'text',
      text: 'AliceDelete',
      style: {
        family: 'Calibri',
        sizePt: 11,
        bold: false,
        italic: false,
        underline: false,
        strike: true,
        color: '#0646a2',
      },
    })
  })

  it('uses distinct legacy revision colours for different authors', () => {
    const paragraph = paragraphsOf(readDoc(loadFixture('legacy-tracked-changes.doc')).document)[1]
    const runs = Object.fromEntries(
      paragraph.items.filter((item) => item.kind === 'text').map((item) => [item.text, item.style]),
    )
    expect(runs.AliceInsert).toMatchObject({ color: '#0646a2', underline: true, strike: false })
    expect(runs.AliceDelete).toMatchObject({ color: '#0646a2', underline: false, strike: true })
    expect(runs.BobInsert).toMatchObject({ color: '#579d1c', underline: true, strike: false })
    expect(runs.BobDelete).toMatchObject({ color: '#579d1c', underline: false, strike: true })
    expect(runs.AliceInsert.color).not.toBe(runs.BobInsert.color)
  })

  it('draws supported legacy tracked insertions and deletions without a skipped-content notice', () => {
    const { document, notices } = readDoc(loadFixture('legacy-tracked-changes.doc'))
    expect(notices).toEqual([])
    expect(paragraphsOf(document).map(paragraphText)).toEqual([
      'Before legacy tracked changes.',
      'Start AliceInsert mid AliceDelete then BobInsert end BobDelete.',
      'After legacy tracked changes.',
    ])
  })

  const withUnsupportedRevisionForm = () => {
    const bytes = loadFixture('legacy-tracked-changes.doc').slice()
    const at = findBytes(bytes, hexBytes('a8ec270d0108'))
    expect(at).toBeGreaterThanOrEqual(0)
    bytes[at + 4] = 0x02
    return bytes
  }

  it('draws legacy text with unsupported revision forms plainly without revision marks', () => {
    const paragraph = paragraphsOf(readDoc(withUnsupportedRevisionForm()).document)[1]
    expect(paragraphText(paragraph)).toBe(
      'Start AliceInsert mid AliceDelete then BobInsert end BobDelete.',
    )
    const plain = paragraph.items.find(
      (item) => item.kind === 'text' && item.text.includes('BobInsert'),
    )
    expect(plain).toMatchObject({
      kind: 'text',
      style: { underline: false, strike: false },
    })
    expect(plain && plain.kind === 'text' ? plain.style.color : undefined).toBeUndefined()
    expect(
      paragraph.items.find((item) => item.kind === 'text' && item.text === 'AliceInsert'),
    ).toMatchObject({
      kind: 'text',
      style: { underline: true, color: '#0646a2' },
    })
  })

  it('preserves legacy paragraph text around unsupported revision forms', () => {
    const { document, notices } = readDoc(withUnsupportedRevisionForm())
    expect(notices).toEqual([])
    expect(paragraphsOf(document).map(paragraphText)).toEqual([
      'Before legacy tracked changes.',
      'Start AliceInsert mid AliceDelete then BobInsert end BobDelete.',
      'After legacy tracked changes.',
    ])
  })

  it('draws legacy unsupported revision forms without a skipped-content notice', () => {
    const { document, notices } = readDoc(withUnsupportedRevisionForm())
    expect(notices).toEqual([])
    expect(paragraphsOf(document)).toHaveLength(3)
  })

  it('reads legacy keep and contextual paragraph flags', () => {
    const keep = readDoc(loadFixture('legacy-keep-with-next-and-lines.doc'))
    expect(keep.notices).toEqual([])
    const keepParagraphs = paragraphsOf(keep.document)
    expect(
      keepParagraphs.find((paragraph) => paragraphText(paragraph) === 'Keep next heading.')!.props
        .keepNext,
    ).toBe(true)
    expect(
      keepParagraphs.find((paragraph) =>
        paragraphText(paragraph).startsWith('Keep lines paragraph'),
      )!.props.keepLines,
    ).toBe(true)
    expect(
      keepParagraphs.find((paragraph) => paragraphText(paragraph) === 'Chain one keeps next.')!
        .props.keepNext,
    ).toBe(true)

    const contextual = readDoc(loadFixture('legacy-contextual-spacing.doc'))
    expect(contextual.notices).toEqual([])
    const contextualParagraphs = paragraphsOf(contextual.document)
    const byText = (text: string) =>
      contextualParagraphs.find((paragraph) => paragraphText(paragraph) === text)!
    expect(byText('Context after only.').props.contextualSpacing).toBe(true)
    expect(byText('Context before and after.').props.contextualSpacing).toBe(true)
    expect(byText('Tight style one.').props.contextualSpacing).toBe(true)
    expect(byText('Tight style cleared.').props.contextualSpacing).toBe(false)
  })
})
