import { act, cleanup, render, screen, waitFor } from '@testing-library/react'
import { beforeEach, describe, expect, it, vi } from 'vite-plus/test'
import { createDirectClient, type EngineClient } from '../engine/client'
import type { LayoutResult } from '../engine/run'
import type { Fragment, ImagePlacement, Page } from '../layout/types'
import {
  anchoredPictureXml,
  buildDocx,
  buildZip,
  complexField,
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
} from '../test/docx-builder'
import { loadFixture, loadFonts } from '../test/reference'
import { createWorkerClient } from '../engine/worker-client'
import { OpendocViewer, type FontFile } from './OpendocViewer'

vi.mock('../engine/worker-client', async () => {
  const actual = await vi.importActual<typeof import('../engine/client')>('../engine/client')
  return { createWorkerClient: vi.fn(() => actual.createDirectClient()) }
})

const mockedCreateWorkerClient = vi.mocked(createWorkerClient)

function testFonts(): FontFile[] {
  return loadFonts().map((font) => ({
    family: font.family,
    weight: font.bold ? 'bold' : 'normal',
    style: font.italic ? 'italic' : 'normal',
    bytes: font.bytes,
  }))
}

function fileFrom(bytes: Uint8Array, name: string): File {
  const copy = bytes.slice()
  return new File([copy.buffer as ArrayBuffer], name, {
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  })
}

function deferred<T>() {
  let resolve!: (value: T) => void
  let reject!: (error: Error) => void
  const promise = new Promise<T>((res, rej) => {
    resolve = res
    reject = rej
  })
  return { promise, resolve, reject }
}

function fakeClient(deferredResult: ReturnType<typeof deferred<LayoutResult>>): {
  client: EngineClient
  cancel: ReturnType<typeof vi.fn>
} {
  const cancel = vi.fn()
  return {
    cancel,
    client: {
      layout: vi.fn(() => deferredResult.promise),
      cancel,
    },
  }
}

function fakePage(text: string): Page {
  return {
    widthPt: 300,
    heightPt: 400,
    shapes: [],
    images: [],
    fragments: [
      {
        text,
        xPt: 10,
        topPt: 20,
        lineHeightPt: 14,
        normalLineHeightPt: 14,
        fontAscentPt: 10,
        baselinePt: 30,
        widthPt: 80,
        fontFamily: 'Calibri',
        fontSizePt: 11,
        bold: false,
        italic: false,
        underline: false,
        strike: false,
      },
    ],
  }
}

const baseFragment: Fragment = {
  text: 'Fragment text',
  xPt: 10,
  topPt: 100,
  lineHeightPt: 14.35,
  normalLineHeightPt: 14.35,
  fontAscentPt: 10.7,
  baselinePt: 110.7,
  widthPt: 80,
  fontFamily: 'Calibri',
  fontSizePt: 11,
  bold: false,
  italic: false,
  underline: false,
  strike: false,
}

const baseImage: ImagePlacement = {
  assetId: 'image-1',
  xPt: 10,
  topPt: 10,
  widthPt: 20,
  heightPt: 20,
}

function pageWith(fragments: Fragment[], images: ImagePlacement[] = []): Page {
  return { widthPt: 300, heightPt: 400, shapes: [], images, fragments }
}

function clientForPage(page: Page): EngineClient {
  const result: LayoutResult = {
    pages: [page],
    notices: [],
    assets: [{ id: 'image-1', mediaType: 'image/png', bytes: pngStub() }],
  }
  return { layout: vi.fn(() => Promise.resolve(result)), cancel: vi.fn() }
}

async function renderFragment(overrides: Partial<Fragment>): Promise<HTMLElement> {
  const fragment = { ...baseFragment, ...overrides }
  mockedCreateWorkerClient.mockImplementationOnce(() => clientForPage(pageWith([fragment])))
  render(
    <OpendocViewer file={fileFrom(new Uint8Array([1]), 'fragment.docx')} fonts={testFonts()} />,
  )
  return screen.findByText(fragment.text)
}

async function renderStackingPage(): Promise<HTMLElement> {
  const page = pageWith(
    [{ ...baseFragment, text: 'Overlap text' }],
    [
      { ...baseImage, alt: 'Anchored behind' },
      { ...baseImage, alt: 'Inline picture', inline: true },
      { ...baseImage, alt: 'Anchored front', front: true },
    ],
  )
  mockedCreateWorkerClient.mockImplementationOnce(() => clientForPage(page))
  render(<OpendocViewer file={fileFrom(new Uint8Array([1]), 'layers.docx')} fonts={testFonts()} />)
  await screen.findByText('Overlap text')
  return document.querySelector<HTMLElement>('[data-page="1"]')!
}

beforeEach(() => {
  mockedCreateWorkerClient.mockReset()
  mockedCreateWorkerClient.mockImplementation(() => createDirectClient())
})

describe('OpendocViewer', () => {
  it('shows an empty state before a document is chosen', () => {
    render(<OpendocViewer file={null} fonts={testFonts()} />)
    expect(screen.getByText('No document open.')).toBeInTheDocument()
    expect(screen.queryByRole('document')).not.toBeInTheDocument()
  })

  it('shows the first page of a chosen document', async () => {
    const file = fileFrom(loadFixture('paragraphs-a4.docx'), 'paragraphs-a4.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(
      await screen.findByText('opendoc layout sample', {}, { timeout: 3000 }),
    ).toBeInTheDocument()
    expect(screen.getByRole('document', { name: 'paragraphs-a4.docx' })).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(5)
  })

  it('refuses a plain text file saved as docx', async () => {
    const file = fileFrom(
      new TextEncoder().encode('This is plain text, not a Word document.\n'),
      'plain.docx',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(
      await screen.findByText(/This file is not a readable \.docx document/),
    ).toBeInTheDocument()
    expect(screen.getByRole('alert')).toBeInTheDocument()
    expect(screen.queryByRole('document')).not.toBeInTheDocument()
  })

  it('refuses a zip without a document part', async () => {
    const bytes = buildZip([{ name: '[Content_Types].xml', data: '<Types/>' }])
    render(<OpendocViewer file={fileFrom(bytes, 'empty.zip.docx')} fonts={testFonts()} />)
    expect(await screen.findByText(/no main document part/i)).toBeInTheDocument()
    expect(screen.queryByRole('document')).not.toBeInTheDocument()
  })

  it('refuses a file with zero bytes', async () => {
    render(<OpendocViewer file={fileFrom(new Uint8Array(0), 'zero.docx')} fonts={testFonts()} />)
    expect(await screen.findByText(/This file is empty, not a Word document/)).toBeInTheDocument()
    expect(screen.queryByRole('document')).not.toBeInTheDocument()
  })

  it('names a skipped table in a notice', async () => {
    const nested = tableXml([tableRow([tableCell(textParagraph('nested'))])], { grid: [1000] })
    const outer = tableXml([tableRow([tableCell(textParagraph('cell') + nested)])], {
      grid: [2000],
    })
    const bytes = buildDocx({
      body: textParagraph('Before') + outer + textParagraph('After'),
    })
    render(<OpendocViewer file={fileFrom(bytes, 'table.docx')} fonts={testFonts()} />)
    expect(await screen.findByText('Skipped content: 1 table.')).toBeInTheDocument()
    expect(screen.getByRole('document')).toBeInTheDocument()
    expect(screen.getByText('cell')).toBeInTheDocument()
  })

  it('shows no notice for a supported document', async () => {
    const table = tableXml([tableRow([tableCell(textParagraph('cell text'))])], { grid: [2000] })
    const numberingXml = listNumberingXml({
      abstracts: [{ id: 0, levels: [{ format: 'decimal', text: '%1.', left: 720, hanging: 360 }] }],
      nums: [{ id: 1, abstractId: 0 }],
    })
    const headerVariants = [
      {
        type: 'default',
        xml: headerFooterXml('header', textParagraph('Default header')),
      },
      {
        type: 'first',
        xml: headerFooterXml('header', textParagraph('Running header')),
      },
      {
        type: 'even',
        xml: headerFooterXml('header', textParagraph('Even header')),
      },
    ]
    const footerVariants = [
      {
        type: 'default',
        xml: headerFooterXml(
          'footer',
          `<w:p>${textRun('Page ')}${simpleField('PAGE', '1')}${textRun(' of ')}${simpleField('NUMPAGES', '1')}</w:p>`,
        ),
      },
      {
        type: 'first',
        xml: headerFooterXml(
          'footer',
          `<w:p>${textRun('Page ')}${simpleField('PAGE', '1')}${textRun(' of ')}${complexField('NUMPAGES', '1')}</w:p>`,
        ),
      },
      {
        type: 'even',
        xml: headerFooterXml(
          'footer',
          `<w:p>${textRun('Page ')}${complexField('PAGE', '1')}${textRun(' of ')}${simpleField('NUMPAGES', '1')}</w:p>`,
        ),
      },
    ]
    const bytes = buildDocx({
      body:
        textParagraph('Before') +
        table +
        listParagraph('First item', { numId: 1 }) +
        listParagraph('Second item', { numId: 1 }) +
        `<w:p>${inlinePictureXml('rId5', { description: 'Supported picture' })}</w:p>`,
      numberingXml,
      headerVariants,
      footerVariants,
      differentFirstPage: true,
      evenAndOddHeaders: true,
      images: [{ id: 'rId5', bytes: pngStub() }],
    })
    render(<OpendocViewer file={fileFrom(bytes, 'supported.docx')} fonts={testFonts()} />)
    expect(await screen.findByText('First item')).toBeInTheDocument()
    expect(screen.getByText('cell text')).toBeInTheDocument()
    expect(screen.getByText('Second item')).toBeInTheDocument()
    expect(screen.getByText('Running header')).toBeInTheDocument()
    expect(screen.getByText('Page 1 of 1')).toBeInTheDocument()
    expect(screen.getByAltText('Supported picture')).toBeInTheDocument()
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('names a skipped drawing in a notice', async () => {
    const bytes = buildDocx({
      body:
        textParagraph('Visible text') +
        `<w:p>${inlinePictureXml('rId5', { description: 'Broken picture' })}</w:p>`,
      images: [{ id: 'rId5', bytes: new Uint8Array([1, 2, 3]) }],
    })
    render(<OpendocViewer file={fileFrom(bytes, 'drawing.docx')} fonts={testFonts()} />)
    expect(await screen.findByText('Skipped content: 1 image or drawing.')).toBeInTheDocument()
    expect(screen.getByText('Visible text')).toBeInTheDocument()
    expect(screen.queryByAltText('Broken picture')).not.toBeInTheDocument()
  })

  it('draws inline images from in-memory object URLs and revokes them', async () => {
    let created = 0
    const createUrl = vi
      .spyOn(URL, 'createObjectURL')
      .mockImplementation(() => `blob:inline-image-${(created += 1)}`)
    const revokeUrl = vi.spyOn(URL, 'revokeObjectURL').mockImplementation(() => {})
    const file = fileFrom(loadFixture('images.docx'), 'images.docx')
    const { rerender, unmount } = render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Figures follow.')).toBeInTheDocument()
    const pictures = document.querySelectorAll<HTMLImageElement>('[data-page="1"] img')
    expect(pictures).toHaveLength(2)
    expect(pictures[0].getAttribute('alt')).toBe('Red rectangle')
    expect(pictures[0].getAttribute('src')).toBe('blob:inline-image-1')
    expect(pictures[0].style.left).toBe('72pt')
    expect(pictures[0].style.top).toBe('94.5pt')
    expect(pictures[0].style.width).toBe('108pt')
    expect(pictures[0].style.height).toBe('54pt')
    expect(pictures[1].getAttribute('alt')).toBe('Blue rectangle')
    expect(createUrl).toHaveBeenCalledTimes(2)
    const firstBlob = createUrl.mock.calls[0][0] as Blob
    expect(firstBlob).toBeInstanceOf(Blob)
    expect(firstBlob.type).toBe('image/png')
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()

    rerender(<OpendocViewer file={null} fonts={testFonts()} />)
    await waitFor(() => expect(revokeUrl).toHaveBeenCalledTimes(2))
    unmount()
    createUrl.mockRestore()
    revokeUrl.mockRestore()
  })

  it('names a skipped list in a notice', async () => {
    const bytes = buildDocx({ body: listParagraph('Unnumbered item', { numId: 9 }) })
    render(<OpendocViewer file={fileFrom(bytes, 'list.docx')} fonts={testFonts()} />)
    expect(await screen.findByText('Skipped content: 1 list.')).toBeInTheDocument()
    expect(screen.getByText('Unnumbered item')).toBeInTheDocument()
  })

  it('names a skipped field in a notice', async () => {
    const footerXml = headerFooterXml(
      'footer',
      `<w:p>${textRun('Date: ')}${simpleField('PRIVATE', '')}</w:p>`,
    )
    const bytes = buildDocx({ body: textParagraph('Body'), footerXml })
    render(<OpendocViewer file={fileFrom(bytes, 'field.docx')} fonts={testFonts()} />)
    expect(await screen.findByText('Skipped content: 1 field.')).toBeInTheDocument()
    expect(screen.getByText(/Date:/)).toBeInTheDocument()
  })

  it('names a skipped header or footer in a notice', async () => {
    const bytes = buildDocx({
      body: textParagraph('Body text'),
      sectExtra: '<w:headerReference w:type="default" r:id="rId99"/>',
    })
    render(<OpendocViewer file={fileFrom(bytes, 'missing-header.docx')} fonts={testFonts()} />)
    expect(await screen.findByText('Skipped content: 1 header or footer.')).toBeInTheDocument()
    expect(screen.getByText('Body text')).toBeInTheDocument()
  })

  it('draws header and footer variants on each page', async () => {
    const file = fileFrom(loadFixture('header-variants.docx'), 'header-variants.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('First page header')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(4)
    expect(screen.getAllByText('Even page header')).toHaveLength(2)
    expect(screen.getByText('Default header')).toBeInTheDocument()
    expect(screen.getByText('First footer - Page 1 of 4')).toBeInTheDocument()
    expect(screen.getByText('Even footer - Page 2 of 4')).toBeInTheDocument()
    expect(screen.getByText('Default footer - Page 3 of 4')).toBeInTheDocument()
    expect(screen.getByText('Even footer - Page 4 of 4')).toBeInTheDocument()
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws headers, footers and page fields on every page', async () => {
    const file = fileFrom(loadFixture('header-footer.docx'), 'header-footer.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findAllByText('Quarterly report')).toHaveLength(3)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(3)
    expect(screen.getByText('Page 1 of 3')).toBeInTheDocument()
    expect(screen.getByText('Page 2 of 3')).toBeInTheDocument()
    expect(screen.getByText('Page 3 of 3')).toBeInTheDocument()
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws list markers and hanging indents', async () => {
    const file = fileFrom(loadFixture('lists.docx'), 'lists.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Wireless keyboards')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(2)
    expect(screen.getAllByText('\u2022').length).toBeGreaterThan(0)
    expect(screen.getAllByText('\u2013').length).toBeGreaterThan(0)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws table shading and borders from shapes behind the text', async () => {
    const file = fileFrom(loadFixture('table-simple.docx'), 'table-simple.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('A simple table follows this paragraph.')).toBeInTheDocument()
    const page = document.querySelector('[data-page="1"]')!
    const svg = page.querySelector('svg')
    expect(svg).not.toBeNull()
    expect(svg!.getAttribute('aria-hidden')).toBe('true')
    expect(page.querySelectorAll('rect[fill="#d9e2f3"]')).toHaveLength(4)
    expect(page.querySelector('rect[fill="#fff2cc"]')).not.toBeNull()
    expect(page.querySelectorAll('line[stroke="#404040"]').length).toBeGreaterThan(0)
    expect(page.querySelectorAll('line[stroke="#808080"]').length).toBeGreaterThan(0)
    expect(page.querySelectorAll('span').length).toBeGreaterThan(0)
  })

  it('refuses a document whose font was not supplied', async () => {
    const file = fileFrom(loadFixture('paragraphs-a4.docx'), 'no-font.docx')
    render(<OpendocViewer file={file} fonts={[]} />)
    expect(
      await screen.findByText(/This document uses the font "Calibri", which was not supplied/),
    ).toBeInTheDocument()
    expect(screen.queryByRole('document')).not.toBeInTheDocument()
  })

  it('shows an opening state while a document is read', async () => {
    const result = deferred<LayoutResult>()
    mockedCreateWorkerClient.mockImplementationOnce(() => fakeClient(result).client)
    const file = fileFrom(new TextEncoder().encode('waits in the fake client'), 'slow.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Opening document...')).toBeInTheDocument()
    expect(screen.queryByRole('document')).not.toBeInTheDocument()
    await act(async () => {
      result.resolve({ pages: [fakePage('Loaded page text')], notices: [], assets: [] })
    })
    expect(await screen.findByText('Loaded page text')).toBeInTheDocument()
    expect(screen.queryByText('Opening document...')).not.toBeInTheDocument()
  })

  it('shows the newer document when another is chosen while opening', async () => {
    const first = deferred<LayoutResult>()
    const second = deferred<LayoutResult>()
    mockedCreateWorkerClient
      .mockImplementationOnce(() => fakeClient(first).client)
      .mockImplementationOnce(() => fakeClient(second).client)
    const fileA = fileFrom(new TextEncoder().encode('first'), 'first.docx')
    const fileB = fileFrom(new TextEncoder().encode('second'), 'second.docx')
    const { rerender } = render(<OpendocViewer file={fileA} fonts={testFonts()} />)
    expect(await screen.findByText('Opening document...')).toBeInTheDocument()
    rerender(<OpendocViewer file={fileB} fonts={testFonts()} />)
    await waitFor(() => expect(mockedCreateWorkerClient).toHaveBeenCalledTimes(2))
    await act(async () => {
      second.resolve({ pages: [fakePage('Second document page')], notices: [], assets: [] })
    })
    expect(await screen.findByText('Second document page')).toBeInTheDocument()
    await act(async () => {
      first.resolve({ pages: [fakePage('First document page')], notices: [], assets: [] })
    })
    await waitFor(() => expect(screen.queryByText('First document page')).not.toBeInTheDocument())
    expect(screen.getByText('Second document page')).toBeInTheDocument()
  })
})

describe('OpendocViewer reference drawing', () => {
  it('draws single-spaced text on the reference baseline', async () => {
    const span = await renderFragment({ text: 'Single spaced' })
    expect(parseFloat(span.style.top)).toBeCloseTo(100, 2)
  })

  it('draws expanded line spacing text on the reference baseline', async () => {
    const span = await renderFragment({ text: 'Expanded spacing', lineHeightPt: 20.1 })
    expect(parseFloat(span.style.top)).toBeCloseTo(97.125, 2)
  })

  it('draws raised and lowered runs at the baseline positions the reference uses', async () => {
    const raised = await renderFragment({
      text: 'Raised run',
      lineHeightPt: 14.35,
      normalLineHeightPt: 8.35,
      fontAscentPt: 6.22,
      fontSizePt: 6.4,
      baselineShiftPt: -4,
    })
    expect(parseFloat(raised.style.top)).toBeCloseTo(97.48, 2)
    cleanup()
    const lowered = await renderFragment({
      text: 'Lowered run',
      lineHeightPt: 14.35,
      normalLineHeightPt: 8.35,
      fontAscentPt: 6.22,
      fontSizePt: 6.4,
      baselineShiftPt: 2,
    })
    expect(parseFloat(lowered.style.top)).toBeCloseTo(103.48, 2)
  })

  it('draws mixed text and inline picture lines on the reference baseline', async () => {
    const span = await renderFragment({
      text: 'Beside picture',
      topPt: 94.35,
      lineHeightPt: 119.6,
      baselinePt: 105.05,
    })
    expect(parseFloat(span.style.top)).toBeCloseTo(41.725, 2)
  })

  it('draws an inline picture above an anchored behind-text picture', async () => {
    const page = await renderStackingPage()
    const behind = page.querySelector<HTMLImageElement>('img[alt="Anchored behind"]')!
    const inline = page.querySelector<HTMLImageElement>('img[alt="Inline picture"]')!
    const children = Array.from(page.children)
    expect(children.indexOf(behind)).toBeLessThan(children.indexOf(inline))
  })

  it('keeps anchored behind-text pictures below text and inline pictures', async () => {
    const page = await renderStackingPage()
    const behind = page.querySelector<HTMLImageElement>('img[alt="Anchored behind"]')!
    const inline = page.querySelector<HTMLImageElement>('img[alt="Inline picture"]')!
    const span = screen.getByText('Overlap text')
    expect(behind).not.toBeNull()
    expect(inline).not.toBeNull()
    const children = Array.from(page.children)
    expect(children.indexOf(behind)).toBeLessThan(children.indexOf(span))
    expect(children.indexOf(behind)).toBeLessThan(children.indexOf(inline))
  })

  it('draws anchored in-front pictures above text and inline pictures', async () => {
    const page = await renderStackingPage()
    const inline = page.querySelector<HTMLImageElement>('img[alt="Inline picture"]')!
    const front = page.querySelector<HTMLImageElement>('img[alt="Anchored front"]')!
    const span = screen.getByText('Overlap text')
    const children = Array.from(page.children)
    expect(children.indexOf(front)).toBeGreaterThan(children.indexOf(span))
    expect(children.indexOf(front)).toBeGreaterThan(children.indexOf(inline))
  })
})

describe('OpendocViewer sections', () => {
  it('draws each section with its own page size, margins and headers', async () => {
    const file = fileFrom(loadFixture('sections.docx'), 'sections.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Section one page one.')).toBeInTheDocument()
    const pages = document.querySelectorAll<HTMLElement>('[data-page]')
    expect(pages).toHaveLength(5)
    expect(pages[0].style.width).toBe('595.3pt')
    expect(pages[0].style.height).toBe('841.9pt')
    expect(pages[2].style.width).toBe('841.9pt')
    expect(pages[2].style.height).toBe('595.3pt')
    expect(screen.getByText('Section one header')).toBeInTheDocument()
    expect(screen.getByText('Section two first header')).toBeInTheDocument()
    expect(screen.getByText('Section two default header')).toBeInTheDocument()
    expect(screen.getByText('Section two default footer - Page 5 of 5')).toBeInTheDocument()
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws even-page section breaks without a skipped-content notice', async () => {
    const bytes = buildDocx({
      body: '',
      sections: [
        { blocks: textParagraph('First section'), breakType: 'evenPage' },
        { blocks: textParagraph('Second section') },
      ],
    })
    render(<OpendocViewer file={fileFrom(bytes, 'sections-break.docx')} fonts={testFonts()} />)
    expect(await screen.findByText('First section')).toBeInTheDocument()
    expect(screen.getByText('Second section')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(2)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })
})

describe('OpendocViewer anchored images', () => {
  it('draws a behind-text image behind the text', async () => {
    const file = fileFrom(loadFixture('anchored-images.docx'), 'anchored-images.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Text over the anchored logo.')).toBeInTheDocument()
    const page = document.querySelector<HTMLElement>('[data-page="1"]')!
    const children = Array.from(page.children)
    const behind = page.querySelector<HTMLImageElement>('img[alt="Background logo"]')!
    const spans = Array.from(page.querySelectorAll('span'))
    expect(behind).not.toBeNull()
    expect(children.indexOf(behind)).toBeLessThan(children.indexOf(spans[0]))
    expect(behind.style.left).toBe('72pt')
    expect(behind.style.top).toBe('72pt')
    expect(behind.style.width).toBe('180pt')
    expect(behind.style.height).toBe('90pt')
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws an in-front image above the text', async () => {
    const file = fileFrom(loadFixture('anchored-images.docx'), 'anchored-images.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Text over the anchored logo.')).toBeInTheDocument()
    const page = document.querySelector<HTMLElement>('[data-page="1"]')!
    const children = Array.from(page.children)
    const front = page.querySelector<HTMLImageElement>('img[alt="Front badge"]')!
    const spans = Array.from(page.querySelectorAll('span'))
    expect(front).not.toBeNull()
    expect(children.indexOf(front)).toBeGreaterThan(children.indexOf(spans[spans.length - 1]))
    expect(front.style.left).toBe('379.3pt')
    expect(front.style.top).toBe('100pt')
    expect(front.style.width).toBe('144pt')
    expect(front.style.height).toBe('48pt')
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws top-and-bottom wrapped text and its image with no skipped notice', async () => {
    const file = fileFrom(loadFixture('top-bottom-wrap.docx'), 'top-bottom-wrap.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByAltText('Wrapped banner')).toBeInTheDocument()
    expect(screen.getByText('Following paragraph below the wrapped image.')).toBeInTheDocument()
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
    const image = screen.getByAltText<HTMLImageElement>('Wrapped banner')
    expect(image.style.left).toBe('207.65pt')
    expect(image.style.top).toBe('150pt')
    expect(image.style.width).toBe('180pt')
    expect(image.style.height).toBe('54pt')
  })

  it('draws square-wrapped text and images with no skipped notice', async () => {
    const file = fileFrom(loadFixture('square-wrap.docx'), 'square-wrap.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByAltText('Right wrapped picture')).toBeInTheDocument()
    expect(
      await screen.findByText('Third page keeps normal width beside the earlier picture.'),
    ).toBeInTheDocument()
    expect(document.querySelectorAll<HTMLElement>('[data-page]')).toHaveLength(3)
    const right = screen.getByAltText<HTMLImageElement>('Right wrapped picture')
    const left = screen.getByAltText<HTMLImageElement>('Left wrapped picture')
    expect(right.style.left).toBe('343.3pt')
    expect(right.style.top).toBe('150pt')
    expect(left.style.left).toBe('72pt')
    expect(left.style.top).toBe('150pt')
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws mid-column wrapped text on both sides of the pictures with no skipped notice', async () => {
    const file = fileFrom(loadFixture('mid-column-wrap.docx'), 'mid-column-wrap.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByAltText('Mid column picture')).toBeInTheDocument()
    expect(await screen.findByAltText('Justified picture')).toBeInTheDocument()
    expect(await screen.findByText(/Justify115/)).toBeInTheDocument()
    expect(document.querySelectorAll<HTMLElement>('[data-page]')).toHaveLength(4)
    expect(document.querySelectorAll('[data-page] img')).toHaveLength(4)
    expect(screen.getByText('Follow1 Follow2 Follow3')).toBeInTheDocument()
    const rightSegment = screen.getByText('Follow4 Follow5 Follow6')
    const left = screen.getByText('Follow1 Follow2 Follow3')
    expect(left.style.left).toBe('72pt')
    expect(parseFloat(rightSegment.style.left)).toBeCloseTo(405.65, 1)
    expect(left.style.top).toBe(rightSegment.style.top)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws a one-sided square-wrapped picture at a margin edge and moves text below it', async () => {
    const bytes = buildDocx({
      body: `<w:p>${anchoredPictureXml('rId5', {
        wrap: 'square',
        hRelative: 'margin',
        hAlign: 'left',
        vRelative: 'page',
        vOffset: 914400,
        squareWrapText: 'left',
      })}${textRun('One-sided square text')}</w:p>`,
      images: [{ id: 'rId5', bytes: pngStub() }],
    })
    render(<OpendocViewer file={fileFrom(bytes, 'square-one-sided.docx')} fonts={testFonts()} />)
    expect(await screen.findByText('One-sided square text')).toBeInTheDocument()
    expect(document.querySelector('img')).not.toBeNull()
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws one-sided wrapped text beside a picture and its image', async () => {
    const bytes = buildDocx({
      body: `<w:p>${anchoredPictureXml('rId5', {
        wrap: 'square',
        hRelative: 'margin',
        hAlign: 'left',
        vRelative: 'page',
        vOffset: 914400,
        squareWrapText: 'right',
      })}${textRun('Wrapped text')}</w:p>`,
      images: [{ id: 'rId5', bytes: pngStub() }],
    })
    render(<OpendocViewer file={fileFrom(bytes, 'wrapped-anchor.docx')} fonts={testFonts()} />)
    expect(await screen.findByText('Wrapped text')).toBeInTheDocument()
    expect(document.querySelector('img')).not.toBeNull()
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })
})

describe('OpendocViewer legacy .doc', () => {
  it('draws the pages of a supported legacy Word document', async () => {
    const file = fileFrom(loadFixture('legacy-basic.doc'), 'legacy-basic.doc')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(
      await screen.findByText(/Legacy paragraph one carries ordinary text/),
    ).toBeInTheDocument()
    expect(
      await screen.findByText('Page break before starts this paragraph on a new page.'),
    ).toBeInTheDocument()
    expect(document.querySelectorAll<HTMLElement>('[data-page]')).toHaveLength(4)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws a supported legacy table with no skipped notice', async () => {
    const file = fileFrom(loadFixture('legacy-table.doc'), 'legacy-table.doc')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before the legacy table.')).toBeInTheDocument()
    expect(screen.getByText('its narrower column.')).toBeInTheDocument()
    expect(screen.getByText('After the legacy table.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('renders legacy table cell properties with no skipped notice', async () => {
    const file = fileFrom(loadFixture('legacy-table-properties.doc'), 'legacy-table-properties.doc')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Legacy formatted table follows.')).toBeInTheDocument()
    expect(screen.getAllByText('Item')).toHaveLength(2)
    expect(screen.getByText('Stock note: deliveries')).toBeInTheDocument()
    expect(screen.getByText('arrive on Tuesday.')).toBeInTheDocument()
    expect(screen.getByText('Top aligned')).toBeInTheDocument()
    expect(screen.getByText('Default top')).toBeInTheDocument()
    expect(screen.getByText('Centred')).toBeInTheDocument()
    expect(screen.getByText('Bottom aligned')).toBeInTheDocument()
    expect(screen.getByText('Subtotal for the spring order')).toBeInTheDocument()
    expect(screen.getByText('389.05')).toBeInTheDocument()
    expect(screen.getByText('After the formatted table.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(2)
    const firstPage = document.querySelector('[data-page="1"]')!
    expect(firstPage.querySelectorAll('rect[fill="#d9e2f3"]')).toHaveLength(4)
    expect(firstPage.querySelector('rect[fill="#fff2cc"]')).not.toBeNull()
    expect(firstPage.querySelectorAll('line[stroke="#404040"]').length).toBeGreaterThan(0)
    expect(firstPage.querySelectorAll('line[stroke="#808080"]').length).toBeGreaterThan(0)
    const secondPage = document.querySelector('[data-page="2"]')!
    expect(secondPage.querySelectorAll('rect[fill="#d9e2f3"]')).toHaveLength(4)
    expect(secondPage.querySelectorAll('rect[fill="#f2f2f2"]')).toHaveLength(2)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws legacy bullet and decimal list markers with no skipped notice', async () => {
    const file = fileFrom(loadFixture('legacy-lists.doc'), 'legacy-lists.doc')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('First bullet')).toBeInTheDocument()
    expect(screen.getAllByText('\u2022')).toHaveLength(3)
    expect(screen.getByText('2.')).toBeInTheDocument()
    expect(screen.getByText('3.')).toBeInTheDocument()
    expect(screen.getByText('4.')).toBeInTheDocument()
    expect(screen.getByText('After the legacy lists.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws legacy multi-level and Roman list markers with no skipped notice', async () => {
    const file = fileFrom(loadFixture('legacy-list-levels.doc'), 'legacy-list-levels.doc')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Subsub one')).toBeInTheDocument()
    expect(screen.getByText('1.a.')).toBeInTheDocument()
    expect(screen.getByText('1.a.i.')).toBeInTheDocument()
    expect(screen.getByText('2.a.')).toBeInTheDocument()
    expect(screen.getByText('IV.')).toBeInTheDocument()
    expect(screen.getByText('A)')).toBeInTheDocument()
    expect(screen.getByText('After the lists.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported legacy list suffixes without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('legacy-list-labels.doc'), 'legacy-list-labels.doc')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('a. Space suffix item')).toBeInTheDocument()
    expect(screen.getByText('b.aNothing suffix item')).toBeInTheDocument()
    expect(screen.getByText('starts at the stored list text indent.')).toBeInTheDocument()
    expect(screen.getByText('line starts at the stored list text indent.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported legacy legal numbering without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('legacy-list-labels.doc'), 'legacy-list-labels.doc')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Legal nested one')).toBeInTheDocument()
    expect(screen.getByText('1.1.')).toBeInTheDocument()
    expect(screen.getByText('1.2.')).toBeInTheDocument()
    expect(screen.getByText('2.1.')).toBeInTheDocument()
    expect(screen.getByText('Legal nested under second')).toBeInTheDocument()
    expect(screen.getByText('Letter outer second')).toBeInTheDocument()
    expect(screen.getByText('b.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported legacy ordinal and text list markers without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('legacy-list-text-formats.doc'),
      'legacy-list-text-formats.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('1st First ordinal item')).toBeInTheDocument()
    expect(screen.getByText('21st Twenty-first ordinal item')).toBeInTheDocument()
    expect(screen.getByText('One thousand One thousand item')).toBeInTheDocument()
    expect(screen.getByText('Twenty-first Twenty-first word item')).toBeInTheDocument()
    expect(screen.getByText('One thousandth One thousandth word item')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(2)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('renders legacy inline pictures with surrounding text and no skipped notice', async () => {
    const file = fileFrom(loadFixture('legacy-pictures.doc'), 'legacy-pictures.doc')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('After the pictures.')).toBeInTheDocument()
    expect(screen.getByText('Legacy figures follow.')).toBeInTheDocument()
    expect(screen.getByText(/right of the picture/)).toBeInTheDocument()
    expect(screen.getByText(/after the photo/)).toBeInTheDocument()
    const pictures = document.querySelectorAll<HTMLImageElement>('[data-page="1"] img')
    expect(pictures).toHaveLength(3)
    expect(Array.from(pictures, (picture) => picture.style.width)).toEqual([
      '108pt',
      '36pt',
      '72pt',
    ])
    expect(Array.from(pictures, (picture) => picture.style.height)).toEqual([
      '54pt',
      '18pt',
      '36pt',
    ])
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported legacy inline picture crops without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('legacy-inline-picture-cropping.doc'),
      'legacy-inline-picture-cropping.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('After cropped pictures.')).toBeInTheDocument()
    expect(screen.getByText('Before cropped pictures.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    const pictures = document.querySelectorAll<HTMLImageElement>('[data-page="1"] img')
    expect(pictures).toHaveLength(3)
    expect(Array.from(pictures, (picture) => picture.style.width)).toEqual([
      '216pt',
      '108pt',
      '144pt',
    ])
    expect(Array.from(pictures, (picture) => picture.style.height)).toEqual([
      '54pt',
      '108pt',
      '72pt',
    ])
    expect(Array.from(pictures, (picture) => picture.style.clipPath)).toEqual([
      'inset(0% 25%)',
      'inset(25% 0%)',
      'inset(25%)',
    ])
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported legacy inline rotated pictures without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('legacy-inline-picture-rotation.doc'),
      'legacy-inline-picture-rotation.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('After inline rotated pictures.')).toBeInTheDocument()
    expect(screen.getByText('Before inline rotated pictures.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    const pictures = document.querySelectorAll<HTMLImageElement>('[data-page] img')
    expect(pictures).toHaveLength(4)
    expect(Array.from(pictures, (picture) => picture.style.transform)).toEqual(['', '', '', ''])
    expect(Array.from(pictures, (picture) => parseFloat(picture.style.width))).toEqual([
      54.05, 108.05, 114.6, 54.05,
    ])
    expect(Array.from(pictures, (picture) => parseFloat(picture.style.height))).toEqual([
      108.05, 54.05, 114.6, 108.05,
    ])
    expect(parseFloat(pictures[0].style.left)).toBeCloseTo(138.99, 1)
    expect(parseFloat(pictures[0].style.top)).toBeCloseTo(105.05, 1)
    expect(parseFloat(pictures[3].style.left)).toBeCloseTo(90, 0)
    expect(parseFloat(pictures[3].style.top)).toBeCloseTo(429.7, 1)
    expect(screen.getByText('Before 180:')).toBeInTheDocument()
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported cropped rotated legacy inline pictures without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('legacy-inline-picture-crop-rotation.doc'),
      'legacy-inline-picture-crop-rotation.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('After inline cropped rotated pictures.')).toBeInTheDocument()
    expect(screen.getByText('Before inline cropped rotated pictures.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    const pictures = document.querySelectorAll<HTMLImageElement>('[data-page] img')
    expect(pictures).toHaveLength(4)
    expect(Array.from(pictures, (picture) => picture.style.transform)).toEqual(['', '', '', ''])
    expect(Array.from(pictures, (picture) => picture.style.width)).toEqual([
      '108.25pt',
      '229.55pt',
      '108.05pt',
      '54.05pt',
    ])
    expect(Array.from(pictures, (picture) => picture.style.height)).toEqual([
      '108.05pt',
      '229.55pt',
      '108.25pt',
      '144.15pt',
    ])
    for (const picture of pictures) {
      expect(picture.style.clipPath).toContain('25.0381')
      expect(picture.style.transformOrigin).toBe('')
    }
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported rotated legacy header and footer pictures without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('legacy-header-footer-rotated-pictures.doc'),
      'legacy-header-footer-rotated-pictures.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(
      await screen.findByText('Second page repeats rotated header and footer pictures.'),
    ).toBeInTheDocument()
    expect(screen.getAllByText(/Header before/)).toHaveLength(2)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(2)
    const pictures = document.querySelectorAll<HTMLImageElement>('[data-page] img')
    expect(pictures).toHaveLength(4)
    expect(Array.from(pictures, (picture) => picture.style.transform)).toEqual(['', '', '', ''])
    expect(Array.from(pictures, (picture) => picture.style.clipPath)).toEqual([
      'inset(0% 0% 0% 25.029%)',
      '',
      'inset(0% 0% 0% 25.029%)',
      '',
    ])
    expect(Array.from(pictures, (picture) => parseFloat(picture.style.width))).toEqual([
      36.1, 36.05, 36.1, 36.05,
    ])
    expect(Array.from(pictures, (picture) => parseFloat(picture.style.height))).toEqual([
      54.05, 72.05, 54.05, 72.05,
    ])
    for (const picture of pictures) expect(picture.style.transformOrigin).toBe('')
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported legacy anchored picture rotations without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('legacy-anchored-picture-rotation.doc'),
      'legacy-anchored-picture-rotation.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('After rotated anchored pictures.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    const pictures = document.querySelectorAll<HTMLImageElement>('[data-page] img')
    expect(pictures).toHaveLength(3)
    expect(Array.from(pictures, (picture) => parseFloat(picture.style.width))).toEqual([
      54.05, 108.05, 114.6,
    ])
    expect(Array.from(pictures, (picture) => parseFloat(picture.style.height))).toEqual([
      108.05, 54.05, 114.6,
    ])
    expect(Array.from(pictures, (picture) => picture.style.transform)).toEqual(['', '', ''])
    expect(parseFloat(pictures[0].style.left)).toBeCloseTo(99, 0)
    expect(parseFloat(pictures[0].style.top)).toBeCloseTo(45, 0)
    expect(parseFloat(pictures[1].style.left)).toBeCloseTo(415.25, 1)
    expect(parseFloat(pictures[1].style.top)).toBeCloseTo(100, 0)
    expect(parseFloat(pictures[2].style.left)).toBeCloseTo(196.725, 1)
    expect(parseFloat(pictures[2].style.top)).toBeCloseTo(219.725, 1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported wrapped rotated legacy anchored pictures without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('legacy-anchored-picture-wrapped-rotation.doc'),
      'legacy-anchored-picture-wrapped-rotation.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('After rotated top and bottom wrap.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(3)
    const pictures = document.querySelectorAll<HTMLImageElement>('[data-page] img')
    expect(pictures).toHaveLength(3)
    expect(Array.from(pictures, (picture) => picture.style.transform)).toEqual(['', '', ''])
    expect(Array.from(pictures, (picture) => parseFloat(picture.style.width))).toEqual([
      54.05, 114.6, 54.05,
    ])
    expect(Array.from(pictures, (picture) => parseFloat(picture.style.height))).toEqual([
      108.05, 114.6, 108.05,
    ])
    expect(parseFloat(pictures[0].style.left)).toBeCloseTo(72, 0)
    expect(parseFloat(pictures[0].style.top)).toBeCloseTo(81, 0)
    expect(parseFloat(pictures[2].style.left)).toBeCloseTo(72, 0)
    expect(parseFloat(pictures[2].style.top)).toBeCloseTo(135, 0)
    expect(screen.getAllByText(/Word1 sample text fills the line beside/)).toHaveLength(3)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported cropped rotated legacy anchored pictures without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('legacy-anchored-picture-crop-rotation.doc'),
      'legacy-anchored-picture-crop-rotation.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(
      await screen.findByText('Following paragraph after top and bottom cropped rotation.'),
    ).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(3)
    const pictures = document.querySelectorAll<HTMLImageElement>('[data-page] img')
    expect(pictures).toHaveLength(4)
    expect(Array.from(pictures, (picture) => picture.style.transform)).toEqual(['', '', '', ''])
    for (const picture of pictures) {
      expect(picture.style.clipPath).toContain('25.0381')
      expect(picture.style.transformOrigin).toBe('')
    }
    expect(Array.from(pictures, (picture) => parseFloat(picture.style.width))).toEqual([
      108.25, 229.55, 72.1, 108.25,
    ])
    expect(Array.from(pictures, (picture) => parseFloat(picture.style.height))).toEqual([
      108.05, 229.55, 108.05, 216.45,
    ])
    expect(parseFloat(pictures[0].style.left)).toBeCloseTo(44.9, 1)
    expect(parseFloat(pictures[0].style.top)).toBeCloseTo(45, 0)
    expect(parseFloat(pictures[2].style.left)).toBeCloseTo(53.95, 1)
    expect(parseFloat(pictures[2].style.top)).toBeCloseTo(81, 0)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported legacy anchored picture crops without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('legacy-anchored-picture-cropping.doc'),
      'legacy-anchored-picture-cropping.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(
      await screen.findByText('Following paragraph after wrapped cropped anchor.'),
    ).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(2)
    const pictures = document.querySelectorAll<HTMLImageElement>('[data-page] img')
    expect(pictures).toHaveLength(3)
    expect(Array.from(pictures, (picture) => picture.style.width)).toEqual([
      '216pt',
      '108pt',
      '216pt',
    ])
    expect(Array.from(pictures, (picture) => picture.style.height)).toEqual([
      '54pt',
      '108pt',
      '108pt',
    ])
    expect(Array.from(pictures, (picture) => picture.style.clipPath)).toEqual([
      'inset(0% 25%)',
      'inset(25% 0%)',
      'inset(25%)',
    ])
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('renders legacy anchored pictures behind and in front of text with no skipped notice', async () => {
    const file = fileFrom(
      loadFixture('legacy-anchored-pictures.doc'),
      'legacy-anchored-pictures.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(
      await screen.findByText('Legacy anchored logo sits behind this text.'),
    ).toBeInTheDocument()
    expect(
      screen.getByText(
        'A legacy badge overlaps this paragraph text on the right side of the page.',
      ),
    ).toBeInTheDocument()
    expect(screen.getByText('After the anchored pictures.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    const pictures = document.querySelectorAll<HTMLImageElement>('[data-page="1"] img')
    expect(pictures).toHaveLength(2)
    expect(Array.from(pictures, (picture) => picture.style.left)).toEqual(['72pt', '379.3pt'])
    expect(Array.from(pictures, (picture) => picture.style.top)).toEqual(['72pt', '100pt'])
    expect(Array.from(pictures, (picture) => picture.style.width)).toEqual(['180pt', '144pt'])
    expect(Array.from(pictures, (picture) => picture.style.height)).toEqual(['90pt', '48pt'])
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported legacy header and footer pictures without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('legacy-header-footer-pictures.doc'),
      'legacy-header-footer-pictures.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(
      await screen.findByText('First page with the legacy header logo and footer badge.'),
    ).toBeInTheDocument()
    expect(
      screen.getByText('Second page repeats the legacy header logo and footer badge.'),
    ).toBeInTheDocument()
    expect(screen.getAllByText('Legacy header text')).toHaveLength(2)
    expect(screen.getByText('Footer note - Page 1 of 2')).toBeInTheDocument()
    expect(screen.getByText('Footer note - Page 2 of 2')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(2)
    for (const pageNumber of [1, 2]) {
      const pictures = document.querySelectorAll<HTMLImageElement>(
        `[data-page="${pageNumber}"] img`,
      )
      expect(pictures).toHaveLength(2)
      expect(Array.from(pictures, (picture) => picture.style.width)).toEqual(['54pt', '72pt'])
      expect(Array.from(pictures, (picture) => picture.style.height)).toEqual(['27pt', '36pt'])
    }
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported legacy header and footer pictures without a skipped-content notice around wrapped pictures', async () => {
    const file = fileFrom(
      loadFixture('legacy-header-footer-wrapped-pictures.doc'),
      'legacy-header-footer-wrapped-pictures.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(
      await screen.findByText('First page with wrapped header and footer pictures.'),
    ).toBeInTheDocument()
    expect(
      screen.getByText('Second page repeats wrapped header and footer pictures.'),
    ).toBeInTheDocument()
    expect(screen.getByText('Wrapped header text - Page 1')).toBeInTheDocument()
    expect(screen.getByText('Wrapped header text - Page 2')).toBeInTheDocument()
    expect(screen.getByText('Wrapped footer note - Page 1 of 2')).toBeInTheDocument()
    expect(screen.getByText('Wrapped footer note - Page 2 of 2')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(2)
    for (const pageNumber of [1, 2]) {
      const pictures = document.querySelectorAll<HTMLImageElement>(
        `[data-page="${pageNumber}"] img`,
      )
      expect(pictures).toHaveLength(4)
      expect(Array.from(pictures, (picture) => picture.style.width)).toEqual([
        '72pt',
        '72pt',
        '72pt',
        '54pt',
      ])
      expect(Array.from(pictures, (picture) => picture.style.height)).toEqual([
        '36pt',
        '36pt',
        '36pt',
        '27pt',
      ])
    }
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported legacy header and footer lists without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('legacy-header-footer-lists.doc'),
      'legacy-header-footer-lists.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('First page with header and footer lists.')).toBeInTheDocument()
    expect(screen.getByText('Second page repeats header and footer lists.')).toBeInTheDocument()
    expect(screen.getAllByText('•Header bullet one')).toHaveLength(2)
    expect(screen.getAllByText('•Header bullet two')).toHaveLength(2)
    expect(screen.getAllByText('4.')).toHaveLength(2)
    expect(screen.getAllByText('5.')).toHaveLength(2)
    expect(screen.getAllByText('Header number four')).toHaveLength(2)
    expect(screen.getAllByText('b. Footer letter b')).toHaveLength(2)
    expect(screen.getAllByText('c. Footer letter c')).toHaveLength(2)
    expect(screen.getByText('Footer list note - Page 1 of 2')).toBeInTheDocument()
    expect(screen.getByText('Footer list note - Page 2 of 2')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(2)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported legacy page number restarts without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('legacy-page-number-restarts.doc'),
      'legacy-page-number-restarts.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Restart section one page.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(4)
    expect(screen.getAllByText('Odd restart header')).toHaveLength(3)
    expect(screen.getByText('Even restart header')).toBeInTheDocument()
    expect(screen.getByText('Restart section two page one.')).toBeInTheDocument()
    expect(screen.getByText('Restart section two page two.')).toBeInTheDocument()
    expect(screen.getByText('Restart section three page.')).toBeInTheDocument()
    expect(screen.getByText('Restart footer - Page 1')).toBeInTheDocument()
    expect(screen.getByText('Restart footer - Page 5')).toBeInTheDocument()
    expect(screen.getByText('Even restart footer - Page 6')).toBeInTheDocument()
    expect(screen.getByText('Restart footer - Page 7')).toBeInTheDocument()
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported legacy page number formats without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('legacy-page-number-formats.doc'),
      'legacy-page-number-formats.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Decimal page.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(5)
    expect(screen.getByText('Upper Roman page.')).toBeInTheDocument()
    expect(screen.getByText('Lower Roman page.')).toBeInTheDocument()
    expect(screen.getByText('Upper Letter page.')).toBeInTheDocument()
    expect(screen.getByText('Lower Letter page.')).toBeInTheDocument()
    expect(screen.getByText('Formatted footer - Page 1 of 5')).toBeInTheDocument()
    expect(screen.getByText('Formatted footer - Page II of 5')).toBeInTheDocument()
    expect(screen.getByText('Formatted footer - Page iii of 5')).toBeInTheDocument()
    expect(screen.getByText('Formatted footer - Page D of 5')).toBeInTheDocument()
    expect(screen.getByText('Formatted footer - Page e of 5')).toBeInTheDocument()
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported legacy table row and alignment forms without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('legacy-table-row-layout.doc'), 'legacy-table-row-layout.doc')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('After left table.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(4)
    expect(screen.getAllByText('Centered header A')).toHaveLength(4)
    expect(screen.getAllByText('Centered header B')).toHaveLength(4)
    expect(screen.getByText('Split cell line 2.')).toBeInTheDocument()
    expect(screen.getByText('Split cell line 3.')).toBeInTheDocument()
    expect(screen.getByText('Split cell line 56.')).toBeInTheDocument()
    expect(screen.getByText('Whole cell line 1.')).toBeInTheDocument()
    expect(screen.getByText('Right A')).toBeInTheDocument()
    expect(screen.getByText('Left A')).toBeInTheDocument()
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported legacy vertically merged split rows without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('legacy-table-merge-split.doc'),
      'legacy-table-merge-split.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('After merge table.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(3)
    expect(screen.getByText('Merged top')).toBeInTheDocument()
    expect(screen.getByText('Split line 27.')).toBeInTheDocument()
    expect(screen.getByText('Split line 28.')).toBeInTheDocument()
    expect(screen.getByText('Split line 55.')).toBeInTheDocument()
    expect(screen.getByText('Split line 56.')).toBeInTheDocument()
    expect(screen.getByText('Second right')).toBeInTheDocument()
    expect(screen.getByText('After merge left')).toBeInTheDocument()
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported legacy named character styles without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('legacy-character-styles.doc'), 'legacy-character-styles.doc')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('After styled character runs.')).toBeInTheDocument()
    const strong = screen.getByText('Strong style text') as HTMLElement
    expect(strong.style.color).toBe('rgb(192, 0, 0)')
    expect(strong.style.fontWeight).toBe('700')
    const emphasis = screen.getByText(
      'Emphasis inherits bold colour and adds italic',
    ) as HTMLElement
    expect(emphasis.style.color).toBe('rgb(192, 0, 0)')
    expect(emphasis.style.fontWeight).toBe('700')
    expect(emphasis.style.fontStyle).toBe('italic')
    const direct = screen.getByText('direct blue regular override') as HTMLElement
    expect(direct.style.color).toBe('rgb(0, 0, 255)')
    expect(direct.style.fontWeight).toBe('400')
    const tableStrong = screen.getByText('Strong table cell') as HTMLElement
    expect(tableStrong.style.color).toBe('rgb(192, 0, 0)')
    expect(tableStrong.style.fontWeight).toBe('700')
    const tableEmphasis = screen.getByText('Emphasis table cell') as HTMLElement
    expect(tableEmphasis.style.color).toBe('rgb(192, 0, 0)')
    expect(tableEmphasis.style.fontWeight).toBe('700')
    expect(tableEmphasis.style.fontStyle).toBe('italic')
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported legacy decimal tab stops without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('legacy-decimal-tabs.doc'), 'legacy-decimal-tabs.doc')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('After decimal tabs.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    const decimal = screen.getByText('123.45 tail') as HTMLElement
    expect(parseFloat(decimal.style.left)).toBeCloseTo(217.4, 0)
    const whole = screen.getByText('42') as HTMLElement
    expect(parseFloat(whole.style.left)).toBeCloseTo(222.95, 0)
    const right = screen.getByText('right end') as HTMLElement
    expect(parseFloat(right.style.left)).toBeCloseTo(337.6, 0)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('renders a legacy top-and-bottom wrapped picture with moved text and no skipped notice', async () => {
    const file = fileFrom(loadFixture('legacy-top-bottom-wrap.doc'), 'legacy-top-bottom-wrap.doc')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(
      await screen.findByText('Following paragraph below the wrapped image.'),
    ).toBeInTheDocument()
    expect(screen.getByText('Second page starts normally.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(2)
    const pictures = document.querySelectorAll<HTMLImageElement>('[data-page="1"] img')
    expect(pictures).toHaveLength(1)
    expect(pictures[0].style.left).toBe('207.65pt')
    expect(pictures[0].style.top).toBe('150pt')
    expect(pictures[0].style.width).toBe('180pt')
    expect(pictures[0].style.height).toBe('54pt')
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('renders legacy coloured text runs with stored colours and no skipped notice', async () => {
    const file = fileFrom(loadFixture('legacy-text-colours.doc'), 'legacy-text-colours.doc')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('After the coloured text.')).toBeInTheDocument()
    expect(screen.getByText('Legacy run colours follow.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    const red = screen.getByText('red alert') as HTMLElement
    const green = screen.getByText('green note') as HTMLElement
    const bold = screen.getByText('Bold orange') as HTMLElement
    const teal = screen.getByText('larger teal') as HTMLElement
    expect(red.style.color).toBe('rgb(255, 0, 0)')
    expect(green.style.color).toBe('rgb(0, 176, 80)')
    expect(bold.style.color).toBe('rgb(237, 125, 49)')
    expect(bold.style.fontWeight).toBe('700')
    expect(teal.style.color).toBe('rgb(0, 128, 128)')
    expect(teal.style.fontSize).toBe('14pt')
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('renders legacy custom tabbed text at stored positions with no skipped notice', async () => {
    const file = fileFrom(loadFixture('legacy-custom-tabs.doc'), 'legacy-custom-tabs.doc')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before custom tabs.')).toBeInTheDocument()
    expect(screen.getByText('After custom tabs.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    const leftValue = screen.getByText('value starts at the left tab stop.') as HTMLElement
    const centered = screen.getByText('centred label') as HTMLElement
    const rightValue = screen.getByText('right label') as HTMLElement
    const three = screen.getByText('Three') as HTMLElement
    const defaultValue = screen.getByText('default tab value') as HTMLElement
    expect(parseFloat(leftValue.style.left)).toBeCloseTo(234, 2)
    expect(parseFloat(centered.style.left)).toBeCloseTo(348.6335, 1)
    expect(parseFloat(rightValue.style.left)).toBeCloseTo(494.9419, 1)
    expect(parseFloat(three.style.left)).toBeCloseTo(514.0791, 1)
    expect(parseFloat(defaultValue.style.left)).toBeCloseTo(160.866, 2)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported legacy tab leaders without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('legacy-tab-leaders.doc'), 'legacy-tab-leaders.doc')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before tab leaders.')).toBeInTheDocument()
    expect(screen.getByText('After tab leaders.')).toBeInTheDocument()
    expect(screen.getByText(`Dots${'.'.repeat(44)}`)).toBeInTheDocument()
    expect(screen.getByText(`Hyphens${'-'.repeat(67)}`)).toBeInTheDocument()
    expect(screen.getByText(`Underscore${'_'.repeat(24)}`)).toBeInTheDocument()
    expect(screen.getByText('Plain')).toBeInTheDocument()
    expect(screen.getAllByText('value')).toHaveLength(4)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('renders legacy named paragraph styles and direct overrides with no skipped notice', async () => {
    const file = fileFrom(loadFixture('legacy-paragraph-styles.doc'), 'legacy-paragraph-styles.doc')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before styled paragraphs.')).toBeInTheDocument()
    expect(screen.getByText('After styled paragraphs.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    const notice = screen.getByText(
      'Notice style paragraph with stored centre alignment and spacing.',
    ) as HTMLElement
    expect(notice.style.color).toBe('rgb(31, 78, 121)')
    expect(notice.style.fontWeight).toBe('700')
    expect(notice.style.fontSize).toBe('14pt')
    const quote = screen.getByText(
      'Quote style inherits bold colour and size while adding italic, indent',
    ) as HTMLElement
    expect(quote.style.color).toBe('rgb(31, 78, 121)')
    expect(quote.style.fontWeight).toBe('700')
    expect(quote.style.fontStyle).toBe('italic')
    expect(quote.style.fontSize).toBe('14pt')
    const direct = screen.getByText(
      'Direct overrides keep style size but use red regular text',
    ) as HTMLElement
    expect(direct.style.color).toBe('rgb(255, 0, 0)')
    expect(direct.style.fontWeight).toBe('400')
    expect(direct.style.fontSize).toBe('14pt')
    const inherited = screen.getByText('style.') as HTMLElement
    expect(inherited.style.color).toBe('rgb(31, 78, 121)')
    expect(inherited.style.fontWeight).toBe('700')
    expect(inherited.style.fontSize).toBe('14pt')
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('renders legacy tracked insertions and deletions with revision styles', async () => {
    const file = fileFrom(loadFixture('legacy-tracked-changes.doc'), 'legacy-tracked-changes.doc')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before legacy tracked changes.')).toBeInTheDocument()
    expect(screen.getByText('After legacy tracked changes.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    const aliceInsert = screen.getByText('AliceInsert') as HTMLElement
    expect(aliceInsert.style.color).toBe('rgb(6, 70, 162)')
    expect(aliceInsert.style.textDecoration).toContain('underline')
    const aliceDelete = screen.getByText('AliceDelete') as HTMLElement
    expect(aliceDelete.style.color).toBe('rgb(6, 70, 162)')
    expect(aliceDelete.style.textDecoration).toContain('line-through')
    const bobInsert = screen.getByText('BobInsert') as HTMLElement
    expect(bobInsert.style.color).toBe('rgb(87, 157, 28)')
    expect(bobInsert.style.textDecoration).toContain('underline')
    const bobDelete = screen.getByText('BobDelete') as HTMLElement
    expect(bobDelete.style.color).toBe('rgb(87, 157, 28)')
    expect(bobDelete.style.textDecoration).toContain('line-through')
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported legacy body fields without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('legacy-body-fields.doc'), 'legacy-body-fields.doc')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before legacy body fields.')).toBeInTheDocument()
    expect(screen.getByText('After legacy body fields.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    const example = screen.getByText('Example link') as HTMLElement
    expect(example.style.color).toBe('rgb(0, 0, 255)')
    expect(example.style.fontStyle).toBe('italic')
    const quoted = screen.getByText('Quoted body result') as HTMLElement
    expect(quoted.style.textDecoration).toContain('underline')
    expect(screen.queryByText(/FORMULA/)).not.toBeInTheDocument()
    expect(screen.queryByText(/example\.com/)).not.toBeInTheDocument()
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws stored legacy body and header/footer fields for remaining stored-result codes without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('legacy-stored-result-fields.doc'),
      'legacy-stored-result-fields.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Merge and user: Merge value / User value.')).toBeInTheDocument()
    expect(
      screen.getByText('Created and saved: 1/2/2026 3:04:05 AM / 1/2/2026 3:04:05 AM.'),
    ).toBeInTheDocument()
    expect(
      screen.getByText('Variable and object: Variable value / Embed result / Control result.'),
    ).toBeInTheDocument()
    expect(screen.getByText('Footer: Story variable / 1.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(
      screen.queryByText(/DOCVARIABLE|SECTIONPAGES|MERGEFIELD|USERNAME/),
    ).not.toBeInTheDocument()
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws stored reference and link fields in legacy headers and footers without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('legacy-header-footer-reference-fields.doc'),
      'legacy-header-footer-reference-fields.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(
      await screen.findByText('Header: Example link / Reference target text. / 1.'),
    ).toBeInTheDocument()
    expect(screen.getByText('Reference target text.')).toBeInTheDocument()
    expect(screen.getByText('Header and footer reference fields.')).toBeInTheDocument()
    expect(
      screen.getByText('Footer: 1 / Reference target text. / Example link.'),
    ).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/PAGEREF/)).not.toBeInTheDocument()
    expect(screen.queryByText(/example\.com/)).not.toBeInTheDocument()
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws stored legacy body form text fields without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('legacy-body-form-text-fields.doc'),
      'legacy-body-form-text-fields.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Filled form text')).toBeInTheDocument()
    expect(screen.getByText(/Second field:/)).toBeInTheDocument()
    expect((screen.getByText('Filled form text') as HTMLElement).style.fontWeight).toBe('700')
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/FORMTEXT/)).not.toBeInTheDocument()
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws stored legacy body reference fields on each page without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('legacy-body-reference-fields.doc'),
      'legacy-body-reference-fields.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(
      await screen.findByText('Body references: Reference target text. / 1.'),
    ).toBeInTheDocument()
    expect(screen.getByText('Repeated references: Reference target text. / 1.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(2)
    expect(screen.queryByText(/PAGEREF/)).not.toBeInTheDocument()
    expect(screen.queryByText(/Stale reference/)).not.toBeInTheDocument()
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws stored document-information fields in legacy headers and footers without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('legacy-header-footer-document-info-fields.doc'),
      'legacy-header-footer-document-info-fields.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(
      await screen.findByText(
        'Header: Fixture Info Title / legacy-header-footer-document-info-fields.doc.',
      ),
    ).toBeInTheDocument()
    expect(screen.getByText('Header and footer document-information fields.')).toBeInTheDocument()
    expect(
      screen.getByText('Footer info: Fixture Info Subject / Fixture Info Author.'),
    ).toBeInTheDocument()
    expect(
      screen.getByText('Footer details: Fixture Info Editor / Fixture Info Title.'),
    ).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/DOCPROPERTY/)).not.toBeInTheDocument()
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws stored legacy body document-information fields without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('legacy-body-document-info-fields.doc'),
      'legacy-body-document-info-fields.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(
      await screen.findByText('Title and subject: Fixture Info Title / Fixture Info Subject.'),
    ).toBeInTheDocument()
    expect(
      screen.getByText('Author and editor: Fixture Info Author / Fixture Info Editor.'),
    ).toBeInTheDocument()
    expect(
      screen.getByText(
        'File and properties: legacy-body-document-info-fields.doc / Fixture Info Title / Fixture Info Company.',
      ),
    ).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/DOCPROPERTY/)).not.toBeInTheDocument()
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported header and footer pictures without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('header-footer-images.docx'), 'header-footer-images.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('First page body text.')).toBeInTheDocument()
    expect(screen.getByText('Second page body text.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(2)
    for (const pageNumber of [1, 2]) {
      const page = document.querySelector<HTMLElement>(`[data-page="${pageNumber}"]`)!
      expect(page.querySelectorAll('img')).toHaveLength(3)
      expect(page.querySelector('img[alt="Header logo"]')).not.toBeNull()
      expect(page.querySelector('img[alt="Footer logo"]')).not.toBeNull()
      expect(page.querySelector('img[alt="Footer badge"]')).not.toBeNull()
    }
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws .docx list suffixes and legal markers without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('list-labels.docx'), 'list-labels.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('a. Space suffix item')).toBeInTheDocument()
    expect(screen.getByText('b.aNothing suffix item')).toBeInTheDocument()
    expect(screen.getByText('1.1.')).toBeInTheDocument()
    expect(screen.getByText('Legal nested one')).toBeInTheDocument()
    expect(screen.getByText('1.2.')).toBeInTheDocument()
    expect(screen.getByText('Legal nested two')).toBeInTheDocument()
    expect(screen.getByText('2.1.')).toBeInTheDocument()
    expect(screen.getByText('Legal nested under second')).toBeInTheDocument()
    expect(screen.getByText('After label lists.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws tight and through wrapped .docx pictures without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('tight-through-wrap.docx'), 'tight-through-wrap.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText(/^Right1 Right2/)).toBeInTheDocument()
    expect(
      screen.getByText('Right62 Right63 Right64 Right65 Right66 Right67 Right68'),
    ).toBeInTheDocument()
    expect(screen.getByText(/^Left73 Left74/)).toBeInTheDocument()
    expect(
      screen.getByText('Third page keeps normal width beside the earlier picture.'),
    ).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(3)
    const page1 = document.querySelector<HTMLElement>('[data-page="1"]')!
    const page2 = document.querySelector<HTMLElement>('[data-page="2"]')!
    const page3 = document.querySelector<HTMLElement>('[data-page="3"]')!
    expect(page1.querySelector('img[alt="Right tight picture"]')).not.toBeNull()
    expect(page2.querySelector('img[alt="Left through picture"]')).not.toBeNull()
    expect(page3.querySelectorAll('img')).toHaveLength(0)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws split .docx table rows, repeated headers and whole protected rows without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('table-row-splitting.docx'), 'table-row-splitting.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before split table.')).toBeInTheDocument()
    expect(screen.getByText('Split cell line 1.')).toBeInTheDocument()
    expect(screen.getByText('Split B')).toBeInTheDocument()
    expect(screen.getByText('Split cell line 24.')).toBeInTheDocument()
    expect(screen.getByText('Split cell line 25.')).toBeInTheDocument()
    expect(screen.getByText('Split cell line 51.')).toBeInTheDocument()
    expect(screen.getByText('Split cell line 52.')).toBeInTheDocument()
    expect(screen.getByText('Split cell line 56.')).toBeInTheDocument()
    expect(screen.getAllByText('Split header A')).toHaveLength(3)
    expect(screen.getAllByText('Split header B')).toHaveLength(3)
    expect(screen.getByText('Exact short A')).toBeInTheDocument()
    expect(screen.getByText('Exact B')).toBeInTheDocument()
    expect(screen.getByText('Whole cell line 1.')).toBeInTheDocument()
    expect(screen.getByText('Whole B')).toBeInTheDocument()
    expect(screen.getByText('After split table.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(3)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws .docx decimal tabs and stored leaders without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('tab-stops.docx'), 'tab-stops.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Decimal:')).toBeInTheDocument()
    expect(screen.getByText('123.45 tail')).toBeInTheDocument()
    expect(screen.getByText('Whole:')).toBeInTheDocument()
    expect(screen.getByText('42')).toBeInTheDocument()
    expect(screen.getByText(/^Dots\.{10,}$/)).toBeInTheDocument()
    expect(screen.getByText(/^Hyphens-{10,}$/)).toBeInTheDocument()
    expect(screen.getByText(/^Underscore_{10,}$/)).toBeInTheDocument()
    expect(screen.getAllByText('value')).toHaveLength(3)
    expect(screen.getByText('After custom tabs.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('omits supported .docx hidden runs without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('hidden-runs.docx'), 'hidden-runs.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before hidden text.')).toBeInTheDocument()
    expect(screen.getByText('After hidden text.')).toBeInTheDocument()
    const text = document.body.textContent ?? ''
    expect(text).toContain('Body: visible')
    expect(text).toContain('Header: visible')
    expect(text).toContain('Footer: visible')
    expect(text).toContain('Cell: visible')
    expect(text).not.toContain('hidden body words')
    expect(text).not.toContain('hidden cell words')
    expect(text).not.toContain('hidden head words')
    expect(text).not.toContain('hidden foot words')
    expect(
      screen.getByText(
        'Wrapping: visible text continues across enough words to wrap onto a second line at the reference layout',
      ),
    ).toBeInTheDocument()
    expect(screen.getByText('positions and spacing.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx cleared table cell borders without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('cell-border-clearing.docx'), 'cell-border-clearing.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before cell border clearing.')).toBeInTheDocument()
    expect(screen.getByText('After cell border clearing.')).toBeInTheDocument()
    expect(screen.getByText('Cleared A.')).toBeInTheDocument()
    expect(screen.getByText('Cell B.')).toBeInTheDocument()
    expect(screen.getByText('Cleared D.')).toBeInTheDocument()
    const page = document.querySelector('[data-page="1"]')!
    expect(page.querySelectorAll('line[stroke="#ff0000"]')).toHaveLength(28)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx picture flips without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('picture-flips.docx'), 'picture-flips.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before flipped pictures.')).toBeInTheDocument()
    expect(screen.getByText('After flipped pictures.')).toBeInTheDocument()
    const transformOf = (alt: string) =>
      (screen.getByAltText(alt) as HTMLImageElement).style.transform
    expect(transformOf('Header flip vertical')).toBe('scaleY(-1)')
    expect(transformOf('Anchored flip horizontal')).toBe('scaleX(-1)')
    expect(transformOf('Inline flip horizontal')).toBe('scaleX(-1)')
    expect(transformOf('Inline flip vertical')).toBe('scaleY(-1)')
    expect(transformOf('Inline flip both')).toBe('scaleX(-1) scaleY(-1)')
    expect(transformOf('Inline unflipped')).toBe('')
    expect(transformOf('Footer flip horizontal')).toBe('scaleX(-1)')
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx character indent aliases without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('character-indent-aliases.docx'),
      'character-indent-aliases.docx',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before character indent aliases.')).toBeInTheDocument()
    expect(screen.getByText('After character indent aliases.')).toBeInTheDocument()
    const leftOfPrefix = (prefix: string) =>
      parseFloat(
        (
          [...document.querySelectorAll('span')].find((span) =>
            span.textContent?.startsWith(prefix),
          ) as HTMLElement
        ).style.left,
      )
    expect(Math.abs(leftOfPrefix('Start alias ') - 83.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOfPrefix('Start two ') - 94.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOfPrefix('End alias ') - 72.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOfPrefix('End one ') - 72.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOfPrefix('Left control ') - 83.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOfPrefix('Right control ') - 72.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOfPrefix('Start explicit ') - 94.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOfPrefix('End explicit ') - 72.1)).toBeLessThanOrEqual(0.5)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx decimalEnclosedCircle lists without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('list-enclosed-circle-format.docx'),
      'list-enclosed-circle-format.docx',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before enclosed circle lists.')).toBeInTheDocument()
    expect(screen.getByText('After enclosed circle lists.')).toBeInTheDocument()
    const low = screen.getByText('\u2460. Circle item one.') as HTMLElement
    expect(Math.abs(parseFloat(low.style.left) - 90.1)).toBeLessThanOrEqual(0.5)
    expect(screen.getByText('\u2462. Circle item three.')).toBeInTheDocument()
    expect(screen.getByText('\u2472. High item nineteen.')).toBeInTheDocument()
    expect(screen.getByText('\u3251. High item twenty-one.')).toBeInTheDocument()
    expect(screen.getByText('\u3252. High item twenty-two.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx tab stop aliases without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('tab-stop-aliases.docx'), 'tab-stop-aliases.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before tab stop aliases.')).toBeInTheDocument()
    expect(screen.getByText('After tab stop aliases.')).toBeInTheDocument()
    const leftOf = (text: string) => parseFloat((screen.getByText(text) as HTMLElement).style.left)
    expect(Math.abs(leftOf('start value') - 216.0)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOf('end value') - 316.47)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOf('dots') - 216.0)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOf('hyphens') - 322.13)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOf('left value') - 216.0)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOf('right value') - 312.5)).toBeLessThanOrEqual(0.5)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx widow control without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('widow-control.docx'), 'widow-control.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Default spacer 1.')).toBeInTheDocument()
    expect(screen.getByText('Default after target.')).toBeInTheDocument()
    expect(screen.getByText('Off after target.')).toBeInTheDocument()
    expect(screen.getByText('On after target.')).toBeInTheDocument()
    expect(screen.getAllByText(/^Target /)).toHaveLength(3)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(6)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx decimal-zero and none lists without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('list-zero-formats.docx'), 'list-zero-formats.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before zero-format lists.')).toBeInTheDocument()
    expect(screen.getByText('After zero-format lists.')).toBeInTheDocument()
    expect(screen.getByText('01. Zero item one.')).toBeInTheDocument()
    expect(screen.getByText('10. Override ten.')).toBeInTheDocument()
    expect(screen.getByText('. None dot one.')).toBeInTheDocument()
    expect(screen.getByText('None bare two.')).toBeInTheDocument()
    expect(screen.getByText('Note : None label one.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx table border aliases without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('table-border-aliases.docx'), 'table-border-aliases.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before table border aliases.')).toBeInTheDocument()
    expect(screen.getByText('After table border aliases.')).toBeInTheDocument()
    expect(screen.getByText('Alias table A.')).toBeInTheDocument()
    expect(screen.getByText('Alias table B.')).toBeInTheDocument()
    expect(screen.getByText('Combined cell A.')).toBeInTheDocument()
    expect(screen.getByText('Cell D.')).toBeInTheDocument()
    const page = document.querySelector('[data-page="1"]')!
    expect(page.querySelectorAll('line[stroke="#0000ff"]')).toHaveLength(4)
    expect(page.querySelectorAll('line[stroke="#ff8800"]')).toHaveLength(4)
    expect(page.querySelectorAll('line[stroke="#00aa00"]')).toHaveLength(2)
    expect(page.querySelectorAll('line[stroke="#ff0000"]')).toHaveLength(0)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx line-unit paragraph spacing without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('line-unit-spacing.docx'), 'line-unit-spacing.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before line-unit spacing.')).toBeInTheDocument()
    expect(screen.getByText('After line-unit spacing.')).toBeInTheDocument()
    expect(screen.getByText('Cell line one.')).toBeInTheDocument()
    expect(screen.getByText('Footer second.')).toBeInTheDocument()
    const topOf = (text: string) => parseFloat((screen.getByText(text) as HTMLElement).style.top)
    expect(
      Math.abs(topOf('Following after lines 100.') - topOf('After lines 100.') - 25.45),
    ).toBeLessThanOrEqual(0.5)
    expect(
      Math.abs(topOf('Following after lines 200.') - topOf('After lines 200.') - 37.45),
    ).toBeLessThanOrEqual(0.5)
    expect(
      Math.abs(topOf('Explicit before wins.') - topOf('Explicit before 480.') - 37.45),
    ).toBeLessThanOrEqual(0.5)
    expect(
      Math.abs(topOf('Following explicit after.') - topOf('Explicit after wins.') - 37.45),
    ).toBeLessThanOrEqual(0.5)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx character-unit hanging indents without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('character-hanging-indents.docx'),
      'character-hanging-indents.docx',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before character hanging indents.')).toBeInTheDocument()
    expect(screen.getByText('After character hanging indents.')).toBeInTheDocument()
    const leftOfPrefix = (prefix: string) =>
      parseFloat(
        (
          [...document.querySelectorAll('span')].find((span) =>
            span.textContent?.startsWith(prefix),
          ) as HTMLElement
        ).style.left,
      )
    expect(Math.abs(leftOfPrefix('Twip left ') - 72.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOfPrefix('Two chars ') - 72.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOfPrefix('Char base one ') - 83.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOfPrefix('Char base two ') - 83.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOfPrefix('Twip control ') - 90.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOfPrefix('Char twip control ') - 65.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOfPrefix('Cell ') - 88.5)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOfPrefix('Header ') - 83.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOfPrefix('Footer ') - 83.1)).toBeLessThanOrEqual(0.5)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx character scaling without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('run-character-scaling.docx'), 'run-character-scaling.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before character scaling.')).toBeInTheDocument()
    expect(screen.getByText('After character scaling.')).toBeInTheDocument()
    const expanded = screen.getByText('Expanded') as HTMLElement
    expect(expanded.style.transform).toBe('scaleX(2)')
    expect(expanded.style.fontWeight).toBe('700')
    const condensed = screen.getByText('Condensed') as HTMLElement
    expect(condensed.style.transform).toBe('scaleX(0.5)')
    expect(condensed.style.color).toBe('rgb(192, 0, 0)')
    expect((screen.getByText('Scaled head') as HTMLElement).style.transform).toBe('scaleX(1.5)')
    expect((screen.getByText('Scaled cell') as HTMLElement).style.transform).toBe('scaleX(2)')
    expect((screen.getByText('Scaled foot') as HTMLElement).style.transform).toBe('scaleX(0.75)')
    expect((screen.getByText('Before character scaling.') as HTMLElement).style.transform).toBe('')
    expect(screen.getByText('Expanded scaled text wraps across several lines')).toBeInTheDocument()
    expect(screen.getByText('with double horizontal advance on every glyph so')).toBeInTheDocument()
    expect(
      screen.getByText('the line breaks match the reference layout positions'),
    ).toBeInTheDocument()
    expect(screen.getByText('and spacing.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx character spacing without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('run-character-spacing.docx'), 'run-character-spacing.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before character spacing.')).toBeInTheDocument()
    expect(screen.getByText('After character spacing.')).toBeInTheDocument()
    const expanded = screen.getByText('Expanded') as HTMLElement
    expect(expanded.style.letterSpacing).toBe('1pt')
    expect(expanded.style.fontWeight).toBe('700')
    const condensed = screen.getByText('Condensed') as HTMLElement
    expect(condensed.style.letterSpacing).toBe('-0.5pt')
    expect(condensed.style.color).toBe('rgb(192, 0, 0)')
    expect((screen.getByText('Spaced head') as HTMLElement).style.letterSpacing).toBe('1pt')
    expect((screen.getByText('Spaced cell') as HTMLElement).style.letterSpacing).toBe('1pt')
    expect((screen.getByText('Spaced foot') as HTMLElement).style.letterSpacing).toBe('1pt')
    expect(
      screen.getByText(
        'Expanded spaced text wraps across several lines with extra advance between every',
      ),
    ).toBeInTheDocument()
    expect(
      screen.getByText(
        'character so the line breaks match the reference layout positions and spacing.',
      ),
    ).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx styled underlines without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('underline-styles.docx'), 'underline-styles.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before styled underlines.')).toBeInTheDocument()
    expect(screen.getByText('After styled underlines.')).toBeInTheDocument()
    const check = (text: string, style: string) => {
      const element = screen.getByText(text) as HTMLElement
      expect(element.style.textDecoration).toContain('underline')
      expect(element.style.textDecorationStyle).toBe(style)
    }
    check('Dotted', 'dotted')
    check('Dashed', 'dashed')
    check('Wavy', 'wavy')
    check('Heavy dotted', 'dotted')
    check('Bold red', 'dashed')
    check('Wavy cell', 'wavy')
    check('Wavy head', 'wavy')
    check('Dashed foot', 'dashed')
    const bold = screen.getByText('Bold red') as HTMLElement
    expect(bold.style.fontWeight).toBe('700')
    expect(bold.style.color).toBe('rgb(192, 0, 0)')
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx double strike-through without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('double-strikethrough.docx'), 'double-strikethrough.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before strikes.')).toBeInTheDocument()
    expect(screen.getByText('After strikes.')).toBeInTheDocument()
    for (const text of ['Double body', 'Double cell', 'Double header', 'Double footer']) {
      const element = screen.getByText(text) as HTMLElement
      expect(element.style.textDecoration).toContain('line-through')
      expect(element.style.textDecorationStyle).toBe('double')
    }
    const single = screen.getByText('Single strike') as HTMLElement
    expect(single.style.textDecoration).toContain('line-through')
    expect(single.style.textDecorationStyle).not.toBe('double')
    const bold = screen.getByText('Bold red') as HTMLElement
    expect(bold.style.fontWeight).toBe('700')
    expect(bold.style.fontStyle).toBe('italic')
    expect(bold.style.color).toBe('rgb(192, 0, 0)')
    expect((screen.getByText('Yellow highlight') as HTMLElement).style.backgroundColor).toBe(
      'rgb(255, 255, 0)',
    )
    const underline = screen.getByText('Single under') as HTMLElement
    expect(underline.style.textDecoration).toContain('underline')
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx double underlines without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('double-underlines.docx'), 'double-underlines.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before underlines.')).toBeInTheDocument()
    expect(screen.getByText('After underlines.')).toBeInTheDocument()
    for (const text of ['Double body', 'Double cell', 'Double header', 'Double footer']) {
      const element = screen.getByText(text) as HTMLElement
      expect(element.style.textDecoration).toContain('underline')
      expect(element.style.textDecorationStyle).toBe('double')
    }
    const single = screen.getByText('Single line') as HTMLElement
    expect(single.style.textDecoration).toContain('underline')
    expect(single.style.textDecorationStyle).not.toBe('double')
    const bold = screen.getByText('Bold red') as HTMLElement
    expect(bold.style.fontWeight).toBe('700')
    expect(bold.style.fontStyle).toBe('italic')
    expect(bold.style.color).toBe('rgb(192, 0, 0)')
    expect((screen.getByText('Yellow highlight') as HTMLElement).style.backgroundColor).toBe(
      'rgb(255, 255, 0)',
    )
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx all-caps runs without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('run-caps.docx'), 'run-caps.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before caps.')).toBeInTheDocument()
    expect(screen.getByText('After caps.')).toBeInTheDocument()
    const body = screen.getByText('MIXED CASE BODY') as HTMLElement
    expect(body.style.fontWeight).toBe('700')
    const italic = screen.getByText('ITALIC CAPPED TEXT') as HTMLElement
    expect(italic.style.fontStyle).toBe('italic')
    expect(screen.getByText('HEADER MIXED')).toBeInTheDocument()
    expect(screen.getByText('FOOTER MIXED')).toBeInTheDocument()
    expect(screen.getByText('CAPPED CELL')).toBeInTheDocument()
    expect(
      screen.getByText(
        'CAPPED TEXT WRAPS ACROSS SEVERAL LINES WITH UPPERCASE GLYPH ADVANCES SO THE LINE BREAKS',
      ),
    ).toBeInTheDocument()
    expect(
      screen.getByText('MATCH THE REFERENCE LAYOUT POSITIONS AND SPACING.'),
    ).toBeInTheDocument()
    expect(screen.queryByText('Mixed case body')).not.toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx run shading without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('run-shading.docx'), 'run-shading.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before shading.')).toBeInTheDocument()
    expect(screen.getByText('After shading.')).toBeInTheDocument()
    expect((screen.getByText('Cream body') as HTMLElement).style.backgroundColor).toBe(
      'rgb(255, 242, 204)',
    )
    expect((screen.getByText('Blue body') as HTMLElement).style.backgroundColor).toBe(
      'rgb(217, 226, 243)',
    )
    expect((screen.getByText('Green cell') as HTMLElement).style.backgroundColor).toBe(
      'rgb(226, 239, 218)',
    )
    expect((screen.getByText('Peach head') as HTMLElement).style.backgroundColor).toBe(
      'rgb(252, 228, 214)',
    )
    expect((screen.getByText('Lavender foot') as HTMLElement).style.backgroundColor).toBe(
      'rgb(237, 231, 246)',
    )
    expect((screen.getByText('Body:') as HTMLElement).style.backgroundColor).toBe('')
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx highlights without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('run-highlights.docx'), 'run-highlights.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before highlights.')).toBeInTheDocument()
    expect(screen.getByText('After highlights.')).toBeInTheDocument()
    expect((screen.getByText('Yellow body') as HTMLElement).style.backgroundColor).toBe(
      'rgb(255, 255, 0)',
    )
    expect((screen.getByText('Green body') as HTMLElement).style.backgroundColor).toBe(
      'rgb(0, 255, 0)',
    )
    expect((screen.getByText('Cyan cell') as HTMLElement).style.backgroundColor).toBe(
      'rgb(0, 255, 255)',
    )
    expect((screen.getByText('Magenta head') as HTMLElement).style.backgroundColor).toBe(
      'rgb(255, 0, 255)',
    )
    expect((screen.getByText('Blue foot') as HTMLElement).style.backgroundColor).toBe(
      'rgb(0, 0, 255)',
    )
    expect((screen.getByText('Body:') as HTMLElement).style.backgroundColor).toBe('')
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx text-format page numbers without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('page-number-text-formats.docx'),
      'page-number-text-formats.docx',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Format section one page.')).toBeInTheDocument()
    expect(screen.getByText('Header - Page 5th')).toBeInTheDocument()
    expect(screen.getByText('Footer - Page 5th')).toBeInTheDocument()
    expect(screen.getByText('Header - Page Six')).toBeInTheDocument()
    expect(screen.getByText('Footer - Page Six')).toBeInTheDocument()
    expect(screen.getByText('Header - Page Seven')).toBeInTheDocument()
    expect(screen.getByText('Footer - Page Seven')).toBeInTheDocument()
    expect(screen.getByText('Header - Page Fifth')).toBeInTheDocument()
    expect(screen.getByText('Footer - Page Fifth')).toBeInTheDocument()
    expect(screen.getByText('Header - Page Sixth')).toBeInTheDocument()
    expect(screen.getByText('Footer - Page Sixth')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(5)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx inherited tab stops without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('inherited-tab-stops.docx'), 'inherited-tab-stops.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before inherited tabs.')).toBeInTheDocument()
    expect(screen.getByText('After inherited tabs.')).toBeInTheDocument()
    const at = (text: string) => parseFloat((screen.getByText(text) as HTMLElement).style.left)
    expect(Math.abs(at('B') - 216.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('C') - 288.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('E') - 288.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('F') - 320.25)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('H') - 216.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('I') - 249.35)).toBeLessThanOrEqual(0.5)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx text-format list markers without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('list-text-formats.docx'), 'list-text-formats.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before text-format lists.')).toBeInTheDocument()
    expect(screen.getByText('1st')).toBeInTheDocument()
    expect(screen.getByText('First ordinal item')).toBeInTheDocument()
    expect(screen.getByText('11th')).toBeInTheDocument()
    expect(screen.getByText('Twenty-one cardinal item')).toBeInTheDocument()
    expect(screen.getByText('Twenty-one')).toBeInTheDocument()
    expect(screen.getByText('One hundredth')).toBeInTheDocument()
    expect(screen.getByText('One hundredth word item')).toBeInTheDocument()
    expect(screen.getByText('stored list text indent.')).toBeInTheDocument()
    expect(screen.getByText('After text-format lists.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx bar tab stops without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('bar-tab-stops.docx'), 'bar-tab-stops.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before bar tabs.')).toBeInTheDocument()
    expect(screen.getByText('value at the bar stop.')).toBeInTheDocument()
    expect(screen.getByText('middle')).toBeInTheDocument()
    expect(screen.getByText('end')).toBeInTheDocument()
    expect(screen.getByText('After bar tabs.')).toBeInTheDocument()
    const value = screen.getByText('value at the bar stop.') as HTMLElement
    const middle = screen.getByText('middle') as HTMLElement
    const end = screen.getByText('end') as HTMLElement
    expect(Math.abs(parseFloat(value.style.left) - 216.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(parseFloat(middle.style.left) - 216.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(parseFloat(end.style.left) - 288.1)).toBeLessThanOrEqual(0.5)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx coloured underlines without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('underline-colors.docx'), 'underline-colors.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before coloured underlines.')).toBeInTheDocument()
    expect(screen.getByText('After coloured underlines.')).toBeInTheDocument()
    const red = screen.getByText('Red underline') as HTMLElement
    expect(red.style.textDecoration).toContain('underline')
    expect(red.style.textDecorationColor).toBe('rgb(255, 0, 0)')
    const green = screen.getByText('Green underline') as HTMLElement
    expect(green.style.textDecorationColor).toBe('rgb(0, 176, 80)')
    const blue = screen.getByText('Double blue') as HTMLElement
    expect(blue.style.textDecorationStyle).toBe('double')
    expect(blue.style.textDecorationColor).toBe('rgb(0, 0, 255)')
    const dotted = screen.getByText('Dotted teal') as HTMLElement
    expect(dotted.style.textDecorationStyle).toBe('dotted')
    expect(dotted.style.textDecorationColor).toBe('rgb(0, 128, 128)')
    const bold = screen.getByText('Bold red') as HTMLElement
    expect(bold.style.fontWeight).toBe('700')
    expect(bold.style.textDecorationColor).toBe('rgb(255, 0, 0)')
    const italic = screen.getByText('Italic blue') as HTMLElement
    expect(italic.style.fontStyle).toBe('italic')
    expect(italic.style.color).toBe('rgb(0, 0, 255)')
    expect(italic.style.textDecorationColor).toBe('rgb(0, 176, 80)')
    const highlighted = screen.getByText('Highlight yellow') as HTMLElement
    expect(highlighted.style.backgroundColor).toBe('rgb(255, 255, 0)')
    expect(highlighted.style.textDecorationColor).toBe('rgb(255, 0, 0)')
    expect(screen.getByText('Cyan cell').style.textDecorationColor).toBe('rgb(0, 176, 240)')
    expect(screen.getByText('Magenta head').style.textDecorationColor).toBe('rgb(255, 0, 255)')
    expect(screen.getByText('Orange foot').style.textDecorationColor).toBe('rgb(237, 125, 49)')
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws rendered .docx theme and tint underline colours without a skipped-content notice', async () => {
    const themeXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements>' +
      '<a:clrScheme name="Test">' +
      '<a:dk1><a:srgbClr val="112233"/></a:dk1>' +
      '<a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>' +
      '<a:accent1><a:srgbClr val="4F81BD"/></a:accent1>' +
      '</a:clrScheme>' +
      '<a:fontScheme name="Fonts"><a:majorFont><a:latin typeface="Carlito"/></a:majorFont>' +
      '<a:minorFont><a:latin typeface="Calibri"/></a:minorFont></a:fontScheme>' +
      '</a:themeElements></a:theme>'
    const bytes = buildDocx({
      themeXml,
      body: `<w:p>${textRun(
        'Theme underline',
        '<w:u w:val="single" w:themeColor="accent1" w:themeTint="80"/>',
      )}</w:p>`,
    })
    render(<OpendocViewer file={fileFrom(bytes, 'theme-underline.docx')} fonts={testFonts()} />)
    const underline = (await screen.findByText('Theme underline')) as HTMLElement
    expect(underline.style.textDecoration).toContain('underline')
    expect(underline.style.textDecorationColor).toBe('rgb(167, 192, 222)')
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws .docx underline and strike-through with distinct colours on one run', async () => {
    const bytes = buildDocx({
      body:
        textParagraph('Before distinct colours.') +
        `<w:p>${textRun('Start ')}${textRun(
          'Marked pair',
          '<w:color w:val="FF0000"/><w:strike/><w:u w:val="single" w:color="0000FF"/>',
        )}${textRun(' end.')}</w:p>` +
        `<w:p>${textRun(
          'Double pair',
          '<w:color w:val="00B050"/><w:dstrike/><w:u w:val="double" w:color="ED7D31"/>',
        )}</w:p>`,
    })
    render(<OpendocViewer file={fileFrom(bytes, 'distinct-colors.docx')} fonts={testFonts()} />)
    expect(await screen.findByText('Before distinct colours.')).toBeInTheDocument()
    const underline = screen.getByText('Marked pair') as HTMLElement
    expect(underline.style.textDecoration).toContain('underline')
    expect(underline.style.textDecorationColor).toBe('rgb(0, 0, 255)')
    const strike = underline.parentElement!
    expect(strike.style.textDecoration).toContain('line-through')
    expect(strike.style.color).toBe('rgb(255, 0, 0)')
    const doubleUnderline = screen.getByText('Double pair') as HTMLElement
    expect(doubleUnderline.style.textDecoration).toContain('underline')
    expect(doubleUnderline.style.textDecorationStyle).toBe('double')
    expect(doubleUnderline.style.textDecorationColor).toBe('rgb(237, 125, 49)')
    const doubleStrike = doubleUnderline.parentElement!
    expect(doubleStrike.style.textDecoration).toContain('line-through')
    expect(doubleStrike.style.textDecorationStyle).toBe('double')
    expect(doubleStrike.style.color).toBe('rgb(0, 176, 80)')
  })

  it('draws .docx distinct underline and strike-through colours in table cells and stories', async () => {
    const marked = (text: string) =>
      textRun(text, '<w:color w:val="FF0000"/><w:strike/><w:u w:val="single" w:color="0000FF"/>')
    const bytes = buildDocx({
      body:
        textParagraph('Before story colours.') +
        tableXml([tableRow([tableCell(`<w:p>${marked('Cell pair')}</w:p>`)])], { grid: [6000] }),
      headerXml: headerFooterXml('header', `<w:p>${marked('Header pair')}</w:p>`),
      footerXml: headerFooterXml('footer', `<w:p>${marked('Footer pair')}</w:p>`),
    })
    render(
      <OpendocViewer file={fileFrom(bytes, 'distinct-story-colors.docx')} fonts={testFonts()} />,
    )
    expect(await screen.findByText('Before story colours.')).toBeInTheDocument()
    for (const text of ['Cell pair', 'Header pair', 'Footer pair']) {
      const underline = screen.getByText(text) as HTMLElement
      expect(underline.style.textDecoration).toContain('underline')
      expect(underline.style.textDecorationColor).toBe('rgb(0, 0, 255)')
      const strike = underline.parentElement!
      expect(strike.style.textDecoration).toContain('line-through')
      expect(strike.style.color).toBe('rgb(255, 0, 0)')
    }
  })

  it('draws supported .docx superscript and subscript runs without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('superscript-subscript.docx'), 'superscript-subscript.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before superscript and subscript.')).toBeInTheDocument()
    expect(screen.getByText('After superscript and subscript.')).toBeInTheDocument()
    const findSpan = (text: string) =>
      [...document.querySelectorAll('span')].find((span) => span.textContent === text) as
        | HTMLElement
        | undefined
    const normal = findSpan('Format: ')!
    const sup = findSpan('Bold red')!
    const sub = findSpan('Italic hi')!
    expect(sup.style.fontSize).toBe('6.4pt')
    expect(sub.style.fontSize).toBe('6.4pt')
    expect(sup.style.fontWeight).toBe('700')
    expect(sup.style.color).toBe('rgb(192, 0, 0)')
    expect(sub.style.fontStyle).toBe('italic')
    expect(sub.style.backgroundColor).toBe('rgb(255, 255, 0)')
    expect(parseFloat(sup.style.top)).toBeLessThan(parseFloat(normal.style.top))
    expect(parseFloat(sub.style.top)).toBeGreaterThan(parseFloat(normal.style.top))
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx table cell content controls without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('table-cell-content-controls.docx'),
      'table-cell-content-controls.docx',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Controlled cell A.')).toBeInTheDocument()
    expect(screen.getByText('Cell B.')).toBeInTheDocument()
    expect(screen.getByText('Controlled cell B.')).toBeInTheDocument()
    expect(screen.getByText('Nested controlled A.')).toBeInTheDocument()
    expect(screen.getByText('Cell D.')).toBeInTheDocument()
    const leftOf = (text: string) => parseFloat((screen.getByText(text) as HTMLElement).style.left)
    expect(Math.abs(leftOf('Controlled cell A.') - 77.5)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOf('Cell B.') - 227.5)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOf('Controlled cell B.') - 227.5)).toBeLessThanOrEqual(0.5)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx block customXml wrappers without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('block-customxml-wrappers.docx'),
      'block-customxml-wrappers.docx',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Body wrapped paragraph.')).toBeInTheDocument()
    expect(screen.getByText('Nested wrapped paragraph.')).toBeInTheDocument()
    expect(screen.getByText('Head: wrapped header.')).toBeInTheDocument()
    expect(screen.getByText('Wrapped row A.')).toBeInTheDocument()
    expect(screen.getByText('Wrapped row B.')).toBeInTheDocument()
    expect(screen.getByText('Wrapped cell A.')).toBeInTheDocument()
    expect(screen.getByText('Wrapped cell text.')).toBeInTheDocument()
    expect(screen.getByText('Table wrapped in custom xml.')).toBeInTheDocument()
    expect(screen.getByText('Foot: wrapped footer.')).toBeInTheDocument()
    const leftOf = (text: string) => parseFloat((screen.getByText(text) as HTMLElement).style.left)
    expect(Math.abs(leftOf('Wrapped row A.') - 77.5)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOf('Wrapped row B.') - 227.5)).toBeLessThanOrEqual(0.5)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx cell margin aliases without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('cell-margin-aliases.docx'), 'cell-margin-aliases.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('After margins.')).toBeInTheDocument()
    const leftOf = (text: string) => parseFloat((screen.getByText(text) as HTMLElement).style.left)
    expect(Math.abs(leftOf('Start end margins.') - 97.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOf('Left right margins.') - 97.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOf('Table start end.') - 102.1)).toBeLessThanOrEqual(0.5)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx row table property exceptions without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('row-table-property-exceptions.docx'),
      'row-table-property-exceptions.docx',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Base one.')).toBeInTheDocument()
    expect(screen.getByText('Except two.')).toBeInTheDocument()
    expect(screen.getByText('Last two.')).toBeInTheDocument()
    expect(screen.getByText('After row exceptions.')).toBeInTheDocument()
    const leftOf = (text: string) => parseFloat((screen.getByText(text) as HTMLElement).style.left)
    expect(Math.abs(leftOf('Base one.') - 76.6)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOf('Except one.') - 107.6)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOf('Last one.') - 89.6)).toBeLessThanOrEqual(0.5)
    const page = document.querySelector('[data-page="1"]')!
    expect(page.querySelectorAll('line[stroke="#0000ff"]')).toHaveLength(4)
    expect(page.querySelectorAll('line[stroke="#7030a0"]')).toHaveLength(1)
    expect(page.querySelectorAll('line[stroke="#ed7d31"]')).toHaveLength(2)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx line numbering without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('line-numbering.docx'), 'line-numbering.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('First numbered line.')).toBeInTheDocument()
    expect(screen.getByText('Cell one.')).toBeInTheDocument()
    expect(screen.getByText('Page two second.')).toBeInTheDocument()
    const pages = document.querySelectorAll('[data-page]')
    expect(pages).toHaveLength(2)
    const firstSpans = [...pages[0].querySelectorAll('span')].map((span) => ({
      text: span.textContent,
      left: parseFloat((span as HTMLElement).style.left),
    }))
    const two = firstSpans.find((span) => span.text === '2')
    const four = firstSpans.find((span) => span.text === '4')
    expect(two).toBeDefined()
    expect(four).toBeDefined()
    expect(Math.abs(two!.left - 30.55)).toBeLessThanOrEqual(0.5)
    const secondSpans = [...pages[1].querySelectorAll('span')].map((span) => span.textContent)
    expect(secondSpans).toContain('6')
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx suppressed line numbers without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('suppress-line-numbers.docx'), 'suppress-line-numbers.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Direct suppressed.')).toBeInTheDocument()
    expect(screen.getByText('Style suppressed.')).toBeInTheDocument()
    expect(screen.getByText('Six.')).toBeInTheDocument()
    const pages = document.querySelectorAll('[data-page]')
    expect(pages).toHaveLength(2)
    const firstSpans = [...pages[0].querySelectorAll('span')].map((span) => span.textContent)
    expect(firstSpans).toContain('1')
    expect(firstSpans).toContain('2')
    const secondSpans = [...pages[1].querySelectorAll('span')].map((span) => span.textContent)
    expect(secondSpans).toContain('3')
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx theme fonts without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('theme-fonts.docx'), 'theme-fonts.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Default theme major.')).toBeInTheDocument()
    expect(screen.getByText('Minor theme style.')).toBeInTheDocument()
    expect(screen.getByText('Direct minor theme.')).toBeInTheDocument()
    expect(screen.getByText('Explicit major font.')).toBeInTheDocument()
    const spans = [...document.querySelectorAll('[data-page="1"] span')] as HTMLElement[]
    const spanOf = (text: string) => spans.find((span) => span.textContent === text)!
    expect(spanOf('Default theme major.').style.fontFamily).toContain('Carlito')
    expect(spanOf('Minor theme style.').style.fontFamily).toContain('Calibri')
    expect(spanOf('Direct minor theme.').style.fontFamily).toContain('Calibri')
    expect(spanOf('Explicit major font.').style.fontFamily).toContain('Carlito')
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx zero and circled page numbers without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('page-number-zero-circle.docx'),
      'page-number-zero-circle.docx',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Section one body.')).toBeInTheDocument()
    expect(screen.getByText('Section two body.')).toBeInTheDocument()
    const pages = document.querySelectorAll('[data-page]')
    expect(pages).toHaveLength(2)
    const firstSpans = [...pages[0].querySelectorAll('span')].map((span) => span.textContent)
    expect(firstSpans.some((text) => text?.includes('01'))).toBe(true)
    const secondSpans = [...pages[1].querySelectorAll('span')].map((span) => span.textContent)
    expect(secondSpans.some((text) => text?.includes('\u246a'))).toBe(true)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx automatic run color clears without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('auto-color-clearing.docx'), 'auto-color-clearing.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Inherited red.')).toBeInTheDocument()
    const inherited = screen.getByText('Inherited red.')
    const auto = screen.getByText('Auto black.')
    const explicit = screen.getByText('Explicit black.')
    expect(inherited.style.color).toBe('rgb(255, 0, 0)')
    expect(auto.style.color).toBe('black')
    expect(explicit.style.color).toBe('rgb(0, 0, 0)')
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx inline wrappers without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('inline-wrapper-elements.docx'),
      'inline-wrapper-elements.docx',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Inline: smart text and custom text after.')).toBeInTheDocument()
    expect(screen.getByText('Head: head smart')).toBeInTheDocument()
    expect(screen.getByText('Cell: cell smart cell custom')).toBeInTheDocument()
    expect(screen.getByText('Foot: foot custom')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx table row content controls without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('table-row-content-controls.docx'),
      'table-row-content-controls.docx',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Row two A')).toBeInTheDocument()
    expect(screen.getByText('Row two B')).toBeInTheDocument()
    expect(screen.getByText('Row three B')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx content controls without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('content-controls.docx'), 'content-controls.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Body controlled paragraph.')).toBeInTheDocument()
    expect(screen.getByText('Inline: inside control after.')).toBeInTheDocument()
    expect(screen.getByText('Cell controlled paragraph.')).toBeInTheDocument()
    expect(screen.getByText('Header controlled paragraph.')).toBeInTheDocument()
    expect(screen.getByText('Footer controlled paragraph.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx character right indents without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('character-right-indents.docx'),
      'character-right-indents.docx',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('After right chars.')).toBeInTheDocument()
    expect(screen.getAllByText('word word word end.')).toHaveLength(3)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx list suffix justification without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('list-label-suffix-justification.docx'),
      'list-label-suffix-justification.docx',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('1. Center space marker.')).toBeInTheDocument()
    expect(screen.getByText('1.Right nothing marker.')).toBeInTheDocument()
    const leftOf = (text: string) => parseFloat((screen.getByText(text) as HTMLElement).style.left)
    expect(Math.abs(leftOf('1. Center space marker.') - 102.7)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOf('1. Right space marker.') - 97.3)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOf('1.Center nothing marker.') - 103.95)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOf('1.Right nothing marker.') - 99.75)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOf('1. Left space marker.') - 108.1)).toBeLessThanOrEqual(0.5)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx character indents without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('character-indent-units.docx'), 'character-indent-units.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('After character indents.')).toBeInTheDocument()
    const leftOf = (text: string) => parseFloat((screen.getByText(text) as HTMLElement).style.left)
    expect(Math.abs(leftOf('First line chars text.') - 94.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOf('Left chars text.') - 94.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(leftOf('Styled chars indent.') - 94.1)).toBeLessThanOrEqual(0.5)
    expect(
      Math.abs(
        parseFloat((screen.getByText('After character indents.') as HTMLElement).style.left) - 72.1,
      ),
    ).toBeLessThanOrEqual(0.5)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx table grid offsets without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('table-grid-offsets.docx'), 'table-grid-offsets.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('After table.')).toBeInTheDocument()
    const at = (text: string) => parseFloat((screen.getByText(text) as HTMLElement).style.left)
    expect(Math.abs(at('Row one A') - 77.5)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('Row one B') - 177.5)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('Row two C') - 177.5)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(at('Row three D') - 77.5)).toBeLessThanOrEqual(0.5)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx list label justification without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('list-label-justification.docx'),
      'list-label-justification.docx',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('After justified list.')).toBeInTheDocument()
    expect(screen.getByText('Center marker text.')).toBeInTheDocument()
    expect(screen.getByText('Right marker text.')).toBeInTheDocument()
    const markers = screen.getAllByText('1.') as HTMLElement[]
    expect(markers).toHaveLength(3)
    const lefts = markers.map((marker) => parseFloat(marker.style.left))
    expect(Math.abs(lefts[0] - 108.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(lefts[1] - 103.95)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(lefts[2] - 99.75)).toBeLessThanOrEqual(0.5)
    for (const text of ['Left marker text.', 'Center marker text.', 'Right marker text.']) {
      const body = screen.getByText(text) as HTMLElement
      expect(Math.abs(parseFloat(body.style.left) - 144.1)).toBeLessThanOrEqual(0.5)
    }
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx heavy underlines without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('heavy-underlines.docx'), 'heavy-underlines.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('After heavy underlines.')).toBeInTheDocument()
    const thick = screen.getByText('thick wording') as HTMLElement
    expect(thick.style.textDecoration).toContain('underline')
    expect(parseFloat(thick.style.textDecorationThickness)).toBeGreaterThan(1)
    const heavyDotted = screen.getByText('heavy dotted') as HTMLElement
    expect(heavyDotted.style.textDecoration).toContain('underline')
    expect(heavyDotted.style.textDecorationStyle).toBe('dotted')
    expect(parseFloat(heavyDotted.style.textDecorationThickness)).toBeGreaterThan(1)
    const regularDotted = screen.getByText('dotted') as HTMLElement
    expect(regularDotted.style.textDecoration).toContain('underline')
    expect(regularDotted.style.textDecorationStyle).toBe('dotted')
    expect(regularDotted.style.textDecorationThickness).toBe('auto')
    const cellThick = screen.getByText('cell thick') as HTMLElement
    expect(parseFloat(cellThick.style.textDecorationThickness)).toBeGreaterThan(1)
    const footerWavy = screen.getByText('footer wavy') as HTMLElement
    expect(footerWavy.style.textDecorationStyle).toBe('wavy')
    expect(parseFloat(footerWavy.style.textDecorationThickness)).toBeGreaterThan(1)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx words underlines without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('words-underline.docx'), 'words-underline.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('After words underline.')).toBeInTheDocument()
    const word = screen.getByText('three') as HTMLElement
    expect(word.style.textDecoration).toContain('underline')
    const outer = word.parentElement as HTMLElement
    expect(outer.style.textDecoration).not.toContain('underline')
    const spaces = [...outer.children].filter(
      (child) => (child.textContent ?? '').trim() === '',
    ) as HTMLElement[]
    expect(spaces.length).toBeGreaterThan(0)
    for (const space of spaces) expect(space.style.textDecoration).not.toContain('underline')
    expect((screen.getByText('plain underlined') as HTMLElement).style.textDecoration).toContain(
      'underline',
    )
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx distributed alignment without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('distribute-alignment.docx'), 'distribute-alignment.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('After distribute.')).toBeInTheDocument()
    expect(screen.getAllByText(/^word word .* end\.$/)).toHaveLength(2)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx keep-next table groups without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('keep-next-table.docx'), 'keep-next-table.docx')
    const singleView = render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Heading final keeps next.')).toBeInTheDocument()
    expect(screen.getByText('Table cell.')).toBeInTheDocument()
    const singlePages = document.querySelectorAll('[data-page]')
    expect(singlePages).toHaveLength(2)
    expect(singlePages[0].textContent).not.toContain('Heading final keeps next.')
    expect(singlePages[1].textContent).toContain('Heading final keeps next.')
    expect(singlePages[1].textContent).toContain('Table cell.')
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
    singleView.unmount()
    const chainFile = fileFrom(
      loadFixture('keep-next-table-chain.docx'),
      'keep-next-table-chain.docx',
    )
    render(<OpendocViewer file={chainFile} fonts={testFonts()} />)
    expect(await screen.findByText('Heading 1 keeps next.')).toBeInTheDocument()
    const chainPages = document.querySelectorAll('[data-page]')
    expect(chainPages).toHaveLength(2)
    expect(chainPages[1].textContent).toContain('Heading 1 keeps next.')
    expect(chainPages[1].textContent).toContain('Table cell.')
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx page gutters without a skipped-content notice', async () => {
    const leftFile = fileFrom(loadFixture('gutter-left.docx'), 'gutter-left.docx')
    const leftView = render(<OpendocViewer file={leftFile} fonts={testFonts()} />)
    expect(await screen.findByText('Body before table.')).toBeInTheDocument()
    const leftBody = screen.getByText('Body before table.') as HTMLElement
    expect(Math.abs(parseFloat(leftBody.style.left) - 108.1)).toBeLessThanOrEqual(0.5)
    const leftTop = parseFloat(leftBody.style.top)
    const leftFooterTop = parseFloat((screen.getByText('Footer text.') as HTMLElement).style.top)
    expect(
      Math.abs(parseFloat((screen.getByText('Header text.') as HTMLElement).style.left) - 108.1),
    ).toBeLessThanOrEqual(0.5)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
    leftView.unmount()
    const topFile = fileFrom(loadFixture('gutter-top.docx'), 'gutter-top.docx')
    render(<OpendocViewer file={topFile} fonts={testFonts()} />)
    expect(await screen.findByText('Body before table.')).toBeInTheDocument()
    const topBody = screen.getByText('Body before table.') as HTMLElement
    expect(Math.abs(parseFloat(topBody.style.left) - 72.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(parseFloat(topBody.style.top) - leftTop - 36)).toBeLessThanOrEqual(0.6)
    expect(
      Math.abs(
        parseFloat((screen.getByText('Footer text.') as HTMLElement).style.top) - leftFooterTop,
      ),
    ).toBeLessThanOrEqual(0.5)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx text-offset page borders without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('page-border-text-offset.docx'),
      'page-border-text-offset.docx',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('First text border page.')).toBeInTheDocument()
    expect(screen.getByText('Second margin border page.')).toBeInTheDocument()
    const pages = document.querySelectorAll('[data-page]')
    expect(pages).toHaveLength(2)
    expect(pages[0].querySelectorAll('line[stroke="#ff0000"]')).toHaveLength(4)
    expect(pages[1].querySelectorAll('line[stroke="#0000ff"]')).toHaveLength(4)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx heavy and middle-dot leaders without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('extended-tab-leaders.docx'), 'extended-tab-leaders.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText(/^Body heavy_+$/)).toBeInTheDocument()
    expect(screen.getByText(/^Body middle\u00b7+$/)).toBeInTheDocument()
    expect(screen.getByText(/^Body dots\.+$/)).toBeInTheDocument()
    expect(screen.getByText(/^Header middle\u00b7+$/)).toBeInTheDocument()
    expect(screen.getByText(/^Cell heavy_+$/)).toBeInTheDocument()
    expect(screen.getByText(/^Footer middle\u00b7+$/)).toBeInTheDocument()
    expect(screen.getByText('After extended leaders.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx contextual spacing without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('contextual-spacing.docx'), 'contextual-spacing.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Context before and after.')).toBeInTheDocument()
    expect(screen.getByText('Tight style two.')).toBeInTheDocument()
    expect(screen.getByText('Cell contextual two.')).toBeInTheDocument()
    expect(screen.getByText('Header contextual two.')).toBeInTheDocument()
    expect(screen.getByText('Footer contextual two.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx keep flags without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('keep-with-next-and-lines.docx'),
      'keep-with-next-and-lines.docx',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Keep next heading.')).toBeInTheDocument()
    expect(screen.getByText('After keep next.')).toBeInTheDocument()
    expect(screen.getByText('Chain one keeps next.')).toBeInTheDocument()
    expect(screen.getByText('After keep lines.')).toBeInTheDocument()
    const pages = document.querySelectorAll('[data-page]')
    expect(pages).toHaveLength(4)
    expect(pages[1].textContent).toContain('Keep next heading.')
    expect(pages[1].textContent).not.toContain('Chain one keeps next.')
    expect(pages[2].textContent).toContain('Chain one keeps next.')
    expect(pages[3].textContent).toContain('Keep lines paragraph')
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx cell and story paragraph borders without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('paragraph-borders-stories.docx'),
      'paragraph-borders-stories.docx',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Cell: bordered cell.')).toBeInTheDocument()
    expect(screen.getByText('Header: bordered head.')).toBeInTheDocument()
    expect(screen.getByText('Footer: bordered foot.')).toBeInTheDocument()
    const page = document.querySelector('[data-page]')!
    const findLines = (color: string) =>
      [...page.querySelectorAll('line')].filter((line) => line.getAttribute('stroke') === color)
    expect(findLines('#ff0000')).toHaveLength(4)
    const footer = findLines('#00b050')
    expect(footer).toHaveLength(4)
    expect(footer[0].getAttribute('stroke-dasharray')).toBe('8 2.5')
    const cell = findLines('#0000ff')
    expect(cell).toHaveLength(4)
    expect(cell[0].getAttribute('stroke-dasharray')).toBe('0.5 1')
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx styled page borders without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('page-border-styles.docx'), 'page-border-styles.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Dashed page border.')).toBeInTheDocument()
    const pages = document.querySelectorAll('[data-page]')
    expect(pages).toHaveLength(3)
    const findLines = (page: Element, color: string) =>
      [...page.querySelectorAll('line')].filter((line) => line.getAttribute('stroke') === color)
    const dashed = findLines(pages[0], '#ff0000')
    expect(dashed).toHaveLength(4)
    expect(dashed[0].getAttribute('stroke-dasharray')).toBe('8 2.5')
    const dotted = findLines(pages[1], '#00b050')
    expect(dotted).toHaveLength(4)
    expect(dotted[0].getAttribute('stroke-dasharray')).toBe('0.5 1')
    const doubleLines = findLines(pages[2], '#0000ff')
    expect(doubleLines).toHaveLength(8)
    expect(doubleLines[0].getAttribute('stroke-dasharray')).toBeNull()
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx page borders without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('page-borders.docx'), 'page-borders.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('First page body text.')).toBeInTheDocument()
    expect(screen.getByText('Second page bordered text.')).toBeInTheDocument()
    const pages = document.querySelectorAll('[data-page]')
    expect(pages).toHaveLength(2)
    for (const page of pages) {
      expect(page.querySelectorAll('line[stroke="#ff0000"]')).toHaveLength(4)
    }
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx table indent without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('table-indent.docx'), 'table-indent.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before indented tables.')).toBeInTheDocument()
    expect(screen.getByText('After indented tables.')).toBeInTheDocument()
    expect(
      Math.abs(parseFloat((screen.getByText('Left indent.') as HTMLElement).style.left) - 108),
    ).toBeLessThanOrEqual(0.5)
    expect(
      Math.abs(parseFloat((screen.getByText('Center indent.') as HTMLElement).style.left) - 236.5),
    ).toBeLessThanOrEqual(0.5)
    expect(
      Math.abs(parseFloat((screen.getByText('Right indent.') as HTMLElement).style.left) - 395.5),
    ).toBeLessThanOrEqual(0.5)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx styled table borders without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('table-border-styles.docx'), 'table-border-styles.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before styled tables.')).toBeInTheDocument()
    expect(screen.getByText('After styled tables.')).toBeInTheDocument()
    const page = document.querySelector('[data-page="1"]')!
    const dashed = page.querySelectorAll('line[stroke="#0000ff"]')
    expect(dashed).toHaveLength(4)
    expect(dashed[0].getAttribute('stroke-dasharray')).toBe('8 2.5')
    const dotted = page.querySelectorAll('line[stroke="#00b050"]')
    expect(dotted).toHaveLength(4)
    expect(dotted[0].getAttribute('stroke-dasharray')).toBe('0.5 1')
    const doubleLines = page.querySelectorAll('line[stroke="#ff8000"]')
    expect(doubleLines).toHaveLength(8)
    expect(doubleLines[0].getAttribute('stroke-dasharray')).toBeNull()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx styled paragraph borders without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('paragraph-border-styles.docx'),
      'paragraph-border-styles.docx',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before styled borders.')).toBeInTheDocument()
    expect(screen.getByText('After styled borders.')).toBeInTheDocument()
    const page = document.querySelector('[data-page="1"]')!
    const dashed = page.querySelectorAll('line[stroke="#0000ff"]')
    expect(dashed).toHaveLength(4)
    expect(dashed[0].getAttribute('stroke-dasharray')).toBe('8 2.5')
    const dotted = page.querySelectorAll('line[stroke="#00b050"]')
    expect(dotted).toHaveLength(4)
    expect(dotted[0].getAttribute('stroke-dasharray')).toBe('0.5 1')
    const doubleLines = page.querySelectorAll('line[stroke="#ff8000"]')
    expect(doubleLines).toHaveLength(8)
    expect(doubleLines[0].getAttribute('stroke-dasharray')).toBeNull()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx paragraph borders without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('paragraph-borders.docx'), 'paragraph-borders.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before paragraph borders.')).toBeInTheDocument()
    expect(screen.getByText('After paragraph borders.')).toBeInTheDocument()
    const page = document.querySelector('[data-page="1"]')!
    expect(page.querySelectorAll('line[stroke="#ff0000"]')).toHaveLength(4)
    expect(page.querySelectorAll('line[stroke="#0000ff"]')).toHaveLength(4)
    expect(page.querySelectorAll('line[stroke="#00b050"]')).toHaveLength(4)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('handles supported .docx paragraph between borders without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('paragraph-border-between.docx'),
      'paragraph-border-between.docx',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before paragraph between borders.')).toBeInTheDocument()
    expect(screen.getByText('Between two.')).toBeInTheDocument()
    expect(screen.getByText('Double two.')).toBeInTheDocument()
    expect(screen.getByText('After paragraph between borders.')).toBeInTheDocument()
    const page = document.querySelector('[data-page="1"]')!
    const red = [...page.querySelectorAll('line[stroke="#ff0000"]')].map((line) =>
      Number(line.getAttribute('y1')),
    )
    expect(red).toHaveLength(4)
    expect(red).toContain(126.5)
    expect(red).toContain(158)
    expect(red).toContain(277)
    expect(red).toContain(279)
    expect(page.querySelectorAll('line[stroke="#0000ff"]')).toHaveLength(3)
    expect(page.querySelectorAll('line[stroke="#00b050"]')).toHaveLength(3)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx paragraph shading without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('paragraph-shading.docx'), 'paragraph-shading.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before paragraph shading.')).toBeInTheDocument()
    expect(screen.getByText('After paragraph shading.')).toBeInTheDocument()
    const page = document.querySelector('[data-page="1"]')!
    expect(page.querySelectorAll('rect[fill="#fff2cc"]')).toHaveLength(1)
    expect(page.querySelectorAll('rect[fill="#d9e2f3"]')).toHaveLength(2)
    expect(page.querySelectorAll('rect[fill="#e2efda"]')).toHaveLength(1)
    expect(page.querySelectorAll('rect[fill="#fce4d6"]')).toHaveLength(1)
    expect(page.querySelectorAll('rect[fill="#ede7f6"]')).toHaveLength(1)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx small caps without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('small-caps.docx'), 'small-caps.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before small caps.')).toBeInTheDocument()
    expect(screen.getByText('After small caps.')).toBeInTheDocument()
    const findSpan = (text: string) =>
      [...document.querySelectorAll('span')].find((span) => span.textContent === text) as
        | HTMLElement
        | undefined
    const small = findSpan('IXED')!
    const upper = findSpan('M')!
    expect(small.style.fontSize).toBe('8.8pt')
    expect(upper.style.fontSize).toBe('11pt')
    expect(findSpan('OLD')!.style.fontSize).toBe('8.8pt')
    expect(findSpan('OLD')!.style.fontWeight).toBe('700')
    expect(findSpan('TALIC')!.style.fontStyle).toBe('italic')
    expect(findSpan('TALIC')!.style.color).toBe('rgb(192, 0, 0)')
    expect(findSpan('IGHLIGHT')!.style.backgroundColor).toBe('rgb(255, 255, 0)')
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx positioned runs without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('text-position.docx'), 'text-position.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before positioned text.')).toBeInTheDocument()
    expect(screen.getByText('After positioned text.')).toBeInTheDocument()
    const findSpan = (text: string) =>
      [...document.querySelectorAll('span')].find((span) => span.textContent === text)
    const normal = findSpan('Offsets: ')!
    const raised = findSpan('Raise3')!
    const lowered = findSpan('Lower3')!
    expect(raised.style.fontSize).toBe('11pt')
    expect(lowered.style.fontSize).toBe('11pt')
    expect(parseFloat(raised.style.top)).toBeLessThan(parseFloat(normal.style.top))
    expect(parseFloat(lowered.style.top)).toBeGreaterThan(parseFloat(normal.style.top))
    expect(findSpan('Bold raise')!.style.fontWeight).toBe('700')
    expect(findSpan('Italic low')!.style.color).toBe('rgb(0, 0, 255)')
    expect(findSpan('Highlight raise')!.style.backgroundColor).toBe('rgb(255, 255, 0)')
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx table and story tracked moves without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('tracked-moves-stories.docx'), 'tracked-moves-stories.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before story tracked moves.')).toBeInTheDocument()
    expect(screen.getByText('After story tracked moves.')).toBeInTheDocument()
    for (const text of ['Cell from', 'Header from', 'Footer from']) {
      const element = screen.getByText(text) as HTMLElement
      expect(element.style.color).toBe('rgb(0, 128, 0)')
      expect(element.style.textDecoration).toContain('line-through')
      expect(element.style.textDecorationStyle).toBe('double')
    }
    for (const text of ['Cell to', 'Header to', 'Footer to']) {
      const element = screen.getByText(text) as HTMLElement
      expect(element.style.color).toBe('rgb(0, 128, 0)')
      expect(element.style.textDecoration).toContain('underline')
      expect(element.style.textDecorationStyle).toBe('double')
    }
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx tracked moves without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('tracked-moves.docx'), 'tracked-moves.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before tracked moves.')).toBeInTheDocument()
    expect(screen.getByText('After tracked moves.')).toBeInTheDocument()
    for (const text of ['Alice from', 'Bob from']) {
      const element = screen.getByText(text) as HTMLElement
      expect(element.style.color).toBe('rgb(0, 128, 0)')
      expect(element.style.textDecoration).toContain('line-through')
      expect(element.style.textDecorationStyle).toBe('double')
    }
    for (const text of ['Alice to', 'Bob to']) {
      const element = screen.getByText(text) as HTMLElement
      expect(element.style.color).toBe('rgb(0, 128, 0)')
      expect(element.style.textDecoration).toContain('underline')
      expect(element.style.textDecorationStyle).toBe('double')
    }
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx table and story tracked changes without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('tracked-changes-stories.docx'),
      'tracked-changes-stories.docx',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before table tracked changes.')).toBeInTheDocument()
    expect(screen.getByText('After table tracked changes.')).toBeInTheDocument()
    const check = (text: string, color: string, decoration: string) => {
      const element = screen.getByText(text) as HTMLElement
      expect(element.style.color).toBe(color)
      expect(element.style.textDecoration).toContain(decoration)
    }
    check('Cell insert', 'rgb(198, 146, 0)', 'underline')
    check('Cell delete', 'rgb(6, 70, 162)', 'line-through')
    check('Header insert', 'rgb(198, 146, 0)', 'underline')
    check('Header delete', 'rgb(6, 70, 162)', 'line-through')
    check('Footer insert', 'rgb(6, 70, 162)', 'underline')
    check('Footer delete', 'rgb(198, 146, 0)', 'line-through')
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx tracked insertions and deletions without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('tracked-changes.docx'), 'tracked-changes.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('After docx tracked changes.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    const aliceInsert = screen.getByText('AliceInsert') as HTMLElement
    expect(aliceInsert.style.color).toBe('rgb(198, 146, 0)')
    expect(aliceInsert.style.textDecoration).toContain('underline')
    expect(aliceInsert.style.fontWeight).toBe('700')
    const aliceDelete = screen.getByText('AliceDelete') as HTMLElement
    expect(aliceDelete.style.color).toBe('rgb(198, 146, 0)')
    expect(aliceDelete.style.textDecoration).toContain('line-through')
    expect(aliceDelete.style.fontStyle).toBe('italic')
    const bobInsert = screen.getByText('BobInsert') as HTMLElement
    expect(bobInsert.style.color).toBe('rgb(6, 70, 162)')
    expect(bobInsert.style.textDecoration).toContain('underline')
    const bobDelete = screen.getByText('BobDelete') as HTMLElement
    expect(bobDelete.style.color).toBe('rgb(6, 70, 162)')
    expect(bobDelete.style.textDecoration).toContain('line-through')
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported .docx vertically merged split rows without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('vertical-merge-row-splitting.docx'),
      'vertical-merge-row-splitting.docx',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('After merge table.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(3)
    expect(screen.getByText('Merged top')).toBeInTheDocument()
    expect(screen.getByText('Split line 27.')).toBeInTheDocument()
    expect(screen.getByText('Split line 28.')).toBeInTheDocument()
    expect(screen.getByText('Split line 55.')).toBeInTheDocument()
    expect(screen.getByText('Split line 56.')).toBeInTheDocument()
    expect(screen.getByText('Second right')).toBeInTheDocument()
    expect(screen.getByText('After merge left')).toBeInTheDocument()
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws .docx default tab stops in body, cells and stories without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('default-tab-stops.docx'), 'default-tab-stops.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before default tabs.')).toBeInTheDocument()
    expect(screen.getByText('Header:')).toBeInTheDocument()
    expect(screen.getByText('Top')).toBeInTheDocument()
    expect(screen.getByText('Body:')).toBeInTheDocument()
    expect(screen.getByText('One')).toBeInTheDocument()
    expect(screen.getByText('Two')).toBeInTheDocument()
    expect(screen.getByText('Cell:')).toBeInTheDocument()
    expect(screen.getByText('Value')).toBeInTheDocument()
    expect(screen.getByText('After default tabs.')).toBeInTheDocument()
    expect(screen.getByText('Footer:')).toBeInTheDocument()
    expect(screen.getByText('Bottom')).toBeInTheDocument()
    const one = screen.getByText('One') as HTMLElement
    const two = screen.getByText('Two') as HTMLElement
    const value = screen.getByText('Value') as HTMLElement
    expect(Math.abs(parseFloat(one.style.left) - 144.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(parseFloat(two.style.left) - 216.1)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(parseFloat(value.style.left) - 149.25)).toBeLessThanOrEqual(0.5)
    expect(document.querySelectorAll('[data-page]')).toHaveLength(1)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws formatted and restarted .docx page numbers and parity variants without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('page-numbering.docx'), 'page-numbering.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Format section one page.')).toBeInTheDocument()
    expect(screen.getByText('Odd header - Page v')).toBeInTheDocument()
    expect(screen.getByText('Odd footer - Page v')).toBeInTheDocument()
    expect(screen.getByText('Even header - Page VI')).toBeInTheDocument()
    expect(screen.getByText('Even footer - Page VI')).toBeInTheDocument()
    expect(screen.getByText('Odd header - Page VII')).toBeInTheDocument()
    expect(screen.getByText('Odd footer - Page VII')).toBeInTheDocument()
    expect(screen.getByText('Odd header - Page E')).toBeInTheDocument()
    expect(screen.getByText('Odd footer - Page E')).toBeInTheDocument()
    expect(screen.getByText('Even header - Page F')).toBeInTheDocument()
    expect(screen.getByText('Even footer - Page F')).toBeInTheDocument()
    expect(screen.getByText('Format section two page one.')).toBeInTheDocument()
    expect(screen.getByText('Format section two page two.')).toBeInTheDocument()
    expect(screen.getByText('Format section three page one.')).toBeInTheDocument()
    expect(screen.getByText('Format section three page two.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(5)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws stored-result fields and dynamic story page fields without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('stored-result-fields.docx'), 'stored-result-fields.docx')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Body merge: Acme Corp / Fixture User')).toBeInTheDocument()
    expect(
      screen.getByText('Body variables: North / Embedded result / Control result'),
    ).toBeInTheDocument()
    expect(screen.getByText('Body text fields: Quoted result / Yes')).toBeInTheDocument()
    expect(screen.getByText('Body form field: Form value')).toBeInTheDocument()
    expect(screen.getAllByText('Header field: Fixture Report / Fixture Author')).toHaveLength(2)
    expect(screen.getByText('Footer field: North - Page 1 of 2')).toBeInTheDocument()
    expect(screen.getByText('Footer field: North - Page 2 of 2')).toBeInTheDocument()
    expect(
      screen.getByText('Second page field: Fixture Report / stored-result-fields.docx'),
    ).toBeInTheDocument()
    expect(screen.getByText('Second page number: 2 of 2')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(2)
    expect(screen.queryByText(/MERGEFIELD|DOCVARIABLE|instrText/)).not.toBeInTheDocument()
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('renders cropped and rotated .docx pictures and repeats story pictures', async () => {
    const file = fileFrom(
      loadFixture('picture-crops-rotations.docx'),
      'picture-crops-rotations.docx',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('After inline pictures.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(2)
    for (const pageNumber of [1, 2]) {
      const page = document.querySelector<HTMLElement>(`[data-page="${pageNumber}"]`)!
      expect(page.querySelectorAll('img')).toHaveLength(6)
      const header = page.querySelector<HTMLImageElement>('img[alt="Header rotated"]')
      const footer = page.querySelector<HTMLImageElement>('img[alt="Footer rotated"]')
      expect(header).not.toBeNull()
      expect(footer).not.toBeNull()
      expect(header!.style.transform).toBe('rotate(90deg)')
      expect(footer!.style.transform).toBe('rotate(90deg)')
      expect(header!.style.clipPath).toContain('25%')
      expect(footer!.style.clipPath).toContain('25%')
    }
    const page1 = document.querySelector<HTMLElement>('[data-page="1"]')!
    const horizontal = page1.querySelector<HTMLImageElement>('img[alt="Inline horizontal crop"]')!
    expect(Math.abs(parseFloat(horizontal.style.left) - 92.25)).toBeLessThanOrEqual(0.5)
    expect(Math.abs(parseFloat(horizontal.style.width) - 216.3)).toBeLessThanOrEqual(0.5)
    expect(horizontal.style.clipPath).toContain('25%')
    const rotated = page1.querySelector<HTMLImageElement>('img[alt="Inline rotated"]')!
    expect(rotated.style.transform).toBe('rotate(90deg)')
    const cropRotated = page1.querySelector<HTMLImageElement>('img[alt="Inline cropped rotated"]')!
    expect(cropRotated.style.transform).toBe('rotate(90deg)')
    expect(cropRotated.style.clipPath).toContain('25%')
    const page2 = document.querySelector<HTMLElement>('[data-page="2"]')!
    const wrapped = page2.querySelector<HTMLImageElement>(
      'img[alt="Anchored wrapped crop rotation"]',
    )!
    expect(wrapped.style.transform).toBe('rotate(90deg)')
    expect(wrapped.style.clipPath).toContain('25%')
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws stored legacy body page number fields on each page without a skipped-content notice', async () => {
    const file = fileFrom(loadFixture('legacy-body-page-fields.doc'), 'legacy-body-page-fields.doc')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('First page body field: 1 of 3.')).toBeInTheDocument()
    expect(screen.getByText('Second page body field: 2 of 3.')).toBeInTheDocument()
    expect(screen.getByText('Third page body field: 3 of 3.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(3)
    expect(screen.queryByText(/NUMPAGES/)).not.toBeInTheDocument()
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('draws supported legacy tight and through wrapped pictures without a skipped-content notice', async () => {
    const file = fileFrom(
      loadFixture('legacy-tight-through-wrap.doc'),
      'legacy-tight-through-wrap.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText(/Tight1 Tight2/)).toBeInTheDocument()
    expect(screen.getByText(/Through1 Through2/)).toBeInTheDocument()
    expect(screen.getByText('After tight and through wrap.')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(2)
    const page1Images = document.querySelectorAll<HTMLImageElement>('[data-page="1"] img')
    const page2Images = document.querySelectorAll<HTMLImageElement>('[data-page="2"] img')
    expect(page1Images).toHaveLength(1)
    expect(page2Images).toHaveLength(1)
    expect(page1Images[0].style.left).toBe('343.3pt')
    expect(page1Images[0].style.top).toBe('150pt')
    expect(page1Images[0].style.width).toBe('180pt')
    expect(page1Images[0].style.height).toBe('54pt')
    expect(page2Images[0].style.left).toBe('72pt')
    expect(page2Images[0].style.top).toBe('150pt')
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('renders legacy square-wrapped pictures and wrapped text with no skipped notice', async () => {
    const square = fileFrom(loadFixture('legacy-square-wrap.doc'), 'legacy-square-wrap.doc')
    const first = render(<OpendocViewer file={square} fonts={testFonts()} />)
    expect(
      await screen.findByText('Third page keeps normal width beside the earlier picture.'),
    ).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(3)
    const page1Images = document.querySelectorAll<HTMLImageElement>('[data-page="1"] img')
    const page2Images = document.querySelectorAll<HTMLImageElement>('[data-page="2"] img')
    expect(page1Images).toHaveLength(1)
    expect(page2Images).toHaveLength(1)
    expect(page1Images[0].style.left).toBe('343.3pt')
    expect(page1Images[0].style.top).toBe('150pt')
    expect(page1Images[0].style.width).toBe('180pt')
    expect(page1Images[0].style.height).toBe('54pt')
    expect(page2Images[0].style.left).toBe('72pt')
    expect(page2Images[0].style.top).toBe('150pt')
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
    first.unmount()

    const midColumn = fileFrom(
      loadFixture('legacy-mid-column-wrap.doc'),
      'legacy-mid-column-wrap.doc',
    )
    render(<OpendocViewer file={midColumn} fonts={testFonts()} />)
    expect(
      await screen.findByRole('document', { name: 'legacy-mid-column-wrap.doc' }),
    ).toBeInTheDocument()
    const pages = document.querySelectorAll<HTMLElement>('[data-page]')
    expect(pages).toHaveLength(4)
    for (const page of pages) {
      const pictures = page.querySelectorAll<HTMLImageElement>('img')
      expect(pictures).toHaveLength(1)
      expect(pictures[0].style.left).toBe('207.65pt')
      expect(pictures[0].style.top).toBe('150pt')
      expect(pictures[0].style.width).toBe('180pt')
      expect(pictures[0].style.height).toBe('54pt')
    }
    expect(pages[0].textContent).toContain('Mid1')
    expect(pages[1].textContent).toContain('Center1')
    expect(pages[2].textContent).toContain('Edge1')
    expect(pages[3].textContent).toContain('Justify1')
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('renders legacy sections with per-section text, headers and page numbers', async () => {
    const file = fileFrom(loadFixture('legacy-sections.doc'), 'legacy-sections.doc')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Legacy section three page.')).toBeInTheDocument()
    expect(screen.getByText('Legacy section one page.')).toBeInTheDocument()
    expect(screen.getByText('Legacy section two page one.')).toBeInTheDocument()
    expect(screen.getByText('Legacy section two page two.')).toBeInTheDocument()
    expect(screen.getByText('Legacy section one header')).toBeInTheDocument()
    expect(screen.getByText('Legacy section two first header')).toBeInTheDocument()
    expect(screen.getAllByText('Legacy section two default header')).toHaveLength(2)
    expect(screen.getByText('Section one footer - Page 1 of 4')).toBeInTheDocument()
    expect(screen.getByText('Section two first footer - Page 2 of 4')).toBeInTheDocument()
    expect(screen.getByText('Section two default footer - Page 3 of 4')).toBeInTheDocument()
    expect(screen.getByText('Section two default footer - Page 4 of 4')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(4)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('renders legacy headers and footers with live page numbers and no notice', async () => {
    const file = fileFrom(loadFixture('legacy-header-footer.doc'), 'legacy-header-footer.doc')
    const { unmount } = render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(
      await screen.findByText('Before the legacy header and footer page break.'),
    ).toBeInTheDocument()
    expect(screen.getAllByText('Legacy header')).toHaveLength(2)
    expect(screen.getByText('Page 1 of 2')).toBeInTheDocument()
    expect(screen.getByText('Page 2 of 2')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(2)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
    unmount()
    const variants = fileFrom(
      loadFixture('legacy-header-variants.doc'),
      'legacy-header-variants.doc',
    )
    render(<OpendocViewer file={variants} fonts={testFonts()} />)
    expect(await screen.findByText('First legacy header')).toBeInTheDocument()
    expect(screen.getByText('Even legacy header')).toBeInTheDocument()
    expect(screen.getByText('Default legacy header')).toBeInTheDocument()
    expect(screen.getByText('First footer - Page 1 of 3')).toBeInTheDocument()
    expect(screen.getByText('Even footer - Page 2 of 3')).toBeInTheDocument()
    expect(screen.getByText('Default footer - Page 3 of 3')).toBeInTheDocument()
    expect(document.querySelectorAll('[data-page]')).toHaveLength(3)
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('names skipped legacy content in a notice', async () => {
    const file = fileFrom(loadFixture('legacy-unsupported.doc'), 'legacy-unsupported.doc')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before the legacy table.')).toBeInTheDocument()
    expect(screen.getByText('Cell A1')).toBeInTheDocument()
    expect(screen.getByText('Cell B1')).toBeInTheDocument()
    expect(screen.queryByText('Skipped content: 1 table.')).not.toBeInTheDocument()
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
    expect(screen.getByText('After the legacy list.')).toBeInTheDocument()
  })

  it('opens an OOXML package saved with a doc extension', async () => {
    const bytes = buildDocx({ body: textParagraph('OOXML bytes named as doc') })
    render(<OpendocViewer file={fileFrom(bytes, 'actually-docx.doc')} fonts={testFonts()} />)
    expect(await screen.findByText('OOXML bytes named as doc')).toBeInTheDocument()
    expect(screen.queryByText(/Skipped content/)).not.toBeInTheDocument()
  })

  it('refuses an unreadable legacy compound file', async () => {
    const bytes = loadFixture('legacy-basic.doc').slice(0, 100)
    render(<OpendocViewer file={fileFrom(bytes, 'broken.doc')} fonts={testFonts()} />)
    expect(
      await screen.findByText(/This file is not a readable legacy \.doc document/),
    ).toBeInTheDocument()
    expect(screen.getByRole('alert')).toBeInTheDocument()
    expect(screen.queryByRole('document')).not.toBeInTheDocument()
  })
})

describe('OpendocViewer legacy picture drawing', () => {
  it('draws anchored pictures with stored rotations across the reference image box', async () => {
    const file = fileFrom(
      loadFixture('legacy-anchored-picture-rotation.doc'),
      'legacy-anchored-picture-rotation.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(
      await screen.findByText('Legacy anchored rotation behind this text.'),
    ).toBeInTheDocument()
    const page = document.querySelector<HTMLElement>('[data-page="1"]')!
    const pictures = Array.from(page.querySelectorAll<HTMLImageElement>('img'))
    expect(pictures).toHaveLength(3)
    for (const picture of pictures) expect(picture.style.transform).toBe('')
    const angled = pictures.find(
      (picture) => Math.abs(parseFloat(picture.style.left) - 196.725) <= 0.5,
    )!
    expect(angled).toBeDefined()
    expect(parseFloat(angled.style.width)).toBeCloseTo(114.6, 1)
    expect(parseFloat(angled.style.height)).toBeCloseTo(114.6, 1)
  })

  it('draws anchored pictures with stored rotations and crops at the reference crop area', async () => {
    const file = fileFrom(
      loadFixture('legacy-anchored-picture-crop-rotation.doc'),
      'legacy-anchored-picture-crop-rotation.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Legacy cropped rotation behind this text.')).toBeInTheDocument()
    const page = document.querySelector<HTMLElement>('[data-page="1"]')!
    const pictures = Array.from(page.querySelectorAll<HTMLImageElement>('img'))
    const cropped = pictures.find(
      (picture) =>
        parseFloat(picture.style.left) > 300 && picture.style.clipPath.includes('25.0381'),
    )!
    expect(cropped).toBeDefined()
    expect(cropped.style.transform).toBe('')
    expect(parseFloat(cropped.style.width)).toBeCloseTo(229.55, 1)
    expect(parseFloat(cropped.style.height)).toBeCloseTo(229.55, 1)
    expect(cropped.style.clipPath).toContain('25.0381')
  })

  it('draws inline pictures with stored rotations across the reference image box', async () => {
    const file = fileFrom(
      loadFixture('legacy-inline-picture-rotation.doc'),
      'legacy-inline-picture-rotation.doc',
    )
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before inline rotated pictures.')).toBeInTheDocument()
    const page = document.querySelector<HTMLElement>('[data-page="1"]')!
    const pictures = Array.from(page.querySelectorAll<HTMLImageElement>('img'))
    expect(pictures).toHaveLength(4)
    for (const picture of pictures) expect(picture.style.transform).toBe('')
    expect(parseFloat(pictures[2].style.width)).toBeCloseTo(114.6, 1)
    expect(parseFloat(pictures[2].style.height)).toBeCloseTo(114.6, 1)
  })

  it('draws legacy vertically flipped pictures in the reference orientation', async () => {
    const file = fileFrom(loadFixture('legacy-picture-flips.doc'), 'legacy-picture-flips.doc')
    render(<OpendocViewer file={file} fonts={testFonts()} />)
    expect(await screen.findByText('Before flipped pictures.')).toBeInTheDocument()
    const page = document.querySelector<HTMLElement>('[data-page="1"]')!
    const pictures = Array.from(page.querySelectorAll<HTMLImageElement>('img'))
    const vertical = pictures.find(
      (picture) =>
        Math.abs(parseFloat(picture.style.left) - 108.69) <= 0.5 &&
        Math.abs(parseFloat(picture.style.top) - 182.05) <= 0.5,
    )!
    expect(vertical).toBeDefined()
    expect(vertical.style.transform).toBe('')
    expect(parseFloat(vertical.style.width)).toBeCloseTo(72.05, 1)
    expect(parseFloat(vertical.style.height)).toBeCloseTo(36.05, 1)
  })
})
