import { existsSync, readFileSync, readdirSync } from 'node:fs'
import { dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import type { EngineFont } from '../engine/run'
import type { Page } from '../layout/types'

export const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '../..')

export const TOLERANCE_PT = 0.5

export type ReferenceSpan = {
  text: string
  xPt: number
  font: string
  sizePt: number
  flags: number
  baselineShiftPt?: number
}
export type ReferenceLine = {
  text: string
  xPt: number
  baselinePt: number
  spans: ReferenceSpan[]
}
export type ReferenceImage = {
  xPt: number
  yPt: number
  widthPt: number
  heightPt: number
}
export type ReferencePage = {
  number: number
  widthPt: number
  heightPt: number
  lines: ReferenceLine[]
  images?: ReferenceImage[]
}
export type Reference = {
  fixture: string
  oracle: string
  fonts: string[]
  generatedBy: string
  pages: ReferencePage[]
}

export function loadFonts(): EngineFont[] {
  const dir = resolve(ROOT, 'fixtures/fonts/carlito')
  const files: Array<[string, boolean, boolean]> = [
    ['Carlito-Regular.ttf', false, false],
    ['Carlito-Bold.ttf', true, false],
    ['Carlito-Italic.ttf', false, true],
    ['Carlito-BoldItalic.ttf', true, true],
  ]
  const liberationDir = resolve(ROOT, 'fixtures/fonts/liberation')
  const liberationSets: Array<[string, string[]]> = [
    ['LiberationSerif', ['Times New Roman', 'Liberation Serif', 'Times']],
    [
      'LiberationSans',
      ['Arial', 'Liberation Sans', 'Tahoma', 'Verdana', 'Segoe UI', 'Helvetica', 'Trebuchet MS'],
    ],
    ['LiberationSansNarrow', ['Arial Narrow', 'Liberation Sans Narrow']],
  ]
  return [
    ...files.flatMap(([file, bold, italic]) => {
      const bytes = readFileSync(resolve(dir, file))
      return ['Calibri', 'Carlito'].map((family) => ({ family, bold, italic, bytes }))
    }),
    ...liberationSets.flatMap(([name, families]) =>
      files.flatMap(([styleFile, bold, italic]) => {
        const file = styleFile.replace('Carlito', name)
        const bytes = readFileSync(resolve(liberationDir, file))
        return families.map((family) => ({ family, bold, italic, bytes }))
      }),
    ),
  ]
}

export function loadFixture(name: string): Uint8Array {
  const folders = readdirSync(resolve(ROOT, 'fixtures'), { withFileTypes: true })
    .filter((entry) => entry.isDirectory() && entry.name.startsWith('phase-'))
    .map((entry) => entry.name)
    .sort()
  for (const phase of folders) {
    const path = resolve(ROOT, 'fixtures', phase, name)
    if (existsSync(path)) return new Uint8Array(readFileSync(path))
  }
  throw new Error(`no fixture ${name} in fixtures/phase-*`)
}

export function loadReference(name: string): Reference {
  const stem = name.replace(/\.(docx|doc)$/i, '')
  return JSON.parse(
    readFileSync(resolve(ROOT, 'fixtures/reference', `${stem}.json`), 'utf8'),
  ) as Reference
}

export function replaceLegacyFieldToken(
  bytes: Uint8Array,
  sourceInstruction: string,
  token: string,
): Uint8Array {
  const target = ` ${token}`.padEnd(sourceInstruction.length, ' ')
  if (target.length !== sourceInstruction.length) {
    throw new Error(`token ${token} does not fit ${sourceInstruction.length} characters`)
  }
  const utf16 = (value: string): Uint8Array => {
    const out = new Uint8Array(value.length * 2)
    for (let index = 0; index < value.length; index += 1) {
      const code = value.charCodeAt(index)
      out[index * 2] = code & 0xff
      out[index * 2 + 1] = code >> 8
    }
    return out
  }
  const needle = utf16(sourceInstruction)
  let at = -1
  outer: for (let index = 0; index + needle.length <= bytes.length; index += 1) {
    for (let offset = 0; offset < needle.length; offset += 1) {
      if (bytes[index + offset] !== needle[offset]) continue outer
    }
    at = index
    break
  }
  if (at < 0) throw new Error(`instruction ${sourceInstruction.trim()} not found`)
  const copy = bytes.slice()
  copy.set(utf16(target), at)
  return copy
}

export type DisplayLine = {
  text: string
  xPt: number
  baselinePt: number
  fragments: Page['fragments']
}

/** Rebuild logical lines from a page's positioned fragments the way the extractor groups PDF spans. */
export function pageLines(page: Page): DisplayLine[] {
  const sorted = [...page.fragments].sort((a, b) => a.baselinePt - b.baselinePt || a.xPt - b.xPt)
  const groups: DisplayLine[] = []
  for (const fragment of sorted) {
    const last = groups[groups.length - 1]
    if (last && Math.abs(last.baselinePt - fragment.baselinePt) <= 0.01) {
      last.fragments.push(fragment)
      last.text = joinText(last)
    } else {
      groups.push({
        text: fragment.text,
        xPt: fragment.xPt,
        baselinePt: fragment.baselinePt,
        fragments: [fragment],
      })
    }
  }
  return groups.map((line) => ({
    ...line,
    xPt: Math.min(...line.fragments.map((fragment) => fragment.xPt)),
    text: joinText(line),
    fragments: [...line.fragments].sort((a, b) => a.xPt - b.xPt),
  }))
}

function joinText(line: DisplayLine): string {
  const fragments = [...line.fragments].sort((a, b) => a.xPt - b.xPt)
  let text = ''
  let lastEnd: number | undefined
  for (const fragment of fragments) {
    const piece = fragment.text
    if (text && piece && !/\s$/.test(text) && !/^\s/.test(piece) && lastEnd !== undefined) {
      if (fragment.xPt - lastEnd > 1.0) text += ' '
    }
    text += piece
    lastEnd = fragment.xPt + fragment.widthPt
  }
  return text.replace(/\s+/g, ' ').trim()
}

export type LayoutMismatch = {
  page: number
  line: number
  what: string
  expected: string
  actual: string
}

export function comparePages(pages: Page[], reference: Reference): LayoutMismatch[] {
  const mismatches: LayoutMismatch[] = []
  const add = (page: number, line: number, what: string, expected: string, actual: string) => {
    if (mismatches.length < 40) mismatches.push({ page, line, what, expected, actual })
  }
  if (pages.length !== reference.pages.length) {
    add(0, 0, 'page count', String(reference.pages.length), String(pages.length))
  }
  const pageCount = Math.min(pages.length, reference.pages.length)
  for (let p = 0; p < pageCount; p += 1) {
    const page = pages[p]
    const refPage = reference.pages[p]
    if (
      Math.abs(page.widthPt - refPage.widthPt) > 0.1 ||
      Math.abs(page.heightPt - refPage.heightPt) > 0.1
    ) {
      add(
        refPage.number,
        0,
        'page size',
        `${refPage.widthPt}x${refPage.heightPt}`,
        `${page.widthPt}x${page.heightPt}`,
      )
    }
    const lines = pageLines(page)
    if (lines.length !== refPage.lines.length) {
      add(refPage.number, 0, 'line count', String(refPage.lines.length), String(lines.length))
    }
    const lineCount = Math.min(lines.length, refPage.lines.length)
    for (let i = 0; i < lineCount; i += 1) {
      const got = lines[i]
      const want = refPage.lines[i]
      if (got.text !== want.text) {
        add(refPage.number, i + 1, 'text', want.text, got.text)
      }
      if (Math.abs(got.baselinePt - want.baselinePt) > TOLERANCE_PT) {
        add(
          refPage.number,
          i + 1,
          'baseline',
          `${want.baselinePt} (${want.text.slice(0, 30)})`,
          `${got.baselinePt.toFixed(2)} (${got.text.slice(0, 30)})`,
        )
      }
      if (Math.abs(got.xPt - want.xPt) > TOLERANCE_PT) {
        add(
          refPage.number,
          i + 1,
          'x',
          `${want.xPt} (${want.text.slice(0, 30)})`,
          `${got.xPt.toFixed(2)} (${got.text.slice(0, 30)})`,
        )
      }
    }
  }
  return mismatches
}

export function compareImages(pages: Page[], reference: Reference): LayoutMismatch[] {
  const mismatches: LayoutMismatch[] = []
  const add = (page: number, index: number, what: string, expected: string, actual: string) => {
    if (mismatches.length < 40) mismatches.push({ page, line: index, what, expected, actual })
  }
  if (pages.length !== reference.pages.length) {
    add(0, 0, 'page count', String(reference.pages.length), String(pages.length))
  }
  const pageCount = Math.min(pages.length, reference.pages.length)
  for (let p = 0; p < pageCount; p += 1) {
    const ours = [...pages[p].images].sort((a, b) => a.topPt - b.topPt || a.xPt - b.xPt)
    const ref = [...(reference.pages[p].images ?? [])].sort(
      (a, b) => a.yPt - b.yPt || a.xPt - b.xPt,
    )
    if (ours.length !== ref.length) {
      add(reference.pages[p].number, 0, 'image count', String(ref.length), String(ours.length))
    }
    const count = Math.min(ours.length, ref.length)
    for (let i = 0; i < count; i += 1) {
      const got = ours[i]
      const want = ref[i]
      const checks: Array<[string, number, number]> = [
        ['image x', want.xPt, got.xPt],
        ['image y', want.yPt, got.topPt],
        ['image width', want.widthPt, got.widthPt],
        ['image height', want.heightPt, got.heightPt],
      ]
      for (const [what, expected, actual] of checks) {
        if (Math.abs(expected - actual) > TOLERANCE_PT) {
          add(reference.pages[p].number, i + 1, what, String(expected), actual.toFixed(2))
        }
      }
    }
  }
  return mismatches
}
