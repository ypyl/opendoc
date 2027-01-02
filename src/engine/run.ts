import { isCompoundFile } from '../doc/cfb'
import { readDoc } from '../doc/read'
import { noticeText } from '../docx/notices'
import { readDocx } from '../docx/read'
import type { ImageAsset, Notice } from '../docx/model'
import { createFontSet, type FontSource } from '../fonts/ttf'
import { layoutPages } from '../layout/layout'
import type { Page } from '../layout/types'
import { isZip } from '../zip/zip'

export type EngineFont = {
  family: string
  bold?: boolean
  italic?: boolean
  bytes: ArrayBuffer | Uint8Array
}

export type LayoutResult = {
  pages: Page[]
  notices: Notice[]
  assets: ImageAsset[]
}

/**
 * Read and lay out one Word document (.docx or legacy .doc). Runs inside the
 * Web Worker and directly in Node tests; it never touches the DOM.
 */
export async function layoutDocument(
  bytes: Uint8Array,
  fonts: EngineFont[],
): Promise<LayoutResult> {
  const fontSources: FontSource[] = fonts.map((font) => ({
    family: font.family,
    bold: font.bold ?? false,
    italic: font.italic ?? false,
    bytes: font.bytes instanceof Uint8Array ? font.bytes : new Uint8Array(font.bytes),
  }))
  const fontSet = createFontSet(fontSources)
  const read = isZip(bytes)
    ? await readDocx(bytes)
    : isCompoundFile(bytes)
      ? readDoc(bytes)
      : await readDocx(bytes)
  const pages = layoutPages(read.document, fontSet)
  const notices = read.notices.map(({ kind, count }) => ({
    kind,
    count,
    text: noticeText(kind, count),
  }))
  return { pages, notices, assets: read.document.assets }
}
