/**
 * Build tiny .docx files in memory for unit tests. Entries are stored (method 0)
 * so no compression is needed; the reader still handles the deflate path in
 * its own test.
 */

export type ZipInput = { name: string; data: string | Uint8Array }

let crcTable: Uint32Array | undefined

function crc32(bytes: Uint8Array): number {
  if (!crcTable) {
    crcTable = new Uint32Array(256)
    for (let n = 0; n < 256; n += 1) {
      let c = n
      for (let k = 0; k < 8; k += 1) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
      crcTable[n] = c >>> 0
    }
  }
  let crc = 0xffffffff
  for (let i = 0; i < bytes.length; i += 1) crc = crcTable[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8)
  return (crc ^ 0xffffffff) >>> 0
}

/** Write a stored zip archive with fixed timestamps. */
export function buildZip(entries: ZipInput[]): Uint8Array {
  const encoder = new TextEncoder()
  const localParts: Uint8Array[] = []
  const centralParts: Uint8Array[] = []
  let offset = 0
  const writeU16 = (view: DataView, at: number, value: number) => view.setUint16(at, value, true)
  const writeU32 = (view: DataView, at: number, value: number) =>
    view.setUint32(at, value >>> 0, true)

  for (const entry of entries) {
    const name = encoder.encode(entry.name)
    const data = typeof entry.data === 'string' ? encoder.encode(entry.data) : entry.data
    const crc = crc32(data)

    const local = new Uint8Array(30 + name.length)
    const lv = new DataView(local.buffer)
    writeU32(lv, 0, 0x04034b50)
    writeU16(lv, 4, 20)
    writeU16(lv, 6, 0x0800)
    writeU16(lv, 8, 0)
    writeU16(lv, 10, 0)
    writeU16(lv, 12, 0)
    writeU32(lv, 14, crc)
    writeU32(lv, 18, data.length)
    writeU32(lv, 22, data.length)
    writeU16(lv, 26, name.length)
    writeU16(lv, 28, 0)
    local.set(name, 30)
    localParts.push(local, data)

    const central = new Uint8Array(46 + name.length)
    const cv = new DataView(central.buffer)
    writeU32(cv, 0, 0x02014b50)
    writeU16(cv, 4, 20)
    writeU16(cv, 6, 20)
    writeU16(cv, 8, 0x0800)
    writeU16(cv, 10, 0)
    writeU16(cv, 12, 0)
    writeU16(cv, 14, 0)
    writeU32(cv, 16, crc)
    writeU32(cv, 20, data.length)
    writeU32(cv, 24, data.length)
    writeU16(cv, 28, name.length)
    writeU32(cv, 42, offset)
    central.set(name, 46)
    centralParts.push(central)

    offset += local.length + data.length
  }

  const directory = new Uint8Array(centralParts.reduce((sum, part) => sum + part.length, 0))
  let at = 0
  for (const part of centralParts) {
    directory.set(part, at)
    at += part.length
  }
  const eocd = new Uint8Array(22)
  const ev = new DataView(eocd.buffer)
  writeU32(ev, 0, 0x06054b50)
  writeU16(ev, 8, entries.length)
  writeU16(ev, 10, entries.length)
  writeU32(ev, 12, directory.length)
  writeU32(ev, 16, offset)

  const out = new Uint8Array(offset + directory.length + eocd.length)
  let outAt = 0
  for (const part of localParts) {
    out.set(part, outAt)
    outAt += part.length
  }
  out.set(directory, outAt)
  outAt += directory.length
  out.set(eocd, outAt)
  return out
}

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

export const DEFAULT_STYLES =
  XML +
  '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
  '<w:docDefaults>' +
  '<w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr></w:rPrDefault>' +
  '<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault>' +
  '</w:docDefaults>' +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  '</w:styles>'

export type BuilderImage = {
  id: string
  bytes: Uint8Array
  extension?: 'png' | 'jpeg' | 'svg' | 'ico' | 'avif'
}

export type BuilderSection = {
  blocks: string
  widthTwips?: number
  heightTwips?: number
  margins?: { top?: number; right?: number; bottom?: number; left?: number }
  headerDistanceTwips?: number
  footerDistanceTwips?: number
  headerVariants?: Array<{ type: string; xml: string }>
  footerVariants?: Array<{ type: string; xml: string }>
  differentFirstPage?: boolean
  breakType?: string
  sectExtra?: string
  sectionBreakPPr?: string
  sectionBreakText?: string
}

export type DocxOptions = {
  body?: string
  sections?: BuilderSection[]
  styles?: string
  numberingXml?: string
  images?: BuilderImage[]
  headerXml?: string
  headerType?: string
  footerXml?: string
  footerType?: string
  headerVariants?: Array<{ type: string; xml: string }>
  footerVariants?: Array<{ type: string; xml: string }>
  differentFirstPage?: boolean
  evenAndOddHeaders?: boolean
  settingsXml?: string
  themeXml?: string
  widthTwips?: number
  heightTwips?: number
  margins?: { top?: number; right?: number; bottom?: number; left?: number }
  headerDistanceTwips?: number
  footerDistanceTwips?: number
  sectExtra?: string
  extraEntries?: ZipInput[]
}

/** Build a minimal single-section .docx around the given body XML. */
export function buildDocx(options: DocxOptions): Uint8Array {
  if (options.sections) return buildSectionsDocx(options)
  const width = options.widthTwips ?? 11906
  const height = options.heightTwips ?? 16838
  const margins = { top: 1440, right: 1440, bottom: 1440, left: 1440, ...(options.margins ?? {}) }
  const headers =
    options.headerVariants ??
    (options.headerXml ? [{ type: options.headerType ?? 'default', xml: options.headerXml }] : [])
  const footers =
    options.footerVariants ??
    (options.footerXml ? [{ type: options.footerType ?? 'default', xml: options.footerXml }] : [])
  let nextRel = 3
  const headerParts = headers.map((part, index) => ({
    ...part,
    relId: `rId${nextRel++}`,
    path: `header${index + 1}.xml`,
  }))
  const footerParts = footers.map((part, index) => ({
    ...part,
    relId: `rId${nextRel++}`,
    path: `footer${index + 1}.xml`,
  }))
  const settingsXml =
    options.settingsXml ??
    (options.evenAndOddHeaders
      ? XML +
        '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:evenAndOddHeaders/></w:settings>'
      : undefined)
  const settingsRelId = settingsXml ? `rId${nextRel++}` : undefined
  const themeRelId = options.themeXml ? `rId${nextRel++}` : undefined
  const headerReference = headerParts
    .map((part) => `<w:headerReference w:type="${part.type}" r:id="${part.relId}"/>`)
    .join('')
  const footerReference = footerParts
    .map((part) => `<w:footerReference w:type="${part.type}" r:id="${part.relId}"/>`)
    .join('')
  const sect =
    '<w:sectPr>' +
    headerReference +
    footerReference +
    `<w:pgSz w:w="${width}" w:h="${height}"/>` +
    `<w:pgMar w:top="${margins.top}" w:right="${margins.right}" w:bottom="${margins.bottom}" w:left="${margins.left}" w:header="${options.headerDistanceTwips ?? 708}" w:footer="${options.footerDistanceTwips ?? 708}" w:gutter="0"/>` +
    (options.differentFirstPage ? '<w:titlePg/>' : '') +
    (options.sectExtra ?? '') +
    '</w:sectPr>'
  const contentTypes =
    XML +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
    (options.numberingXml
      ? '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
      : '') +
    (options.images?.some((image) => (image.extension ?? 'png') === 'png')
      ? '<Default Extension="png" ContentType="image/png"/>'
      : '') +
    (options.images?.some((image) => image.extension === 'jpeg')
      ? '<Default Extension="jpeg" ContentType="image/jpeg"/>'
      : '') +
    (options.images?.some((image) => image.extension === 'svg')
      ? '<Default Extension="svg" ContentType="image/svg+xml"/>'
      : '') +
    (options.images?.some((image) => image.extension === 'ico')
      ? '<Default Extension="ico" ContentType="image/x-icon"/>'
      : '') +
    (options.images?.some((image) => image.extension === 'avif')
      ? '<Default Extension="avif" ContentType="image/avif"/>'
      : '') +
    (options.images?.some((image) => (image.extension ?? 'png') === 'png')
      ? '<Default Extension="png" ContentType="image/png"/>'
      : '') +
    (options.images?.some((image) => image.extension === 'jpeg')
      ? '<Default Extension="jpeg" ContentType="image/jpeg"/>'
      : '') +
    headerParts
      .map(
        (part) =>
          `<Override PartName="/word/${part.path}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`,
      )
      .join('') +
    footerParts
      .map(
        (part) =>
          `<Override PartName="/word/${part.path}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>`,
      )
      .join('') +
    (settingsXml
      ? '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
      : '') +
    (options.themeXml
      ? '<Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
      : '') +
    '</Types>'
  const packageRels =
    XML +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
    '</Relationships>'
  const documentRels =
    XML +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
    (options.numberingXml
      ? '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>'
      : '') +
    headerParts
      .map(
        (part) =>
          `<Relationship Id="${part.relId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="${part.path}"/>`,
      )
      .join('') +
    footerParts
      .map(
        (part) =>
          `<Relationship Id="${part.relId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="${part.path}"/>`,
      )
      .join('') +
    (settingsRelId
      ? `<Relationship Id="${settingsRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>`
      : '') +
    (themeRelId
      ? `<Relationship Id="${themeRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>`
      : '') +
    (options.images ?? [])
      .map(
        (image) =>
          `<Relationship Id="${image.id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${image.id}.${image.extension ?? 'png'}"/>`,
      )
      .join('') +
    '</Relationships>'
  const document =
    XML +
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    `<w:body>${options.body ?? ''}${sect}</w:body></w:document>`
  return buildZip([
    { name: '[Content_Types].xml', data: contentTypes },
    { name: '_rels/.rels', data: packageRels },
    { name: 'word/document.xml', data: document },
    { name: 'word/_rels/document.xml.rels', data: documentRels },
    { name: 'word/styles.xml', data: options.styles ?? DEFAULT_STYLES },
    ...(options.numberingXml ? [{ name: 'word/numbering.xml', data: options.numberingXml }] : []),
    ...(options.images ?? []).map((image) => ({
      name: `word/media/${image.id}.${image.extension ?? 'png'}`,
      data: image.bytes,
    })),
    ...headerParts.map((part) => ({ name: `word/${part.path}`, data: part.xml })),
    ...footerParts.map((part) => ({ name: `word/${part.path}`, data: part.xml })),
    ...(settingsXml ? [{ name: 'word/settings.xml', data: settingsXml }] : []),
    ...(options.themeXml ? [{ name: 'word/theme/theme1.xml', data: options.themeXml }] : []),
    ...(options.extraEntries ?? []),
  ])
}

function buildSectionsDocx(options: DocxOptions): Uint8Array {
  const sections = options.sections ?? []
  let nextRel = 3
  let headerCount = 0
  let footerCount = 0
  const headerPartsBySection = sections.map((section) =>
    (section.headerVariants ?? []).map((part) => ({
      ...part,
      relId: `rId${nextRel++}`,
      path: `header${(headerCount += 1)}.xml`,
    })),
  )
  const footerPartsBySection = sections.map((section) =>
    (section.footerVariants ?? []).map((part) => ({
      ...part,
      relId: `rId${nextRel++}`,
      path: `footer${(footerCount += 1)}.xml`,
    })),
  )
  const settingsXml =
    options.settingsXml ??
    (options.evenAndOddHeaders
      ? XML +
        '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:evenAndOddHeaders/></w:settings>'
      : undefined)
  const settingsRelId = settingsXml ? `rId${nextRel++}` : undefined
  const sectionProperties = (index: number, isLast: boolean): string => {
    const section = sections[index]
    const width = section.widthTwips ?? 11906
    const height = section.heightTwips ?? 16838
    const margins = {
      top: 1440,
      right: 1440,
      bottom: 1440,
      left: 1440,
      ...(section.margins ?? {}),
    }
    return (
      '<w:sectPr>' +
      headerPartsBySection[index]
        .map((part) => `<w:headerReference w:type="${part.type}" r:id="${part.relId}"/>`)
        .join('') +
      footerPartsBySection[index]
        .map((part) => `<w:footerReference w:type="${part.type}" r:id="${part.relId}"/>`)
        .join('') +
      (isLast
        ? section.breakType
          ? `<w:type w:val="${section.breakType}"/>`
          : ''
        : `<w:type w:val="${section.breakType ?? 'nextPage'}"/>`) +
      (section.sectExtra ?? '') +
      `<w:pgSz w:w="${width}" w:h="${height}"/>` +
      `<w:pgMar w:top="${margins.top}" w:right="${margins.right}" w:bottom="${margins.bottom}" w:left="${margins.left}" w:header="${section.headerDistanceTwips ?? 708}" w:footer="${section.footerDistanceTwips ?? 708}" w:gutter="0"/>` +
      (section.differentFirstPage ? '<w:titlePg/>' : '') +
      '</w:sectPr>'
    )
  }
  const body = sections
    .map((section, index) => {
      if (index === sections.length - 1) return section.blocks
      return (
        section.blocks +
        `<w:p><w:pPr>${section.sectionBreakPPr ?? ''}${sectionProperties(index, false)}</w:pPr>` +
        `${section.sectionBreakText ? textRun(section.sectionBreakText) : ''}</w:p>`
      )
    })
    .join('')
  const finalSect =
    sections.length > 0 ? sectionProperties(sections.length - 1, true) : '<w:sectPr/>'
  const allHeaderParts = headerPartsBySection.flat()
  const allFooterParts = footerPartsBySection.flat()
  const contentTypes =
    XML +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
    (options.numberingXml
      ? '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
      : '') +
    allHeaderParts
      .map(
        (part) =>
          `<Override PartName="/word/${part.path}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`,
      )
      .join('') +
    allFooterParts
      .map(
        (part) =>
          `<Override PartName="/word/${part.path}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>`,
      )
      .join('') +
    (settingsXml
      ? '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
      : '') +
    '</Types>'
  const packageRels =
    XML +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
    '</Relationships>'
  const documentRels =
    XML +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
    (options.numberingXml
      ? '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>'
      : '') +
    allHeaderParts
      .map(
        (part) =>
          `<Relationship Id="${part.relId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="${part.path}"/>`,
      )
      .join('') +
    allFooterParts
      .map(
        (part) =>
          `<Relationship Id="${part.relId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="${part.path}"/>`,
      )
      .join('') +
    (settingsRelId
      ? `<Relationship Id="${settingsRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>`
      : '') +
    (options.images ?? [])
      .map(
        (image) =>
          `<Relationship Id="${image.id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${image.id}.${image.extension ?? 'png'}"/>`,
      )
      .join('') +
    '</Relationships>'
  const document =
    XML +
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    `<w:body>${body}${finalSect}</w:body></w:document>`
  return buildZip([
    { name: '[Content_Types].xml', data: contentTypes },
    { name: '_rels/.rels', data: packageRels },
    { name: 'word/document.xml', data: document },
    { name: 'word/_rels/document.xml.rels', data: documentRels },
    { name: 'word/styles.xml', data: options.styles ?? DEFAULT_STYLES },
    ...(options.numberingXml ? [{ name: 'word/numbering.xml', data: options.numberingXml }] : []),
    ...(options.images ?? []).map((image) => ({
      name: `word/media/${image.id}.${image.extension ?? 'png'}`,
      data: image.bytes,
    })),
    ...allHeaderParts.map((part) => ({ name: `word/${part.path}`, data: part.xml })),
    ...allFooterParts.map((part) => ({ name: `word/${part.path}`, data: part.xml })),
    ...(settingsXml ? [{ name: 'word/settings.xml', data: settingsXml }] : []),
  ])
}

export function textRun(text: string, rPr = ''): string {
  return `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`
}

export function textParagraph(text: string, pPr = '', rPr = ''): string {
  return `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${textRun(text, rPr)}</w:p>`
}

export function tableCell(content: string, tcPr = ''): string {
  return `<w:tc>${tcPr ? `<w:tcPr>${tcPr}</w:tcPr>` : ''}${content}</w:tc>`
}

export function tableRow(cells: string[], trPr = ''): string {
  return `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${cells.join('')}</w:tr>`
}

export function tableXml(
  rows: string[],
  options: { grid?: number[]; tblPr?: string } = {},
): string {
  const grid = options.grid
    ? `<w:tblGrid>${options.grid.map((width) => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>`
    : ''
  const props = options.tblPr ? `<w:tblPr>${options.tblPr}</w:tblPr>` : ''
  return `<w:tbl>${props}${grid}${rows.join('')}</w:tbl>`
}

export type BuilderListLevel = {
  format?: string
  text?: string
  start?: number
  left?: number
  hanging?: number
  firstLine?: number
  suff?: string
  legal?: boolean
  pictureBullet?: boolean
  rPr?: string
}

export type BuilderAbstractNumbering = { id: number; levels: BuilderListLevel[] }

export type BuilderNumbering = {
  id: number
  abstractId: number
  overrides?: Array<{ ilvl: number; start?: number; level?: BuilderListLevel }>
}

function attrEscape(value: string): string {
  return value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;')
}

function builderLevelXml(level: BuilderListLevel, ilvl: number): string {
  const ind: string[] = []
  if (level.left !== undefined) ind.push(`w:left="${level.left}"`)
  if (level.hanging !== undefined) ind.push(`w:hanging="${level.hanging}"`)
  if (level.firstLine !== undefined) ind.push(`w:firstLine="${level.firstLine}"`)
  return (
    `<w:lvl w:ilvl="${ilvl}">` +
    `<w:start w:val="${level.start ?? 1}"/>` +
    `<w:numFmt w:val="${level.format ?? 'decimal'}"/>` +
    (level.legal ? '<w:isLgl/>' : '') +
    (level.pictureBullet ? '<w:lvlPicBulletId w:val="0"/>' : '') +
    `<w:suff w:val="${level.suff ?? 'tab'}"/>` +
    `<w:lvlText w:val="${attrEscape(level.text ?? '%1.')}"/>` +
    '<w:lvlJc w:val="left"/>' +
    (ind.length > 0 ? `<w:pPr><w:ind ${ind.join(' ')}/></w:pPr>` : '') +
    (level.rPr ? `<w:rPr>${level.rPr}</w:rPr>` : '') +
    '</w:lvl>'
  )
}

export function listNumberingXml(options: {
  abstracts: BuilderAbstractNumbering[]
  nums: BuilderNumbering[]
}): string {
  const abstracts = options.abstracts
    .map(
      (entry) =>
        `<w:abstractNum w:abstractNumId="${entry.id}">` +
        entry.levels.map((level, ilvl) => builderLevelXml(level, ilvl)).join('') +
        '</w:abstractNum>',
    )
    .join('')
  const nums = options.nums
    .map((entry) => {
      const overrides = (entry.overrides ?? [])
        .map((override) => {
          const parts: string[] = []
          if (override.start !== undefined) {
            parts.push(`<w:startOverride w:val="${override.start}"/>`)
          }
          if (override.level) parts.push(builderLevelXml(override.level, override.ilvl))
          return `<w:lvlOverride w:ilvl="${override.ilvl}">${parts.join('')}</w:lvlOverride>`
        })
        .join('')
      return (
        `<w:num w:numId="${entry.id}">` +
        `<w:abstractNumId w:val="${entry.abstractId}"/>` +
        overrides +
        '</w:num>'
      )
    })
    .join('')
  return (
    XML +
    '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    abstracts +
    nums +
    '</w:numbering>'
  )
}

export function listParagraph(
  text: string,
  options: {
    numId?: number | string
    ilvl?: number
    pPr?: string
    rPr?: string
  } = {},
): string {
  const numPr = `<w:numPr><w:ilvl w:val="${options.ilvl ?? 0}"/><w:numId w:val="${options.numId ?? 1}"/></w:numPr>`
  return textParagraph(text, `${numPr}${options.pPr ?? ''}`, options.rPr ?? '')
}

export function headerFooterXml(kind: 'header' | 'footer', content: string): string {
  const root = kind === 'header' ? 'hdr' : 'ftr'
  return (
    XML +
    `<w:${root} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
    content +
    `</w:${root}>`
  )
}

export function drawingTextBoxXml(text?: string, options: { bold?: boolean } = {}): string {
  const content = text
    ? `<w:p><w:r>${options.bold ? '<w:rPr><w:b/></w:rPr>' : ''}<w:t>${text}</w:t></w:r></w:p>`
    : ''
  return (
    '<w:r><w:drawing>' +
    '<wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
    '<wp:extent cx="914400" cy="457200"/><wp:docPr id="1" name="Text box"/>' +
    '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
    '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
    `<wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx>` +
    '</wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
  )
}

export function vmlTextBoxXml(text?: string): string {
  const content = text ? `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>` : ''
  return (
    '<w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml">' +
    '<v:shape style="width:72pt;height:36pt"><v:textbox>' +
    `<w:txbxContent>${content}</w:txbxContent>` +
    '</v:textbox></v:shape></w:pict></w:r>'
  )
}

export function simpleField(instruction: string, result: string): string {
  return `<w:fldSimple w:instr=" ${instruction} "><w:r><w:t>${result}</w:t></w:r></w:fldSimple>`
}

export function complexField(instruction: string, result: string): string {
  return (
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
    `<w:r><w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r>` +
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
    `<w:r><w:t>${result}</w:t></w:r>` +
    '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
  )
}

export function pngStub(): Uint8Array {
  return new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 0])
}

export function jpegStub(): Uint8Array {
  return new Uint8Array([0xff, 0xd8, 0xff, 0xe0, 0, 0, 0, 0])
}

export type BuilderPictureCrop = {
  left?: number
  right?: number
  top?: number
  bottom?: number
}

function pictureCropAndRotationXml(
  crop: BuilderPictureCrop | undefined,
  rotation: number | undefined,
  flipH = false,
  flipV = false,
): { srcRect: string; rot: string } {
  const srcRect = crop
    ? `<a:srcRect l="${crop.left ?? 0}" r="${crop.right ?? 0}" t="${crop.top ?? 0}" b="${crop.bottom ?? 0}"/>`
    : ''
  const rot =
    (rotation ? ` rot="${rotation * 60000}"` : '') +
    (flipH ? ' flipH="1"' : '') +
    (flipV ? ' flipV="1"' : '')
  return { srcRect, rot }
}

export function inlinePictureXml(
  relId: string,
  options: {
    cx?: number
    cy?: number
    description?: string
    name?: string
    id?: number
    crop?: BuilderPictureCrop
    rotation?: number
    flipH?: boolean
    flipV?: boolean
    effectXml?: string
  } = {},
): string {
  const cx = options.cx ?? 457200
  const cy = options.cy ?? 228600
  const name = options.name ?? 'Picture 1'
  const description = options.description ?? 'Test picture'
  const id = options.id ?? 1
  const { srcRect, rot } = pictureCropAndRotationXml(
    options.crop,
    options.rotation,
    options.flipH,
    options.flipV,
  )
  return (
    '<w:r><w:drawing>' +
    '<wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
    'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" ' +
    'distT="0" distB="0" distL="0" distR="0">' +
    `<wp:extent cx="${cx}" cy="${cy}"/>` +
    `<wp:docPr id="${id}" name="${name}" descr="${description}"/>` +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<pic:pic><pic:nvPicPr>' +
    `<pic:cNvPr id="${id}" name="${name}" descr="${description}"/><pic:cNvPicPr/>` +
    '</pic:nvPicPr>' +
    `<pic:blipFill><a:blip r:embed="${relId}"/>${srcRect}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm${rot}><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
    (options.effectXml ?? '') +
    '</pic:spPr>' +
    '</pic:pic></a:graphicData></a:graphic>' +
    '</wp:inline></w:drawing></w:r>'
  )
}

export type BuilderAnchorOptions = {
  cx?: number
  cy?: number
  description?: string
  name?: string
  id?: number
  behindDoc?: boolean
  wrap?: 'none' | 'square' | 'tight' | 'topBottom' | 'through'
  distT?: number
  distB?: number
  distL?: number
  distR?: number
  squareWrapText?: string
  wrapPolygon?: Array<{ x: number; y: number }>
  hRelative?: string
  hOffset?: number
  hAlign?: string
  vRelative?: string
  vOffset?: number
  vAlign?: string
  crop?: BuilderPictureCrop
  rotation?: number
  flipH?: boolean
  flipV?: boolean
  effectXml?: string
}

export function anchoredPictureXml(relId: string, options: BuilderAnchorOptions = {}): string {
  const cx = options.cx ?? 457200
  const cy = options.cy ?? 228600
  const name = options.name ?? 'Anchored picture'
  const description = options.description ?? 'Test anchored picture'
  const id = options.id ?? 1
  const { srcRect, rot } = pictureCropAndRotationXml(
    options.crop,
    options.rotation,
    options.flipH,
    options.flipV,
  )
  const wrap = options.wrap ?? 'none'
  const polygon =
    options.wrapPolygon && options.wrapPolygon.length >= 3
      ? '<wp:wrapPolygon edited="0">' +
        options.wrapPolygon
          .map(
            (point, index) =>
              `<wp:${index === 0 ? 'start' : 'lineTo'} x="${point.x}" y="${point.y}"/>`,
          )
          .join('') +
        '</wp:wrapPolygon>'
      : ''
  const wrapXml =
    wrap === 'none'
      ? '<wp:wrapNone/>'
      : wrap === 'square'
        ? options.squareWrapText === ''
          ? '<wp:wrapSquare/>'
          : `<wp:wrapSquare wrapText="${options.squareWrapText ?? 'bothSides'}"/>`
        : wrap === 'tight'
          ? options.squareWrapText === ''
            ? `<wp:wrapTight>${polygon}</wp:wrapTight>`
            : `<wp:wrapTight wrapText="${options.squareWrapText ?? 'bothSides'}">${polygon}</wp:wrapTight>`
          : wrap === 'through'
            ? options.squareWrapText === ''
              ? `<wp:wrapThrough>${polygon}</wp:wrapThrough>`
              : `<wp:wrapThrough wrapText="${options.squareWrapText ?? 'bothSides'}">${polygon}</wp:wrapThrough>`
            : '<wp:wrapTopAndBottom/>'
  const position = (
    axis: 'H' | 'V',
    relativeFrom: string,
    offset: number | undefined,
    align: string | undefined,
  ) =>
    `<wp:position${axis} relativeFrom="${relativeFrom}">` +
    (align ? `<wp:align>${align}</wp:align>` : `<wp:posOffset>${offset ?? 0}</wp:posOffset>`) +
    `</wp:position${axis}>`
  return (
    '<w:r><w:drawing>' +
    '<wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
    'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" ' +
    `distT="${options.distT ?? 0}" distB="${options.distB ?? 0}" distL="${options.distL ?? 0}" distR="${options.distR ?? 0}" simplePos="0" relativeHeight="${id}" ` +
    `behindDoc="${options.behindDoc ? '1' : '0'}" locked="0" layoutInCell="1" allowOverlap="1">` +
    '<wp:simplePos x="0" y="0"/>' +
    position('H', options.hRelative ?? 'page', options.hOffset, options.hAlign) +
    position('V', options.vRelative ?? 'page', options.vOffset, options.vAlign) +
    `<wp:extent cx="${cx}" cy="${cy}"/>` +
    '<wp:effectExtent l="0" t="0" r="0" b="0"/>' +
    wrapXml +
    `<wp:docPr id="${id}" name="${name}" descr="${description}"/>` +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<pic:pic><pic:nvPicPr>' +
    `<pic:cNvPr id="${id}" name="${name}" descr="${description}"/><pic:cNvPicPr/>` +
    '</pic:nvPicPr>' +
    `<pic:blipFill><a:blip r:embed="${relId}"/>${srcRect}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm${rot}><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
    (options.effectXml ?? '') +
    '</pic:spPr>' +
    '</pic:pic></a:graphicData></a:graphic>' +
    '</wp:anchor></w:drawing></w:r>'
  )
}

export function emptyContentControl(sdtPr: string): string {
  return `<w:sdt><w:sdtPr>${sdtPr}</w:sdtPr><w:sdtContent/></w:sdt>`
}

export function contentControlFallbackEntries(): ZipInput[] {
  const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
  const glossary =
    XML +
    `<w:glossaryDocument xmlns:w="${w}"><w:docParts><w:docPart>` +
    '<w:docPartPr><w:name w:val="DefaultPlaceholder_1"/></w:docPartPr>' +
    `<w:docPartBody><w:p><w:r><w:t>Glossary placeholder text.</w:t></w:r></w:p></w:docPartBody>` +
    '</w:docPart></w:docParts></w:glossaryDocument>'
  const item =
    XML +
    '<ns0:root xmlns:ns0="urn:test"><ns0:item>Bound body value.</ns0:item>' +
    '<ns0:header>Bound header value.</ns0:header></ns0:root>'
  const props =
    XML +
    '<ds:datastoreItem xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml" ' +
    'ds:itemID="{11111111-1111-1111-1111-111111111111}"/>'
  const rels =
    XML +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps1.xml"/>' +
    '</Relationships>'
  return [
    { name: 'word/glossary/document.xml', data: glossary },
    { name: 'customXml/item1.xml', data: item },
    { name: 'customXml/itemProps1.xml', data: props },
    { name: 'customXml/_rels/item1.xml.rels', data: rels },
  ]
}
