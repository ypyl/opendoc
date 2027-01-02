import type { Notice, NoticeKind } from './model'

const WORDS: Record<NoticeKind, [string, string]> = {
  table: ['table', 'tables'],
  drawing: ['image or drawing', 'images or drawings'],
  numbering: ['list', 'lists'],
  headersFooters: ['header or footer', 'headers and footers'],
  fields: ['field', 'fields'],
  columns: ['column layout', 'column layouts'],
  notes: ['footnote or endnote', 'footnotes and endnotes'],
  comments: ['comment', 'comments'],
  trackedChanges: ['tracked change', 'tracked changes'],
  other: ['unsupported element', 'unsupported elements'],
}

export const NOTICE_ORDER: NoticeKind[] = [
  'table',
  'drawing',
  'numbering',
  'headersFooters',
  'fields',
  'columns',
  'notes',
  'comments',
  'trackedChanges',
  'other',
]

export function noticeText(kind: NoticeKind, count: number): string {
  const words = WORDS[kind]
  return `Skipped content: ${count} ${count === 1 ? words[0] : words[1]}.`
}

export function toNotices(counts: Map<NoticeKind, number>): Notice[] {
  const notices: Notice[] = []
  for (const kind of NOTICE_ORDER) {
    const count = counts.get(kind) ?? 0
    if (count > 0) notices.push({ kind, count, text: noticeText(kind, count) } satisfies Notice)
  }
  return notices
}
