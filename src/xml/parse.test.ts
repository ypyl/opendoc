// @vitest-environment node
import { describe, expect, it } from 'vite-plus/test'
import { attr, childElements, firstChild, parseXml, textContent } from './parse'

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

describe('xml parser', () => {
  it('parses prefixed elements, attributes, namespaces and entities', () => {
    const root = parseXml(
      `<?xml version="1.0"?><w:document xmlns:w="${W}" xmlns:r="${R}">` +
        '<w:body><w:p><w:r><w:t xml:space="preserve">a &amp; b &lt; c &#x41;</w:t></w:r></w:p></w:body>' +
        '<w:hyperlink r:id="rId4"/></w:document>',
    )
    expect(root.local).toBe('document')
    expect(root.ns).toBe(W)
    const body = firstChild(root, 'body', W)
    expect(body).toBeDefined()
    const paragraphs = childElements(body!, 'p', W)
    expect(paragraphs).toHaveLength(1)
    const text = firstChild(firstChild(paragraphs[0], 'r', W)!, 't', W)!
    expect(textContent(text)).toBe('a & b < c A')
    expect(attr(text, 'space')).toBe('preserve')
    const hyperlink = firstChild(root, 'hyperlink', W)!
    expect(attr(hyperlink, 'id', R)).toBe('rId4')
  })

  it('refuses a DOCTYPE declaration', () => {
    expect(() => parseXml('<!DOCTYPE x [<!ENTITY a "b">]><w:document/>')).toThrow(/DOCTYPE/)
  })

  it('refuses malformed XML', () => {
    expect(() => parseXml('<w:p><w:r></w:p>')).toThrow(/not well-formed XML/)
    expect(() => parseXml('<w:p>')).toThrow(/unclosed element/)
    expect(() => parseXml('text')).toThrow(/text outside the root element/)
  })
})
