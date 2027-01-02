import { refuse } from '../limits'

export type XmlElement = {
  name: string
  local: string
  ns: string
  attrs: Record<string, string>
  namespaces: Record<string, string>
  children: Array<XmlElement | string>
}

/**
 * A small namespace-aware XML parser for one WordprocessingML part.
 * It refuses a DOCTYPE and external entities, has no DTD and never resolves
 * anything outside the string it is given. The worker has no DOMParser.
 *
 * shortcut: parses a whole part in one task, switch to a streaming parse if a
 * part within the file limits blocks the worker.
 */
export function parseXml(text: string, what = 'document part'): XmlElement {
  if (text.charCodeAt(0) === 0xfeff) text = text.slice(1)
  const length = text.length
  let at = 0
  let root: XmlElement | undefined
  const stack: XmlElement[] = []

  function fail(reason: string): never {
    return refuse(
      `This file is not a readable .docx document: the ${what} is not well-formed XML (${reason}).`,
    )
  }

  function decode(value: string): string {
    if (!value.includes('&')) return value
    return value.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[a-zA-Z]+);/g, (match, entity: string) => {
      if (entity[0] === '#') {
        const code =
          entity[1] === 'x' || entity[1] === 'X'
            ? parseInt(entity.slice(2), 16)
            : parseInt(entity.slice(1), 10)
        if (!Number.isFinite(code) || code < 0 || code > 0x10ffff)
          fail(`bad character reference ${match}`)
        return String.fromCodePoint(code)
      }
      switch (entity) {
        case 'amp':
          return '&'
        case 'lt':
          return '<'
        case 'gt':
          return '>'
        case 'quot':
          return '"'
        case 'apos':
          return "'"
        default:
          return fail(`unknown entity ${match}`)
      }
    })
  }

  while (at < length) {
    const next = text.indexOf('<', at)
    if (next === -1) {
      const tail = decode(text.slice(at))
      if (stack.length) appendText(stack[stack.length - 1], tail)
      else if (tail.trim()) fail('text outside the root element')
      break
    }
    if (next > at) {
      const chunk = decode(text.slice(at, next))
      if (stack.length) appendText(stack[stack.length - 1], chunk)
      else if (chunk.trim()) fail('text outside the root element')
    }
    at = next
    if (text.startsWith('<!--', at)) {
      const end = text.indexOf('-->', at + 4)
      if (end === -1) fail('unterminated comment')
      at = end + 3
      continue
    }
    if (text.startsWith('<![CDATA[', at)) {
      const end = text.indexOf(']]>', at + 9)
      if (end === -1) fail('unterminated CDATA section')
      if (stack.length) appendText(stack[stack.length - 1], text.slice(at + 9, end))
      at = end + 3
      continue
    }
    if (text.startsWith('<?', at)) {
      const end = text.indexOf('?>', at + 2)
      if (end === -1) fail('unterminated processing instruction')
      at = end + 2
      continue
    }
    if (text.startsWith('<!', at)) {
      if (/^<!DOCTYPE/i.test(text.slice(at, at + 9))) {
        refuse(
          `This file is not a readable .docx document: the ${what} contains a DOCTYPE declaration, which is refused.`,
        )
      }
      fail('unsupported declaration')
    }
    if (text.startsWith('</', at)) {
      const end = text.indexOf('>', at + 2)
      if (end === -1) fail('unterminated closing tag')
      const name = text.slice(at + 2, end).trim()
      const open = stack.pop()
      if (!open || open.name !== name) fail(`mismatched closing tag ${name}`)
      at = end + 1
      continue
    }

    // Opening tag. Scan to the closing '>' while respecting quoted values.
    let end = at + 1
    let quote = ''
    while (end < length) {
      const ch = text[end]
      if (quote) {
        if (ch === quote) quote = ''
      } else if (ch === '"' || ch === "'") {
        quote = ch
      } else if (ch === '>') {
        break
      }
      end += 1
    }
    if (end >= length) fail('unterminated start tag')
    let body = text.slice(at + 1, end).trim()
    const selfClosing = body.endsWith('/')
    if (selfClosing) body = body.slice(0, -1).trimEnd()
    const nameMatch = /^([^\s/>]+)/.exec(body)
    if (!nameMatch) fail('missing element name')
    const name = nameMatch[1]
    const rawAttrs: Record<string, string> = {}
    let pos = name.length
    const attribute = /([^\s=/>]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/y
    while (pos < body.length) {
      while (pos < body.length && /\s/.test(body[pos])) pos += 1
      if (pos >= body.length) break
      attribute.lastIndex = pos
      const attrMatch = attribute.exec(body)
      if (!attrMatch) fail(`bad attribute in ${name}`)
      rawAttrs[attrMatch[1]] = decode(attrMatch[2] ?? attrMatch[3] ?? '')
      pos = attribute.lastIndex
    }
    const parent = stack[stack.length - 1]
    const namespaces: Record<string, string> = { ...(parent?.namespaces ?? {}) }
    for (const [key, value] of Object.entries(rawAttrs)) {
      if (key === 'xmlns') namespaces[''] = value
      else if (key.startsWith('xmlns:')) namespaces[key.slice(6)] = value
    }
    const prefix = name.includes(':') ? name.slice(0, name.indexOf(':')) : ''
    const local = name.includes(':') ? name.slice(name.indexOf(':') + 1) : name
    const element: XmlElement = {
      name,
      local,
      ns: prefix ? (namespaces[prefix] ?? '') : (namespaces[''] ?? ''),
      attrs: rawAttrs,
      namespaces,
      children: [],
    }
    if (parent) parent.children.push(element)
    else if (root) fail('more than one root element')
    else root = element
    if (!selfClosing) {
      stack.push(element)
      if (stack.length > 256) fail('nesting is too deep')
    }
    at = end + 1
  }
  if (stack.length) fail('unclosed element')
  if (!root) fail('no root element')
  return root
}

function appendText(element: XmlElement, text: string): void {
  if (!text) return
  const last = element.children[element.children.length - 1]
  if (typeof last === 'string') element.children[element.children.length - 1] = last + text
  else element.children.push(text)
}

/** Read an attribute by local name and optional namespace URI. */
export function attr(
  element: XmlElement | undefined,
  local: string,
  ns?: string,
): string | undefined {
  if (!element) return undefined
  for (const [name, value] of Object.entries(element.attrs)) {
    if (name === local && ns === undefined) return value
    const colon = name.indexOf(':')
    if (colon === -1) {
      if (local === name && ns === '') return value
      continue
    }
    const prefix = name.slice(0, colon)
    if (name.slice(colon + 1) !== local) continue
    const resolved = element.namespaces[prefix] ?? ''
    if (ns === undefined || resolved === ns) return value
  }
  return undefined
}

export function childElements(element: XmlElement, local?: string, ns?: string): XmlElement[] {
  const out: XmlElement[] = []
  for (const child of element.children) {
    if (typeof child === 'string') continue
    if (local !== undefined && child.local !== local) continue
    if (ns !== undefined && child.ns !== ns) continue
    out.push(child)
  }
  return out
}

export function firstChild(
  element: XmlElement | undefined,
  local: string,
  ns?: string,
): XmlElement | undefined {
  if (!element) return undefined
  for (const child of element.children) {
    if (typeof child === 'string') continue
    if (child.local !== local) continue
    if (ns !== undefined && child.ns !== ns) continue
    return child
  }
  return undefined
}

export function textContent(element: XmlElement): string {
  let out = ''
  for (const child of element.children) {
    out += typeof child === 'string' ? child : textContent(child)
  }
  return out
}
