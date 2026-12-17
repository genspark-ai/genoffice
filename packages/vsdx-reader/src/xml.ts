import { XMLParser } from 'fast-xml-parser'
import { VsdxError } from './errors'

export interface XmlNode {
  name: string
  attrs: Record<string, string>
  children: XmlNode[]
  text: string
}

export const TEXT_NODE = '#text'

// Entities are decoded here instead: the parser expands DOCTYPE-declared ones
// and leaves numeric references alone.
const parser = new XMLParser({
  preserveOrder: true,
  ignoreAttributes: false,
  attributeNamePrefix: '',
  removeNSPrefix: true,
  parseTagValue: false,
  parseAttributeValue: false,
  trimValues: false,
  processEntities: false,
  ignoreDeclaration: true,
  ignorePiTags: true,
})

const NAMED: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }

function decodeEntities(value: string): string {
  if (!value.includes('&')) return value
  return value.replace(/&(#x[0-9a-fA-F]{1,6}|#[0-9]{1,7}|amp|lt|gt|quot|apos);/g, (whole, ref) => {
    if (ref[0] !== '#') return NAMED[ref]
    const code = ref[1] === 'x' ? parseInt(ref.slice(2), 16) : parseInt(ref.slice(1), 10)
    return code > 0 && code <= 0x10ffff && !(code >= 0xd800 && code <= 0xdfff)
      ? String.fromCodePoint(code)
      : whole
  })
}

function decodeBytes(bytes: Uint8Array): string {
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    return new TextDecoder('utf-16le').decode(bytes)
  }
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    return new TextDecoder('utf-16be').decode(bytes)
  }
  return new TextDecoder('utf-8').decode(bytes)
}

type Raw = Record<string, unknown>

function convert(raw: Raw): XmlNode | null {
  let name = ''
  for (const key in raw) {
    if (key !== ':@') name = key
  }
  if (name === '') return null
  const value = raw[name]
  if (name === TEXT_NODE) {
    return { name, attrs: {}, children: [], text: decodeEntities(String(value ?? '')) }
  }
  const attrs: Record<string, string> = {}
  const rawAttrs = raw[':@']
  if (rawAttrs && typeof rawAttrs === 'object') {
    for (const [key, attr] of Object.entries(rawAttrs as Raw)) {
      attrs[key] = decodeEntities(String(attr))
    }
  }
  const children: XmlNode[] = []
  if (Array.isArray(value)) {
    for (const item of value) {
      const child = item && typeof item === 'object' ? convert(item as Raw) : null
      if (child) children.push(child)
    }
  }
  return { name, attrs, children, text: '' }
}

export function parseXml(bytes: Uint8Array, partName: string): XmlNode {
  const source = decodeBytes(bytes)
  if (/<!DOCTYPE/i.test(source)) {
    throw new VsdxError('invalid-xml', `${partName} declares a DOCTYPE, which is not allowed`)
  }
  let parsed: unknown
  try {
    parsed = parser.parse(source)
  } catch (cause) {
    throw new VsdxError('invalid-xml', `${partName} is not well-formed XML`, { cause })
  }
  if (Array.isArray(parsed)) {
    for (const item of parsed) {
      const node = item && typeof item === 'object' ? convert(item as Raw) : null
      if (node && node.name !== TEXT_NODE) return node
    }
  }
  throw new VsdxError('invalid-xml', `${partName} has no root element`)
}

export function child(node: XmlNode | undefined, name: string): XmlNode | undefined {
  return node?.children.find((c) => c.name === name)
}

export function childrenNamed(node: XmlNode | undefined, name: string): XmlNode[] {
  return node ? node.children.filter((c) => c.name === name) : []
}
