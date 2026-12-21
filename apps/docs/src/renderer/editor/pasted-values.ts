const MARKUP = /[<>&"]/

/** a clipboard formatting value (JSON strings read through) with no markup in it: a save writes many between quotes as they are */
export function holdsNoMarkup(value: unknown): boolean {
  if (typeof value === 'string') {
    if (!MARKUP.test(value)) return true
    if (!/^\s*[[{]/.test(value)) return false
    try {
      return holdsNoMarkup(JSON.parse(value))
    } catch {
      return false
    }
  }
  if (Array.isArray(value)) return value.every(holdsNoMarkup)
  if (typeof value === 'object' && value !== null)
    return Object.entries(value).every(([key, held]) => !MARKUP.test(key) && holdsNoMarkup(held))
  return true
}

const FONT_KEYS = new Set(['font', 'fontAscii', 'eastAsiaFont', 'csFont', 'emptyRunFont'])

/** a face name may hold `&`, which every writer of one escapes */
export const isFontName = (value: unknown): boolean =>
  typeof value === 'string' && !/[<>"]/.test(value)

export const isPlainValue = (key: string, value: unknown): boolean =>
  FONT_KEYS.has(key) ? isFontName(value) : holdsNoMarkup(value)

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

/** clipboard XML as elements, null unless well formed under w: alone, the one prefix every file it may land in declares */
export function pastedWordElements(xml: string): Element[] | null {
  try {
    const doc = new DOMParser().parseFromString(
      `<x xmlns:w="${W_NS}">${xml}</x>`,
      'application/xml',
    )
    if (doc.getElementsByTagName('parsererror').length > 0) return null
    const nodes = Array.from(doc.documentElement.childNodes)
    return nodes.every((node) => node.nodeType === 1) ? (nodes as Element[]) : null
  } catch {
    return null
  }
}

export const hasWordAttributesOnly = (el: Element, also?: string): boolean =>
  Array.from(el.attributes).every((attr) => /^w:[A-Za-z]+$/.test(attr.name) || attr.name === also)

/** null when the element holds anything but elements and white space */
export function childElementsOnly(el: Element): Element[] | null {
  const nodes = Array.from(el.childNodes).filter(
    (node) => node.nodeType !== 3 || node.nodeValue?.trim(),
  )
  return nodes.every((node) => node.nodeType === 1) ? (nodes as Element[]) : null
}

export type AllowedChildren = Record<string, string[]>

/** each element's children are the ones listed for it (none when it has no entry), w: attributes only */
export function holdsOnly(el: Element, allowed: AllowedChildren): boolean {
  const names = allowed[el.nodeName] ?? []
  const children = childElementsOnly(el)
  return (
    hasWordAttributesOnly(el) &&
    !!children?.every((child) => names.includes(child.nodeName) && holdsOnly(child, allowed))
  )
}

export const wordNames = (names: string): string[] => names.split(' ').map((name) => `w:${name}`)
