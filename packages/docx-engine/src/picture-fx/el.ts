/**
 * A small, JSON-safe XML element tree for the parts of a picture's drawing
 * that picture formatting edits (spPr children, blip children, a14 effects).
 * It keeps attribute order and prefixes, so an element that is not edited
 * writes back exactly as it was read.
 */
import { xmlParser, type XNode } from '../xml-utils'

export interface FxEl {
  /** qualified name, e.g. a:outerShdw */
  n: string
  /** attributes in document order */
  a: [string, string][]
  /** element children (text content is not used by these parts) */
  c: FxEl[]
}

export function el(n: string, attrs: Record<string, string | number> = {}, c: FxEl[] = []): FxEl {
  return { n, a: Object.entries(attrs).map(([k, v]) => [k, String(v)]), c }
}

function fromXNode(node: XNode): FxEl | null {
  let name: string | undefined
  for (const k in node) if (k !== ':@' && k !== '#text') name = k
  if (!name) return null
  const attrs = (node[':@'] as Record<string, string> | undefined) ?? {}
  const kids = (node[name] as XNode[] | undefined) ?? []
  const c: FxEl[] = []
  for (const k of kids) {
    const e = fromXNode(k)
    if (e) c.push(e)
  }
  return { n: name, a: Object.entries(attrs).map(([k, v]) => [k, String(v)]), c }
}

/** parses an XML fragment (one or more sibling elements) */
export function parseEls(xml: string): FxEl[] {
  if (!xml.trim()) return []
  const out: FxEl[] = []
  for (const node of xmlParser.parse(`<fx-root>${xml}</fx-root>`) as XNode[]) {
    const root = fromXNode(node)
    if (root?.n === 'fx-root') out.push(...root.c)
  }
  return out
}

export function parseEl(xml: string): FxEl | null {
  return parseEls(xml)[0] ?? null
}

const escAttr = (v: string): string =>
  v.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;').replace(/>/g, '&gt;')

export function toXml(e: FxEl): string {
  const attrs = e.a.map(([k, v]) => ` ${k}="${escAttr(v)}"`).join('')
  if (e.c.length === 0) return `<${e.n}${attrs}/>`
  return `<${e.n}${attrs}>${e.c.map(toXml).join('')}</${e.n}>`
}

export const local = (e: FxEl): string => e.n.slice(e.n.indexOf(':') + 1)

export function attr(e: FxEl | null | undefined, name: string): string | undefined {
  return e?.a.find(([k]) => k === name)?.[1]
}

export function num(e: FxEl | null | undefined, name: string, def: number): number {
  const v = attr(e, name)
  if (v === undefined || v === '') return def
  const f = parseFloat(v)
  return Number.isFinite(f) ? f : def
}

export function setAttr(e: FxEl, name: string, value: string | number): void {
  const i = e.a.findIndex(([k]) => k === name)
  if (i >= 0) e.a[i] = [name, String(value)]
  else e.a.push([name, String(value)])
}

export function delAttr(e: FxEl, name: string): void {
  e.a = e.a.filter(([k]) => k !== name)
}

export function child(e: FxEl | null | undefined, name: string): FxEl | undefined {
  return e?.c.find((k) => k.n === name)
}

export function children(e: FxEl | null | undefined, name: string): FxEl[] {
  return e ? e.c.filter((k) => k.n === name) : []
}

/** first descendant with this name (depth first, document order) */
export function find(e: FxEl | null | undefined, name: string): FxEl | undefined {
  if (!e) return undefined
  for (const k of e.c) {
    if (k.n === name) return k
    const f = find(k, name)
    if (f) return f
  }
  return undefined
}

export function removeAll(e: FxEl, names: readonly string[]): void {
  e.c = e.c.filter((k) => !names.includes(k.n))
}

/** inserts `x` among e's children keeping the schema order given by `order` */
export function insertOrdered(e: FxEl, x: FxEl, order: readonly string[]): void {
  const rank = (n: string): number => {
    const i = order.indexOf(n)
    return i < 0 ? order.length : i
  }
  const r = rank(x.n)
  const at = e.c.findIndex((k) => rank(k.n) > r)
  if (at < 0) e.c.push(x)
  else e.c.splice(at, 0, x)
}

export const clone = (e: FxEl): FxEl => ({
  n: e.n,
  a: e.a.map(([k, v]) => [k, v]),
  c: e.c.map(clone),
})
