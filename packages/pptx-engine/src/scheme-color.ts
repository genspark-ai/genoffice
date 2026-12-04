// Theme-linked colour writer: a slot plus shade modifiers, written as a schemeClr node.

/** Put an <a:alpha/> child into a schemeClr node (self-closing or paired); schemeClr only. */
export function schemeClrWithAlpha(nodeXml: string, alphaXml: string | undefined): string {
  // A node that already holds an alpha keeps it, so the transparency is not applied twice.
  if (!alphaXml || /<a:alpha\b/.test(nodeXml)) return nodeXml
  return nodeXml.endsWith('/>')
    ? `${nodeXml.slice(0, -2)}>${alphaXml}</a:schemeClr>`
    : nodeXml.replace(/<\/a:schemeClr>$/, `${alphaXml}</a:schemeClr>`)
}

/** The ten theme slots a picked colour may link to (bg1, tx1, bg2, tx2, accent1-6). */
export const LINKABLE_SCHEME_SLOTS = [
  'bg1',
  'tx1',
  'bg2',
  'tx2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
] as const

/** A theme-linked colour pick: a slot plus optional shade modifiers (0..100000). */
export interface SchemeColorSpec {
  scheme: (typeof LINKABLE_SCHEME_SLOTS)[number]
  lumMod?: number
  lumOff?: number
}

function schemeModXml(name: 'lumMod' | 'lumOff', value: unknown): string {
  if (value === undefined) return ''
  if (typeof value !== 'number' || !Number.isInteger(value) || value < 0 || value > 100000) {
    throw new Error(`${name} must be a whole number from 0 to 100000`)
  }
  return `<a:${name} val="${value}"/>`
}

/** The one writer of a theme-linked colour node. Refuses anything outside the allow-list. */
export function schemeClrNodeXml(spec: SchemeColorSpec): string {
  if (!(LINKABLE_SCHEME_SLOTS as readonly string[]).includes(spec.scheme)) {
    throw new Error(`unknown theme colour slot "${String(spec.scheme)}"`)
  }
  const mods = schemeModXml('lumMod', spec.lumMod) + schemeModXml('lumOff', spec.lumOff)
  return mods
    ? `<a:schemeClr val="${spec.scheme}">${mods}</a:schemeClr>`
    : `<a:schemeClr val="${spec.scheme}"/>`
}

/** A solid fill linked to a theme slot, as raw fill XML for `patchElementFill`. */
export function schemeFillXml(spec: SchemeColorSpec): string {
  return `<a:solidFill>${schemeClrNodeXml(spec)}</a:solidFill>`
}
