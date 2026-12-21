import type { Run } from '@genoffice/docx-engine'
import { latinLineFactor } from '../text-layout/font-rules'
import { holdsNoMarkup, isFontName } from './pasted-values'

/** engine rule plus the run's Latin face: the rule line is one line of that face */
export type InlineRule = NonNullable<NonNullable<Run['image']>['rule']> & { fontAscii?: string }

export const INLINE_RULE_CLASS = 'doc-inline-rule'

/** inline declarations of a VML horizontal rule run: document stroke color/size
 *  (not chrome) and the run's own font size, which sets the rule line's height */
export function inlineRuleDecls(rule: InlineRule): string[] {
  return [
    rule.colorHex ? `--doc-rule-color:#${rule.colorHex}` : '',
    rule.thicknessPx ? `--doc-rule-h:${rule.thicknessPx}px` : '',
    rule.sizeHalfPoints ? `font-size:${rule.sizeHalfPoints / 2}pt` : '',
    rule.fontAscii ? `--doc-line-factor-latin:${latinLineFactor(rule.fontAscii)}` : '',
    rule.widthPx ? `width:${rule.widthPx}px;max-width:100%` : '',
    rule.widthPx && rule.align ? 'margin-left:auto' : '',
    rule.widthPx && rule.align === 'center' ? 'margin-right:auto' : '',
  ].filter(Boolean)
}

/** the same declarations as a React style object */
export function inlineRuleStyle(rule: InlineRule): Record<string, string> {
  const out: Record<string, string> = {}
  if (rule.colorHex) out['--doc-rule-color'] = `#${rule.colorHex}`
  if (rule.thicknessPx) out['--doc-rule-h'] = `${rule.thicknessPx}px`
  if (rule.sizeHalfPoints) out.fontSize = `${rule.sizeHalfPoints / 2}pt`
  if (rule.fontAscii) out['--doc-line-factor-latin'] = String(latinLineFactor(rule.fontAscii))
  if (rule.widthPx) {
    out.width = `${rule.widthPx}px`
    out.maxWidth = '100%'
    if (rule.align) out.marginLeft = 'auto'
    if (rule.align === 'center') out.marginRight = 'auto'
  }
  return out
}

const RULE_ATTRS = new Set([
  'id',
  'style',
  'fillcolor',
  'stroked',
  'strokecolor',
  'strokeweight',
  'o:hr',
  'o:hrstd',
  'o:hralign',
  'o:hrpct',
  'o:hrnoshade',
])

/** a pasted rule is saved as XML: rewritten from the attributes that draw it, declaring the prefixes its new file may lack */
function pastedRuleXml(xml: string): string {
  const rect = /<v:rect\b[^>]*\bo:hr="t"[^>]*>/.exec(xml)?.[0] ?? ''
  const kept = Array.from(rect.matchAll(/\s([\w:]+)="([^"]*)"/g))
    .filter(([, name, value]) => RULE_ATTRS.has(name) && holdsNoMarkup(value))
    .map(([, name, value]) => `${name}="${value}"`)
  if (!kept.includes('o:hr="t"')) return ''
  return (
    '<w:pict><v:rect xmlns:v="urn:schemas-microsoft-com:vml"' +
    ` xmlns:o="urn:schemas-microsoft-com:office:office" ${kept.join(' ')}/></w:pict>`
  )
}

function pastedRule(raw: unknown): InlineRule {
  const from = (typeof raw === 'object' && raw !== null ? raw : {}) as Record<string, unknown>
  const rule: InlineRule = {}
  if (typeof from.colorHex === 'string' && /^[0-9A-Fa-f]{6}$/.test(from.colorHex))
    rule.colorHex = from.colorHex
  for (const key of ['thicknessPx', 'sizeHalfPoints', 'widthPx'] as const)
    if (typeof from[key] === 'number' && Number.isFinite(from[key])) rule[key] = from[key]
  if (from.align === 'center' || from.align === 'right') rule.align = from.align
  if (typeof from.fontAscii === 'string' && isFontName(from.fontAscii))
    rule.fontAscii = from.fontAscii
  return rule
}

/** rule attrs restored from a pasted rule span (renderHTML bakes them as data attributes) */
export function parseInlineRuleEl(el: HTMLElement): Record<string, unknown> | false {
  const raw = el.getAttribute('data-inline-rule')
  const xml = pastedRuleXml(el.getAttribute('data-xml') ?? '')
  if (!raw || !xml) return false
  try {
    return {
      dataUrl: '',
      xml,
      rule: pastedRule(JSON.parse(raw)),
      leadRule: el.hasAttribute('data-lead-rule'),
      leadRuleFull: el.hasAttribute('data-lead-rule-full'),
    }
  } catch {
    return false
  }
}
