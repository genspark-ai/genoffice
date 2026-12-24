/**
 * w14:reflection, drawn as a mirror image of the paragraph's box under its last line.
 * The engine mirrors boxes, not lines of text, and a run made a box of its own no longer
 * breaks or orders as text. So the text is left alone: a paragraph whose every run
 * mirrors the same way is mirrored whole, and a reflected run among other text is not
 * drawn.
 */
import type { Run, StyleInfo, TextReflection } from '@genoffice/docx-engine'
import { unobserved } from './unobserved'

/** what one run says about its reflection */
export type RunReflection =
  | { own: TextReflection }
  /** switched off on the run, or a thing no mirror image is drawn of (a picture, a tab) */
  | 'off'
  | { style: string }
  | 'inherit'

let anySeen = false

const keyOf = (r: TextReflection) => `${r.startAlpha} ${r.endPos} ${r.distPt}`

/** the reflection every run of a paragraph agrees on, if they do */
export function paragraphReflection(
  runs: Iterable<RunReflection>,
  paraStyleId: string | null | undefined,
  styles: ReadonlyMap<string, StyleInfo> | undefined,
): TextReflection | undefined {
  let ofParagraph: TextReflection | null | undefined
  const inherited = () => {
    if (ofParagraph === undefined) {
      let info = paraStyleId ? styles?.get(paraStyleId) : undefined
      if (!paraStyleId && styles)
        for (const s of styles.values()) if (s.isDefault && s.type === 'paragraph') info = s
      ofParagraph = info?.display?.textReflection ?? null
    }
    return ofParagraph
  }
  let shared: TextReflection | undefined
  for (const run of runs) {
    let mine: TextReflection | null | undefined
    if (run === 'off') return undefined
    if (run === 'inherit') mine = inherited()
    else if ('own' in run) mine = run.own
    else {
      const ofStyle = styles?.get(run.style)?.display?.textReflection
      mine = ofStyle === undefined ? inherited() : ofStyle
    }
    if (!mine || (shared && keyOf(shared) !== keyOf(mine))) return undefined
    shared = mine
  }
  return shared
}

export const reflectionAttr = (r: TextReflection): string => keyOf(r)

function parseAttr(raw: string | null): TextReflection | undefined {
  const [startAlpha, endPos, distPt] = (raw ?? '').split(' ').map(Number)
  return [startAlpha, endPos, distPt].every(Number.isFinite)
    ? { startAlpha: startAlpha!, endPos: endPos!, distPt: distPt!, blurPt: 0 }
    : undefined
}

/** a statically drawn paragraph's runs, as the attribute syncReflections reads them back from */
export function staticRunReflections(runs: readonly Run[] | null | undefined): string | undefined {
  const seen = new Set<string>()
  for (const run of runs ?? []) {
    if (run.image || run.text === '\t') seen.add('x')
    else if (run.textReflection) seen.add(`o:${keyOf(run.textReflection)}`)
    else if (run.rawRPr?.includes('<w14:reflection') || run.fxOwn?.reflection !== undefined)
      seen.add('x')
    else if (!run.text) continue
    else seen.add(run.styleId ? `c:${run.styleId}` : 'i')
  }
  if (seen.size === 0) return undefined
  if ([...seen].some((d) => d.startsWith('o:'))) noteReflection()
  return seen.size === 1 && seen.has('i') ? undefined : JSON.stringify([...seen])
}

function runsOfAttr(raw: string | null): RunReflection[] {
  if (!raw) return ['inherit']
  try {
    return (JSON.parse(raw) as string[]).map((d): RunReflection => {
      if (d === 'i') return 'inherit'
      if (d.startsWith('c:')) return { style: d.slice(2) }
      const own = d.startsWith('o:') ? parseAttr(d.slice(2)) : undefined
      return own ? { own } : 'off'
    })
  } catch {
    return ['off']
  }
}

const STATICS = '.doc-textbox-stray, .doc-cell-para, .doc-textbox-para'
// a text box paragraph being edited is the editor's own: its decoration marks it
const isStatic = (el: Element): boolean =>
  el.closest('[contenteditable]')?.getAttribute('contenteditable') === 'false'
/** a reflection is somewhere in this session's documents: the pass below has work to look for */
export function noteReflection(): void {
  anySeen = true
}

const fontBoxes = new Map<string, { ascent: number; descent: number }>()
let canvas: CanvasRenderingContext2D | null | undefined
function fontBoxOf(font: string, sizePx: number): { ascent: number; descent: number } {
  let box = fontBoxes.get(font)
  if (!box) {
    if (canvas === undefined) {
      try {
        canvas = document.createElement('canvas').getContext('2d')
      } catch {
        canvas = null
      }
    }
    let ascent = 0.9 * sizePx
    let descent = 0.21 * sizePx
    if (canvas) {
      canvas.font = font
      const m = canvas.measureText('Hg')
      if (m.fontBoundingBoxAscent > 0 && m.fontBoundingBoxDescent >= 0) {
        ascent = m.fontBoundingBoxAscent
        descent = m.fontBoundingBoxDescent
      }
    }
    box = { ascent, descent }
    fontBoxes.set(font, box)
  }
  return box
}

function lastText(el: HTMLElement): Text | null {
  const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT)
  let last: Text | null = null
  for (let n = walker.nextNode(); n; n = walker.nextNode())
    if ((n.nodeValue ?? '').trim()) last = n as Text
  return last
}

/** `-webkit-box-reflect` that folds the paragraph at the baseline of its last line */
function reflectValue(el: HTMLElement, r: TextReflection): string {
  const text = lastText(el)
  const host = text?.parentElement
  if (!text || !host) return ''
  const own = getComputedStyle(el)
  // a band or a rule would be mirrored with the text
  if (
    parseFloat(own.borderBottomWidth) > 0 ||
    !/rgba\(.*, 0\)|transparent/.test(own.backgroundColor)
  )
    return ''
  const range = document.createRange()
  range.selectNodeContents(text)
  const rects = range.getClientRects()
  const line = rects[rects.length - 1]
  const box = el.getBoundingClientRect()
  if (!line || !(box.height > 0) || !(line.height > 0)) return ''
  // the rects are in zoomed pixels, the declaration is not
  const scale = el.offsetHeight > 0 ? el.offsetHeight / box.height : 1
  const cs = getComputedStyle(host)
  const face = fontBoxOf(cs.font, parseFloat(cs.fontSize) || 16)
  const lineH = line.height * scale
  const under =
    (box.bottom - line.bottom) * scale + (face.descent * lineH) / (face.ascent + face.descent)
  const px = (v: number) => `${Math.round(v * 10) / 10}px`
  const dist = (r.distPt * 96) / 72
  return (
    `below ${px(dist - 2 * under)} linear-gradient(transparent calc(100% - ${px(under + r.endPos * lineH)}),` +
    `rgba(0,0,0,${r.startAlpha}) calc(100% - ${px(under)}))`
  )
}

/** the paragraphs under `root` that are mirrored whole: the editor's marked ones and static text */
export function reflectedParagraphs(
  root: HTMLElement,
  styles: ReadonlyMap<string, StyleInfo> | undefined,
): Map<HTMLElement, TextReflection> {
  const want = new Map<HTMLElement, TextReflection>()
  // a paragraph style or a character style: static text names its character styles only
  let styled = false
  if (styles) for (const info of styles.values()) if (info.display?.textReflection) styled = true
  if (!anySeen && !styled) return want
  for (const el of root.querySelectorAll<HTMLElement>('[data-refl]')) {
    const r = parseAttr(el.getAttribute('data-refl'))
    if (r) want.set(el, r)
  }
  const statics = styled ? STATICS : '[data-refl-runs*="o:"]'
  for (const el of root.querySelectorAll<HTMLElement>(statics)) {
    if (!isStatic(el)) continue
    const r = paragraphReflection(
      runsOfAttr(el.getAttribute('data-refl-runs')),
      el.getAttribute('data-style'),
      styles,
    )
    if (r) want.set(el, r)
  }
  return want
}

/**
 * Lays the mirror image on every paragraph that is reflected whole. Runs after layout:
 * where the last line's baseline sits in the paragraph's box is read, not derived.
 */
export function syncReflections(
  root: HTMLElement,
  styles: ReadonlyMap<string, StyleInfo> | undefined,
): void {
  const want = reflectedParagraphs(root, styles)
  const write = (el: HTMLElement, value: string) => {
    if (
      el.style.getPropertyValue('-webkit-box-reflect') === value &&
      !!value === el.hasAttribute('data-refl-on')
    )
      return
    unobserved(el, () => {
      if (value) {
        el.style.setProperty('-webkit-box-reflect', value)
        el.setAttribute('data-refl-on', '')
      } else {
        el.style.removeProperty('-webkit-box-reflect')
        el.removeAttribute('data-refl-on')
      }
    })
  }
  for (const el of root.querySelectorAll<HTMLElement>('[data-refl-on]'))
    if (!want.has(el)) write(el, '')
  const next = [...want].map(([el, r]) => [el, reflectValue(el, r)] as const)
  for (const [el, value] of next) write(el, value)
}
