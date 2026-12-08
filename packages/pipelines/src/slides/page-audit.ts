import { openPptx } from '@genoffice/pptx-engine'
import {
  buildRenderSlide,
  EMU_PER_PX_96,
  type FontMetricsProvider,
  type RenderNode,
} from '@genoffice/pptx-render'
import { auditSlideFindings } from './layout-audit'
import type { PageSpec, SpecElement } from './page-spec'

export interface PageReview {
  /** Defects worth a corrected spec, each naming elements by their index in the author's array */
  issues: string[]
  /** How many of `issues` the geometry audit found */
  measured?: number
  /** Text boxes the builder had to grow, with the height the real fonts need */
  notes: string[]
}

const MATCH_TOLERANCE_PX = 1.5
const GROWN_TOLERANCE_PX = 4

type Kind = 'image' | 'table' | 'chart' | 'drawn'

function kindOfSpec(el: SpecElement): Kind {
  return el.type === 'image' || el.type === 'table' || el.type === 'chart' ? el.type : 'drawn'
}

function kindOfNode(node: RenderNode): Kind {
  if (node.type === 'picture') return 'image'
  return node.type === 'table' || node.type === 'chart' ? node.type : 'drawn'
}

/**
 * The built page measured against the spec it came from: the geometry audit
 * with every finding phrased in the author's element numbers, plus the text
 * boxes that outgrew the card drawn behind them (the audit only compares
 * content with content, and a card is a textless shape).
 *
 * Elements are built in spec order and only ever left out (an image that did
 * not load, a background lifted off the slide), so nodes pair with spec
 * elements by walking both lists forward.
 */
export async function reviewBuiltPage(
  bytes: Uint8Array,
  spec: PageSpec,
  opts: { metrics?: FontMetricsProvider; names?: readonly string[] } = {},
): Promise<PageReview> {
  const opened = await openPptx(bytes)
  const slide = opened.deck.slides[0]
  if (!slide) return { issues: [], notes: [] }
  const rendered = buildRenderSlide(slide, opened.deck.size, {
    fitWidthPx: opened.deck.size.cx / EMU_PER_PX_96,
    ...(opts.metrics ? { metrics: opts.metrics } : {}),
  })

  const numberOf = (k: number) => opts.names?.[k] ?? String(k)
  const specOf = new Map<string, number>()
  let next = 0
  for (const node of rendered.nodes) {
    if (node.decoration) continue
    for (let k = next; k < spec.elements.length; k++) {
      const el = spec.elements[k]!
      if (
        kindOfSpec(el) === kindOfNode(node) &&
        Math.abs(node.box.x - el.x) <= MATCH_TOLERANCE_PX &&
        Math.abs(node.box.w - el.w) <= MATCH_TOLERANCE_PX &&
        // a grown text box anchored middle or bottom has moved up
        (el.type === 'text' || Math.abs(node.box.y - el.y) <= MATCH_TOLERANCE_PX)
      ) {
        specOf.set(node.sourceId, k)
        next = k + 1
        break
      }
    }
  }
  const label = (sourceId: string) => {
    const k = specOf.get(sourceId)
    return k === undefined ? 'element' : `element ${numberOf(k)}`
  }
  const sourceOf = new Map<string, string>()
  for (const node of rendered.nodes) sourceOf.set(label(node.sourceId), node.sourceId)
  const isPhoto = (name: string) => {
    const k = specOf.get(sourceOf.get(name) ?? '')
    return k !== undefined && spec.elements[k]!.type === 'image'
  }

  const issues = auditSlideFindings(rendered, label)
    // Text set over a photo is a composition, not a collision.
    .filter((f) => !(f.code === 'overlap' && (f.els ?? []).some(isPhoto)))
    .map((f) => f.message)
  const measured = issues.length
  const notes: string[] = []

  for (const node of rendered.nodes) {
    const k = specOf.get(node.sourceId)
    const el = k === undefined ? undefined : spec.elements[k]
    if (el?.type !== 'text' || el.vertical || el.rot) continue
    const grownBy = node.box.h - el.h
    if (grownBy <= GROWN_TOLERANCE_PX) continue
    const name = `element ${numberOf(k!)}`
    notes.push(
      `${name}: its text needs ${Math.round(node.box.h)}px of height at ${Math.round(el.w)}px wide, the spec gave ${Math.round(el.h)}px`,
    )
    const card = cardBehind(spec.elements, k!)
    if (!card) continue
    const past = node.box.y + node.box.h - (card.el.y + card.el.h)
    if (past > GROWN_TOLERANCE_PX) {
      issues.push(
        `Card overflow: ${name} runs ${Math.round(past)}px past the bottom of element ${numberOf(card.index)}, the shape drawn behind it (make the shape taller, or shorten the text or reduce its font size)`,
      )
    }
  }
  return { issues, notes, measured }
}

/** The smallest textless shape painted before `index` that the element's planned box sits inside. */
function cardBehind(
  elements: readonly SpecElement[],
  index: number,
): { el: SpecElement; index: number } | undefined {
  const inner = elements[index]!
  let best: { el: SpecElement; index: number } | undefined
  for (let k = 0; k < index; k++) {
    const el = elements[k]!
    if (el.type !== 'shape' || el.paragraphs?.length || el.rot) continue
    const holds =
      el.x <= inner.x &&
      el.y <= inner.y &&
      el.x + el.w >= inner.x + inner.w &&
      el.y + el.h >= inner.y + inner.h
    if (holds && (!best || el.w * el.h < best.el.w * best.el.h)) best = { el, index: k }
  }
  return best
}

/** The most defects a page has for them to be patched before the page is written again */
export const MAX_PATCHED = 2

/**
 * A few findings of the geometry audit and nothing else: fields of the spec to
 * change answer them, where a corrected spec is the whole page written again.
 * A dropped element needs writing, not a changed field.
 */
export function pagePatchFirst(warnings: readonly string[], review: PageReview): boolean {
  const issues = pageRepairIssues(warnings, review)
  return issues.length > 0 && issues.length <= MAX_PATCHED && issues.length === review.measured
}

/**
 * What a second attempt at the spec can fix: elements the parser dropped, a
 * style name the deck style does not have, and the review's findings. An
 * image that did not load is left out: the cause is usually the network, and
 * asking again would cost every page with a photo. Repeated text is advice
 * only: a comparison on letters takes parallel labels for one text said twice.
 * A shape or a text box with nothing to show took nothing off the page.
 */
export function pageRepairIssues(warnings: readonly string[], review: PageReview): string[] {
  return [
    ...warnings.filter(
      (w) =>
        !/^elements \S+ and \S+: (identical|near-duplicate) text\b/.test(w) &&
        !/: (shape without fill or stroke|text element without any text), dropped$/.test(w) &&
        /\bdropped\b|\bunknown style\b/.test(w),
    ),
    ...review.issues,
  ]
}
