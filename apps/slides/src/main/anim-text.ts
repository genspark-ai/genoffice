/**
 * What an animation needs to know about its target's text before it plays: how many
 * letters or words a by-letter build runs over, and how the text breaks into lines in
 * each font style the effect gives it.
 */
import {
  animFrameAt,
  type AnimEffectProgram,
  type AnimFrame,
} from '@genoffice/pptx-engine/anim-behaviors'
import type { Slide, SlideElement, TextBody, TextRun } from '@genoffice/pptx-engine'
import type { RenderNode, RenderSlide, ShapeRenderNode } from '@genoffice/pptx-render'
import type { AnimTextVariant } from '../shared/ipc'
import { buildPieceParagraphs, buildSlots } from '../shared/text-pieces'

/** Font sizes between the text's own and the effect's largest that a layout is made for */
const SIZE_STEPS = 6
const SAMPLES = 48
const DEFAULT_SIZE_PT = 18

const textOf = (el: SlideElement): TextBody | undefined =>
  el.type === 'shape' || el.type === 'text' ? (el as { text?: TextBody }).text : undefined

interface Found {
  node: RenderNode
  /** the node's flips with those of the groups above it: what the player sees when it draws a member */
  flips: { flipH: boolean; flipV: boolean }
}

function findNode(
  nodes: RenderNode[],
  id: string,
  flipH = false,
  flipV = false,
): Found | undefined {
  for (const n of nodes) {
    if (n.decoration) continue
    const flips = { flipH: flipH !== !!n.box.flipH, flipV: flipV !== !!n.box.flipV }
    if (n.sourceId === id) return { node: n, flips }
    const below =
      n.type === 'group' ? findNode(n.children, id, flips.flipH, flips.flipV) : undefined
    if (below) return below
  }
  return undefined
}

/** A member is laid out inside its top-level group: the groups above it give it its size. */
const swapMember = (top: SlideElement, el: SlideElement): SlideElement =>
  top.id === el.id
    ? el
    : top.type === 'group'
      ? { ...top, children: top.children.map((c) => swapMember(c, el)) }
      : top

const alone = (slide: Slide, el: SlideElement, top: SlideElement = el): Slide => ({
  ...slide,
  decorations: [],
  elements: [swapMember(top, el)],
})

export interface AnimBuild {
  units: number
  /** intervals from the first piece's start to the last one's */
  steps: number
  /** the target draws a fill or a line of its own */
  body: boolean
}

/** The build of the effect's target as the player cuts it: from the text as it is laid out. */
export function animBuildOf(
  slide: Slide,
  el: SlideElement,
  paragraph: number | undefined,
  unit: 'letter' | 'word',
  render: (slide: Slide) => RenderSlide,
  top?: SlideElement,
): AnimBuild {
  const none = { units: 0, steps: 0, body: false }
  if (!textOf(el)) return none
  const found = findNode(render(alone(slide, el, top)).nodes, el.id)
  if (!found) return none
  const node = found.node as ShapeRenderNode
  const slots = buildSlots(buildPieceParagraphs(node.text, found.flips, unit, paragraph), unit)
  return {
    units: slots.length,
    steps: slots[slots.length - 1] ?? 0,
    body: (!!node.fill && node.fill.kind !== 'none') || !!node.stroke,
  }
}

type Style = Omit<AnimTextVariant, 'lines'>

/** The font styles a program passes through that change how text is set, each with the sizes to lay out. */
export function animTextStyles(program: AnimEffectProgram): Style[] {
  if (!program.behaviors.some((b) => /^(?:textStyle|textStyleSteps|fontSize)$/.test(b.type))) {
    return []
  }
  const box = { x: 0.5, y: 0.5, w: 0.5, h: 0.5 }
  const seen = new Map<string, { style: NonNullable<AnimFrame['text']>; far: number }>()
  for (let i = 0; i <= SAMPLES; i++) {
    const t = animFrameAt(program, (program.durMs * i) / SAMPLES, box).text
    if (!t) continue
    const key = `${t.bold ?? ''}|${t.italic ?? ''}|${t.font ?? ''}`
    const size = t.size ?? 1
    const had = seen.get(key)
    if (!had) seen.set(key, { style: t, far: size })
    else if (Math.abs(size - 1) > Math.abs(had.far - 1)) had.far = size
  }
  const out: Style[] = []
  for (const { style, far } of seen.values()) {
    const plain = style.bold == null && style.italic == null && !style.font
    const steps = far === 1 ? [1] : Array.from({ length: SIZE_STEPS + 1 }, (_, j) => j / SIZE_STEPS)
    for (const s of steps) {
      const size = far === 1 ? 1 : 1 + (far - 1) * s
      if (plain && size === 1) continue
      out.push({
        ...(style.bold != null ? { bold: style.bold } : {}),
        ...(style.italic != null ? { italic: style.italic } : {}),
        ...(style.font ? { font: style.font } : {}),
        size,
      })
    }
  }
  return out
}

function restyled(r: TextRun, style: Style): TextRun {
  return {
    ...r,
    ...(style.bold != null ? { bold: style.bold } : {}),
    ...(style.italic != null ? { italic: style.italic } : {}),
    ...(style.font ? { fontFamily: style.font, latinFamily: style.font } : {}),
    ...(style.size !== 1 ? { fontSize: (r.fontSize ?? DEFAULT_SIZE_PT) * style.size } : {}),
  }
}

/**
 * The target's text laid out in each style of `styles`. Only top-level shapes and text
 * boxes whose text runs in plain lines are laid out again: the rest play without
 * breaking their lines anew.
 */
export function animTextVariants(
  slide: Slide,
  el: SlideElement,
  paragraph: number | undefined,
  styles: Style[],
  render: (slide: Slide) => RenderSlide,
  top?: SlideElement,
): AnimTextVariant[] {
  const text = textOf(el)
  if (!text || !styles.length) return []
  const out: AnimTextVariant[] = []
  for (const style of styles) {
    const paragraphs = text.paragraphs.map((p, i) =>
      paragraph == null || i === paragraph
        ? { ...p, runs: p.runs.map((r) => (r.rawXml ? r : restyled(r, style))) }
        : p,
    )
    const restyledEl = { ...el, text: { ...text, paragraphs } } as SlideElement
    const laid = (
      findNode(render(alone(slide, restyledEl, top)).nodes, el.id)?.node as
        ShapeRenderNode | undefined
    )?.text
    if (!laid || laid.vert || laid.txWarp || laid.columns) return []
    out.push({ ...style, lines: laid.lines })
  }
  return out
}
