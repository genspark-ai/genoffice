import { listSlideLayouts, type OpenedPptx } from '@genoffice/pptx-engine'
import type { TxnRequest } from '@genoffice/pptx-ops'
import { outlineLayoutPath, outlinePlaceholders, type OutlineSlide } from '../shared/outline-import'

/**
 * One title-and-content slide per outline item, from `first` on. Where the
 * slide has no title or body placeholder to fill (a new blank deck has only a
 * Blank layout) the text goes into a title box over a bulleted body box. The ops of a transaction are all checked against
 * the deck as it stood before it, so each new slide is made and filled in its
 * own steps. 'failed' = a step was refused and the caller puts the deck back.
 */
export function insertOutlineSlides(
  opened: OpenedPptx,
  first: number,
  outline: readonly OutlineSlide[],
  run: (ops: TxnRequest['ops']) => boolean,
): 'ok' | 'failed' {
  const layout = outlineLayoutPath(listSlideLayouts(opened.archive))
  const done = outline.every((item, j) => {
    const index = first + j
    const after = { slide: index - 1 }
    if (!layout) {
      const boxes = textBoxes(opened, index, item)
      return run([{ op: 'addBlankSlide', target: after }]) && (boxes.length === 0 || run(boxes))
    }
    if (!run([{ op: 'addSlideWithLayout', target: after, layout }])) return false
    // a layout that leaves its placeholders' place to the master gives the new slide none
    const { title, body } = outlinePlaceholders(opened.deck.slides[index]?.elements ?? [])
    const boxes = textBoxes(opened, index, item, { title: !title, body: !body })
    if (boxes.length > 0 && !run(boxes)) return false
    if (title && item.title) {
      const paragraphs = [{ runs: [{ text: item.title }] }]
      if (!run([{ op: 'setText', target: { slide: index, el: title }, paragraphs }])) return false
    }
    if (!body || item.bullets.length === 0) return true
    const paragraphs = item.bullets.map((b) => ({ runs: [{ text: b.text }], level: b.level }))
    return run([{ op: 'setText', target: { slide: index, el: body }, paragraphs }])
  })
  return done ? 'ok' : 'failed'
}

const TITLE_PT = 40
const BODY_PT = 24

function textBoxes(
  opened: OpenedPptx,
  index: number,
  item: OutlineSlide,
  want = { title: true, body: true },
): TxnRequest['ops'] {
  const { cx, cy } = opened.deck.size
  const x = Math.round(cx * 0.06)
  const width = cx - 2 * x
  const target = { slide: index }
  const ops: TxnRequest['ops'] = []
  if (want.title && item.title)
    ops.push({
      op: 'addElement',
      target,
      kind: 'textbox',
      offset: { x, y: Math.round(cy * 0.06), cx: width, cy: Math.round(cy * 0.16) },
      paragraphs: [{ runs: [{ text: item.title, fontSize: TITLE_PT }] }],
    })
  if (want.body && item.bullets.length > 0)
    ops.push({
      op: 'addElement',
      target,
      kind: 'textbox',
      offset: { x, y: Math.round(cy * 0.26), cx: width, cy: Math.round(cy * 0.66) },
      paragraphs: item.bullets.map((b) => ({
        runs: [{ text: b.text, fontSize: Math.max(BODY_PT - 2 * b.level, 14) }],
        level: b.level,
        bullet: { type: 'char', char: '\u2022' },
      })),
    })
  return ops
}
