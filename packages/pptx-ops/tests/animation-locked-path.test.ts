import { describe, it, expect } from 'vitest'
import { addElement, createBlankPptx, getSlideAnimations, openPptx } from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import { listSlideAnimations } from '../src/ops/animation-ops'
import '../src/ops/index'

const BOX = { x: 914400, y: 914400, cx: 1828800, cy: 914400 }

async function deckWithPath(pathLocked: boolean) {
  const opened = await openPptx(await createBlankPptx())
  const el = addElement(opened.deck.slides[0]!, {
    kind: 'textbox',
    offset: BOX,
    paragraphs: [{ runs: [{ text: 'Hello' }] }],
  })
  const r = runTxn(opened, {
    ops: [
      {
        op: 'setAnimations',
        target: { slide: 0 },
        items: [
          {
            sourceId: el.id,
            effect: 'motionPath',
            trigger: 'onClick',
            durationMs: 2000,
            delayMs: 0,
            motionPath: 'M 0 0 L 0.25 0.1',
            ...(pathLocked ? { pathLocked: true } : {}),
          },
        ],
      },
    ],
  })
  expect(r.applied).toBe(true)
  return { opened, id: el.id }
}

const move = (opened: Awaited<ReturnType<typeof deckWithPath>>['opened'], id: string) =>
  runTxn(opened, {
    ops: [
      {
        op: 'setTransform',
        target: { slide: 0, el: id },
        box: { ...BOX, x: BOX.x + opened.deck.size.cx / 10 },
      },
    ],
  })

describe('Origin > Locked through the ops layer', () => {
  it('a locked path stays on the slide when its object is moved, in the same edit', async () => {
    const { opened, id } = await deckWithPath(true)
    expect(opened.deck.slides[0]!.bodySuffix).toContain('pathEditMode="fixed"')
    expect(move(opened, id).applied).toBe(true)
    const slide = opened.deck.slides[0]!
    expect(getSlideAnimations(slide)[0]).toMatchObject({
      motionPath: 'M -0.1 0 L 0.15 0.1',
      pathLocked: true,
    })
    expect(listSlideAnimations(slide)[0]).toMatchObject({ pathLocked: true })
  })

  it('an unlocked path goes with its object', async () => {
    const { opened, id } = await deckWithPath(false)
    const before = opened.deck.slides[0]!.bodySuffix
    expect(move(opened, id).applied).toBe(true)
    expect(opened.deck.slides[0]!.bodySuffix).toBe(before)
  })
})
