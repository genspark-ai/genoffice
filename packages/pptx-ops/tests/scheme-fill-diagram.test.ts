/**
 * A theme-linked fill on a diagram step: the diagram formatter writes plain colours, so it gets
 * the shade the theme of the slide resolves to (and the font colour of a diagram takes the same path).
 */
import { describe, expect, it } from 'vitest'
import {
  createBlankPptx,
  openPptx,
  type OpenedPptx,
  type PassthroughElement,
  resolveSchemePick,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import '../src/ops/index'

const M = 1_000_000
const BOX = { x: M, y: 2 * M, cx: 6 * M, cy: 3 * M }

const frame = (opened: OpenedPptx) =>
  opened.deck.slides[0]!.elements.find(
    (e) => e.type === 'passthrough' && e.kind === 'smartart',
  ) as PassthroughElement

async function deck(): Promise<OpenedPptx> {
  const opened = await openPptx(await createBlankPptx())
  const r = runTxn(opened, {
    ops: [
      {
        op: 'addSmartArt',
        target: { slide: 0 },
        layout: 'process',
        items: ['One', 'Two', 'Three'],
        offset: BOX,
        real: true,
      },
    ],
  })
  expect(r.failures ?? []).toEqual([])
  return opened
}

const run = (opened: OpenedPptx, op: Record<string, unknown>) =>
  runTxn(opened, { ops: [{ target: { slide: 0, el: frame(opened).id }, ...op } as never] })

describe('theme-linked colours on a diagram', () => {
  it('a scheme fill on a diagram step is drawn with the resolved hex', async () => {
    const opened = await deck()
    const r = run(opened, {
      op: 'setFill',
      fill: { scheme: 'accent1', lumMod: 60000, lumOff: 40000 },
      node: [1],
    })
    expect(r.failures ?? []).toEqual([])
    const hex = resolveSchemePick(opened.archive, opened.deck.slides[0]!, {
      scheme: 'accent1',
      lumMod: 60000,
      lumOff: 40000,
    }).slice(1)
    const drawn = frame(opened).diagram!.drawn
    expect(drawn.match(new RegExp(`<a:srgbClr val="${hex}"/>`, 'g'))).toHaveLength(1)
    // pins the documented limit: a diagram stores a plain colour, the theme link is not kept
    expect(drawn).not.toContain('schemeClr val="accent1"><a:lumMod')
  })

  it('a scheme font colour on a diagram is drawn with the resolved hex', async () => {
    const opened = await deck()
    const r = run(opened, {
      op: 'setFont',
      font: { colorScheme: { scheme: 'accent1', lumMod: 75000 } },
    })
    expect(r.failures ?? []).toEqual([])
    const hex = resolveSchemePick(opened.archive, opened.deck.slides[0]!, {
      scheme: 'accent1',
      lumMod: 75000,
    }).slice(1)
    const drawn = frame(opened).diagram!.drawn
    // the colour lands in a run property, not on a fill
    expect(drawn).toMatch(
      new RegExp(`<a:rPr\\b[^>]*>(?:(?!</a:rPr>)[\\s\\S])*<a:srgbClr val="${hex}"/>`),
    )
  })
})
