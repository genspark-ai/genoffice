import { describe, it, expect } from 'vitest'
import {
  addElement,
  animOptionSections,
  createBlankPptx,
  getSlideAnimations,
  openPptx,
  savePptx,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import { listSlideAnimations } from '../src/ops/animation-ops'
import '../src/ops/index'

async function deck() {
  const opened = await openPptx(await createBlankPptx())
  const el = addElement(opened.deck.slides[0]!, {
    kind: 'textbox',
    offset: { x: 914400, y: 914400, cx: 1828800, cy: 914400 },
    paragraphs: [{ runs: [{ text: 'Hello' }] }],
  })
  const add = (fields: Record<string, unknown>) =>
    runTxn(opened, {
      ops: [{ op: 'addAnimation', target: { slide: 0, el: el.id }, ...fields }],
    })
  return { opened, add }
}

describe('addAnimation with Effect Options', () => {
  it('keeps the choices off their default, in the order of the lists, and reads them back', async () => {
    const { opened, add } = await deck()
    expect(add({ effect: 'spin', variant: 'half+counterclockwise' }).applied).toBe(true)
    expect(add({ effect: 'grow', variant: 'both+larger' }).applied).toBe(true)
    expect(add({ effect: 'wheel', variant: '4' }).applied).toBe(true)
    const slide = opened.deck.slides[0]!
    expect(getSlideAnimations(slide).map((a) => [a.effect, a.variant])).toEqual([
      ['spin', 'counterclockwise+half'],
      ['grow', undefined],
      ['wheel', '4'],
    ])
    expect(listSlideAnimations(slide).map((a) => a.variant)).toEqual([
      'counterclockwise+half',
      undefined,
      '4',
    ])
  })

  it('is saved as that option and read back from the file', async () => {
    const { opened, add } = await deck()
    expect(add({ effect: 'wheel', variant: '4' }).applied).toBe(true)
    expect(opened.deck.slides[0]!.bodySuffix).toContain('filter="wheel(4)"')
    const again = await openPptx(await savePptx(opened))
    expect(getSlideAnimations(again.deck.slides[0]!)[0]).toMatchObject({
      effect: 'wheel',
      variant: '4',
    })
  })

  it("refuses a value that is not one of the effect's own, naming its lists", async () => {
    const { opened, add } = await deck()
    const unknown = add({ effect: 'spin', variant: 'sideways' })
    expect(unknown.applied).toBe(false)
    expect(unknown.failures![0]!.error).toContain('"sideways" is not an option of spin')
    expect(unknown.failures![0]!.error).toContain(
      'direction: clockwise | counterclockwise (default clockwise)',
    )
    const twice = add({ effect: 'spin', variant: 'half+quarter' })
    expect(twice.failures![0]!.error).toContain('two choices for amount')
    for (const variant of [4, '', {}]) expect(add({ effect: 'wheel', variant }).applied).toBe(false)
    expect(getSlideAnimations(opened.deck.slides[0]!)).toEqual([])
  })

  it('refuses it on an effect without Effect Options, and next to presetXml', async () => {
    const { add } = await deck()
    const fade = add({ effect: 'fade', variant: 'vertical' })
    expect(fade.failures![0]!.error).toContain('"fade" has no Effect Options')
    const fly = add({ effect: 'flyIn', variant: 'left' })
    expect(fly.failures![0]!.error).toContain('its direction goes in "direction"')
    const swivel = add({ effect: 'basicSwivel', direction: 'left' })
    expect(swivel.failures![0]!.error).toContain('basicSwivel takes "variant"')
  })

  it('every effect with options takes each of its choices', async () => {
    const { add } = await deck()
    for (const effect of ['blinds', 'shapeIn', 'zoom', 'fadedZoom', 'transparency']) {
      for (const s of animOptionSections(effect)) {
        for (const variant of s.choices) {
          expect(add({ effect, variant }).applied, `${effect} ${variant}`).toBe(true)
        }
      }
    }
  })
})
