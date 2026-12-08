/** addInk: ink written as an InkML content part, never offered to the AI. */
import { describe, it, expect } from 'vitest'
import { createBlankPptx, openPptx, solidPng, type PictureElement } from '@genoffice/pptx-engine'
import { OP_DOCS } from '../src/op-docs'
import { runTxn } from '../src/ops/executor'
import '../src/ops/index'

const PICTURE = Buffer.from(solidPng(2, 2, [255, 0, 0])).toString('base64')
const stroke = { color: 'ff0000', points: [360000, 360000, 720000, 540000], picture: PICTURE }

describe('ink ops', () => {
  it('writes several strokes in one transaction, each an ink element', async () => {
    const opened = await openPptx(await createBlankPptx())
    const r = runTxn(opened, {
      ops: [
        { op: 'addInk', target: { slide: 0 }, ...stroke },
        {
          op: 'addInk',
          target: { slide: 0 },
          ...stroke,
          tool: 'highlighter',
          brush: { width: 31748, height: 127000 },
        },
      ],
    })
    expect(r.failures ?? []).toEqual([])
    const ink = opened.deck.slides[0]!.elements.filter(
      (el): el is PictureElement => el.type === 'picture' && !!el.ink,
    )
    expect(ink.map((el) => el.ink!.traces[0]!.highlighter ?? false)).toEqual([false, true])
    expect(ink[1]!.ink!.traces[0]!.height).toBeCloseTo(127000, -1)
    expect(opened.archive.entries.has('ppt/ink/ink2.xml')).toBe(true)
  })

  it('writes "strokes" as one ink element with a trace each', async () => {
    const opened = await openPptx(await createBlankPptx())
    const { picture, ...one } = stroke
    const r = runTxn(opened, {
      ops: [
        {
          op: 'addInk',
          target: { slide: 0 },
          picture,
          strokes: [one, { ...one, points: [900000, 360000, 900000, 720000], timeOffset: 800 }],
        },
      ],
    })
    expect(r.failures ?? []).toEqual([])
    const ink = opened.deck.slides[0]!.elements.filter(
      (el): el is PictureElement => el.type === 'picture' && !!el.ink,
    )
    expect(ink.map((el) => el.ink!.traces.length)).toEqual([2])
    expect(opened.archive.entries.has('ppt/ink/ink2.xml')).toBe(false)
    expect(opened.archive.readText('ppt/ink/ink1.xml')).toContain(' timeOffset="800">')
    const fail = (strokes: unknown) =>
      runTxn(opened, { ops: [{ op: 'addInk', target: { slide: 0 }, picture, strokes }] })
        .failures?.[0]?.error
    expect(fail([])).toContain('"strokes"')
    expect(fail([{ ...one, points: [1] }])).toContain('strokes[0].points')
  })

  // what PowerPoint saved after a pen stroke and then a highlighter stroke in one show
  it("writes a show's highlighter and pen as a part each: the highlighter's first, with no pressure channel", async () => {
    const opened = await openPptx(await createBlankPptx())
    const { picture, ...pen } = stroke
    const highlighter = { ...pen, color: 'ffff00', tool: 'highlighter' as const }
    const r = runTxn(opened, {
      ops: [
        { op: 'addInk', target: { slide: 0 }, picture, strokes: [highlighter] },
        { op: 'addInk', target: { slide: 0 }, picture, strokes: [pen, pen] },
      ],
    })
    expect(r.failures ?? []).toEqual([])
    const [low, top] = ['ppt/ink/ink1.xml', 'ppt/ink/ink2.xml'].map((path) =>
      opened.archive.readText(path)!,
    )
    expect(low.match(/<inkml:channel name="(\w)"/g)).toHaveLength(2)
    expect(low).toContain('name="width" value="0.08819" units="cm"')
    expect(low).toContain('name="height" value="0.35278" units="cm"')
    expect(low).toContain('name="tip" value="rectangle"')
    expect(low).toContain('name="rasterOp" value="maskPen"')
    expect(top.match(/<inkml:channel name="(\w)"/g)).toHaveLength(3)
    expect(top).toContain('name="width" value="0.05292" units="cm"')
    expect(top.match(/<inkml:trace\b/g)).toHaveLength(2)
    const slide = opened.archive.readText(opened.deck.slides[0]!.path)!
    expect(slide.match(/<p:contentPart\b/g)).toHaveLength(2)
    expect(slide.match(/<p:pic>/g)).toHaveLength(2)
    const ink = opened.deck.slides[0]!.elements.filter(
      (el): el is PictureElement => el.type === 'picture' && !!el.ink,
    )
    expect(ink.map((el) => !!el.ink!.traces[0]!.highlighter)).toEqual([true, false])
  })

  it('refuses a stroke without points, colour or picture', async () => {
    const opened = await openPptx(await createBlankPptx())
    const fail = (op: Record<string, unknown>) =>
      runTxn(opened, { ops: [{ op: 'addInk', target: { slide: 0 }, ...op }] }).failures?.[0]?.error
    expect(fail({ ...stroke, points: [1] })).toContain('"points"')
    expect(fail({ ...stroke, color: 'red' })).toContain('"color"')
    expect(fail({ ...stroke, picture: undefined })).toBeTruthy()
    expect(fail({ ...stroke, brush: { width: 0, height: 5 } })).toContain('brush.width')
  })

  it('is not offered to the AI', () => {
    expect(OP_DOCS.addInk!.aiCallable).toBe(false)
  })
})
