/**
 * An effect on one shape of a diagram (`<p:graphicEl><a:dgm id>`): it keeps its bytes, and
 * the diagram's drawing says which of its shapes the id names.
 */
import { describe, it, expect } from 'vitest'
import {
  addDiagram,
  animDiagramPart,
  animOnDiagramPart,
  buildTimingXml,
  createBlankPptx,
  elementSpid,
  getSlideAnimations,
  openPptx,
  readSlideTimingXml,
  savePptx,
  setSlideAnimations,
  type PassthroughElement,
  type SlideAnimation,
} from '../src/index'

const PART = '{9F2C1A44-0B1D-4C55-8E0A-0D6C1B2A3F10}'
const whole = (spid: number, o?: Partial<SlideAnimation>): SlideAnimation => ({
  spid,
  effect: 'wipe',
  trigger: 'onClick',
  durationMs: 500,
  delayMs: 0,
  ...o,
})
const onPart = (xml: string, spid: number, dgm: string): string =>
  xml.replaceAll(
    `<p:spTgt spid="${spid}"/>`,
    `<p:spTgt spid="${spid}"><p:graphicEl>${dgm}</p:graphicEl></p:spTgt>`,
  )
const body = (timing: string): string => `</p:cSld>${timing}</p:sld>`

describe('an effect on a part of a diagram', () => {
  it('is read with its bytes, which name the part', () => {
    const xml = onPart(buildTimingXml([whole(4)]), 4, `<a:dgm id="${PART}"/>`)
    const [read] = readSlideTimingXml(body(xml))
    expect(read).toMatchObject({ spid: 4, effect: 'wipe', trigger: 'onClick' })
    expect(animDiagramPart(read!.presetXml)).toBe(PART)
    expect(animOnDiagramPart(read!.presetXml)).toBe(true)
  })

  it('is written back on the part it came on', () => {
    const xml = onPart(buildTimingXml([whole(4), whole(4)]), 4, `<a:dgm id="${PART}"/>`)
    const read = readSlideTimingXml(body(xml))
    const again = buildTimingXml([read[1]!, { ...read[0]!, trigger: 'withPrev' }])
    expect(again).not.toContain('<p:spTgt spid="4"/>')
    expect(again.match(/<p:graphicEl><a:dgm id="[^"]+"\/><\/p:graphicEl>/g)).toHaveLength(
      xml.match(/<p:graphicEl>/g)!.length,
    )
    expect(readSlideTimingXml(body(again)).map((a) => animDiagramPart(a.presetXml))).toEqual([
      PART,
      PART,
    ])
  })

  it("names no shape when it is on the diagram's background", () => {
    const xml = onPart(buildTimingXml([whole(4)]), 4, `<a:dgm id="${PART}" bldStep="bg"/>`)
    const [read] = readSlideTimingXml(body(xml))
    expect(animOnDiagramPart(read!.presetXml)).toBe(true)
    expect(animDiagramPart(read!.presetXml)).toBeNull()
  })

  it('leaves an effect on the whole object and one on a paragraph as they were', () => {
    const anims = [whole(4), whole(5, { paragraph: 1 })]
    const read = readSlideTimingXml(body(buildTimingXml(anims)))
    expect(read).toEqual(anims)
    expect(animOnDiagramPart(read[0]!.presetXml)).toBe(false)
  })

  it('survives a save, and the drawing gives each shape the id of what it draws', async () => {
    const opened = await openPptx(await createBlankPptx())
    const made = addDiagram(opened, 0, {
      layout: 'basicProcess',
      items: [{ text: 'One' }, { text: 'Two' }, { text: 'Three' }],
      offset: { x: 914400, y: 914400, cx: 8229600, cy: 2743200 },
    })!
    const frame = made.slide.elements.find((e) => e.id === made.elementId) as PassthroughElement
    const ids = frame.previewShapes!.map((sh) => sh.modelId)
    expect(ids.every(Boolean)).toBe(true)
    expect(ids).toEqual(expect.arrayContaining(frame.diagram!.ids!))

    const spid = elementSpid(frame)!
    const part = frame.diagram!.ids![1]!
    const [kept] = readSlideTimingXml(
      body(onPart(buildTimingXml([whole(spid)]), spid, `<a:dgm id="${part}"/>`)),
    )
    setSlideAnimations(made.slide, [kept!, whole(spid, { effect: 'fade' })])
    const reopened = await openPptx(await savePptx(opened))
    const back = getSlideAnimations(reopened.deck.slides[0]!)
    expect(back.map((a) => animDiagramPart(a.presetXml))).toEqual([part, null])
    const again = reopened.deck.slides[0]!.elements.find(
      (e) => e.type === 'passthrough',
    ) as PassthroughElement
    expect(again.previewShapes!.some((sh) => sh.modelId === part)).toBe(true)
  })
})
