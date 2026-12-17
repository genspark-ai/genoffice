import {
  addDiagram,
  buildTimingXml,
  createBlankPptx,
  elementSpid,
  openPptx,
  readSlideTimingXml,
  type PassthroughElement,
} from '@genoffice/pptx-engine'
import type { GroupRenderNode, RenderNode } from '@genoffice/pptx-render'
import { describe, expect, it } from 'vitest'
import { diagramPartOf } from '../src/main/anim-targets'
import { buildSteps, computeNodeStates } from '../src/renderer/animation-play'
import { hasMemberWhere } from '../src/renderer/group-members'
import type { AnimationItem } from '../src/shared/ipc'

/** The effect PowerPoint writes on one shape of a diagram, as the engine reads it back */
function partEffect(spid: number, dgm: string): string {
  const xml = buildTimingXml([
    { spid, effect: 'wipe', trigger: 'onClick', durationMs: 500, delayMs: 0 },
  ]).replaceAll(
    `<p:spTgt spid="${spid}"/>`,
    `<p:spTgt spid="${spid}"><p:graphicEl>${dgm}</p:graphicEl></p:spTgt>`,
  )
  return readSlideTimingXml(`</p:cSld>${xml}</p:sld>`)[0]!.presetXml!
}

async function diagram() {
  const opened = await openPptx(await createBlankPptx())
  const made = addDiagram(opened, 0, {
    layout: 'basicProcess',
    items: [{ text: 'One' }, { text: 'Two' }, { text: 'Three' }],
    offset: { x: 914400, y: 914400, cx: 8229600, cy: 2743200 },
  })!
  const frame = made.slide.elements.find((e) => e.id === made.elementId) as PassthroughElement
  return { frame, spid: elementSpid(frame)!, ids: frame.diagram!.ids! }
}

describe('an effect on one shape of a diagram, for the window', () => {
  it('names the shapes of the drawing that draw the part, and its text', async () => {
    const { frame, spid, ids } = await diagram()
    const part = diagramPartOf(frame, partEffect(spid, `<a:dgm id="${ids[1]}"/>`))!
    const own = frame.previewShapes!.filter((sh) => sh.modelId === ids[1])
    expect(own.length).toBeGreaterThan(0)
    expect(part.ids).toEqual(own.map((sh) => sh.id))
    expect(part.text).toBe('Two')
  })

  it('names none for the background or a part the drawing has no shape for', async () => {
    const { frame, spid, ids } = await diagram()
    expect(diagramPartOf(frame, partEffect(spid, `<a:dgm id="${ids[0]}" bldStep="bg"/>`))).toEqual({
      ids: [],
      text: '',
    })
    expect(diagramPartOf(frame, partEffect(spid, '<a:dgm id="{NOT-THERE}"/>'))).toEqual({
      ids: [],
      text: '',
    })
  })

  it('is the whole object for an effect without a part, and for a drawing without ids', async () => {
    const { frame, spid, ids } = await diagram()
    expect(diagramPartOf(frame, undefined)).toBeUndefined()
    const bare: PassthroughElement = {
      ...frame,
      previewShapes: frame.previewShapes!.map(({ modelId: _id, ...sh }) => sh) as never,
    }
    expect(diagramPartOf(bare, partEffect(spid, `<a:dgm id="${ids[1]}"/>`))).toBeUndefined()
  })
})

describe('the show playing an effect on a part of a diagram', () => {
  const item = (o: Partial<AnimationItem>): AnimationItem => ({
    sourceId: 'frame',
    targetName: 'Diagram',
    effect: 'fade',
    trigger: 'onClick',
    durationMs: 500,
    delayMs: 0,
    ...o,
  })
  const steps = buildSteps([
    item({ partIds: ['box1', 'text1'] }),
    item({ partIds: ['box2'] }),
    item({ partIds: [] }),
  ])

  it('hides the shapes of each part until its step, and never the diagram itself', () => {
    const before = computeNodeStates(steps, 0, null, 540)
    expect([...before.keys()].sort()).toEqual(['box1', 'box2', 'text1'])
    expect([...before.values()].every((st) => st.hidden)).toBe(true)

    const first = computeNodeStates(steps, 1, null, 540)
    expect(first.get('box1')!.hidden).toBe(false)
    expect(first.get('text1')!.hidden).toBe(false)
    expect(first.get('box2')!.hidden).toBe(true)
    expect(first.has('frame')).toBe(false)
  })

  it('fades every shape of the part together', () => {
    const mid = computeNodeStates(steps, 0, 250, 540)
    expect(mid.get('box1')!.opacity).toBeCloseTo(mid.get('text1')!.opacity)
    expect(mid.get('box1')!.opacity).toBeGreaterThan(0)
    expect(mid.get('box1')!.opacity).toBeLessThan(1)
  })
})

describe('which groups the show draws member by member', () => {
  const node = (sourceId: string, o?: object): RenderNode =>
    ({ id: sourceId, sourceId, type: 'shape', ...o }) as unknown as RenderNode
  const group = (sourceId: string, children: RenderNode[], o?: object): GroupRenderNode =>
    node(sourceId, { type: 'group', children, ...o }) as GroupRenderNode
  const diagram = group('frame', [node('box1'), node('box2')], { smartArt: {} })
  const on =
    (...ids: string[]) =>
    (n: RenderNode) =>
      ids.includes(n.sourceId)

  it('a diagram with an effect on one of its shapes, on the slide or inside a group', () => {
    expect(hasMemberWhere(diagram, on('box2'))).toBe(true)
    expect(hasMemberWhere(group('outer', [node('card'), diagram]), on('box2'))).toBe(true)
  })

  it('not one whose effects are all on itself or on other objects', () => {
    expect(hasMemberWhere(diagram, on('frame', 'card'))).toBe(false)
    expect(hasMemberWhere(group('outer', [node('card'), diagram]), on('outer'))).toBe(false)
  })
})
