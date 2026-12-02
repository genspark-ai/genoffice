import { tmpdir } from 'node:os'
import { beforeAll, beforeEach, describe, expect, it, vi } from 'vitest'

const handlers = new Map<string, (...args: never[]) => unknown>()

vi.mock('electron', () => ({
  app: {
    getPath: () => tmpdir(),
    getName: () => 'slides-test',
    getVersion: () => '0',
    whenReady: () => Promise.resolve(),
  },
  dialog: {},
  clipboard: { writeBuffer: () => {} },
  ipcMain: {
    handle: (channel: string, fn: (...args: never[]) => unknown) => handlers.set(channel, fn),
    on: () => {},
    removeHandler: () => {},
  },
  BrowserWindow: class {},
  webContents: { getAllWebContents: () => [], fromId: () => null },
  Menu: { buildFromTemplate: () => ({}), setApplicationMenu: () => {} },
  session: {
    defaultSession: { protocol: { handle: () => {} }, setDisplayMediaRequestHandler: () => {} },
  },
  nativeImage: {},
  shell: {},
  desktopCapturer: { getSources: async () => [] },
  WebContentsView: class {},
}))
// The shaping chain loads a harfbuzz wasm that cannot resolve in the unit-test env;
// nothing measured here renders text.
vi.mock('../src/main/shaped-metrics', () => ({
  shapedMetricsReady: async () => {},
  refineComplexWidths: async () => {},
  complexScriptOf: () => null,
  initShapedMetrics: () => {},
  gtMeasure: (t: string) => ({ width: t.length * 8 }),
  shapedFamily: () => null,
  shapedMeasure: () => ({ width: 0 }),
}))

import { appendRawElements, createBlankPptx, openPptx } from '@genoffice/pptx-engine'
import { registerSlidesIpc } from '../src/main/slides-main'
import { sessions, type Session } from '../src/main/session-state'
import { selectionTargets, fontTargets, takesEffects } from '../src/renderer/selection-targets'
import { isShapeNode } from '../src/renderer/components/context-tabs'
import {
  onElementTextColor,
  onElementTextOutline,
  onFontSize,
  onTextToggle,
} from '../src/renderer/style-actions'
import type { ActionCtx } from '../src/renderer/action-context'
import type { GroupElement, TextElement } from '@genoffice/pptx-engine'
import type { GroupRenderNode, RenderNode, RenderSlide } from '@genoffice/pptx-render'

const WC = 1
const event = { sender: { id: WC } } as never

function ipc(channel: string, ...args: unknown[]): unknown {
  const fn = handlers.get(channel)
  if (!fn) throw new Error(`handler not registered: ${channel}`)
  return (fn as (...a: unknown[]) => unknown)(event, ...args)
}

let session: Session
let rendered: RenderSlide

beforeAll(() => {
  registerSlidesIpc()
})

const SHADOW = { shadow: { color: '#00000066', blurRad: 50800, dist: 38100, dirDeg: 45 } }
const elements = () => session.opened.deck.slides[0]!.elements
const xmlOf = () =>
  elements()
    .map((e) => e.anchor.originalXml)
    .join('')

/** Two lone shapes, then a group of two more: a b [c d] */
beforeEach(async () => {
  sessions.clear()
  session = {
    path: '',
    fitWidthPx: 1280,
    undoStack: [],
    redoStack: [],
    opened: await openPptx(await createBlankPptx()),
  }
  sessions.set(WC, session)
  const add = (x: number) => {
    const r = ipc('slides:add-element', {
      slideIndex: 0,
      kind: 'rect',
      xPx: x,
      yPx: 10,
      wPx: 80,
      hPx: 60,
      fitWidthPx: 1280,
      paragraphs: [{ runs: [{ text: 'word' }] }],
    }) as { slide: RenderSlide; sourceId: string }
    rendered = r.slide
    return r.sourceId
  }
  add(10)
  add(110)
  const c = add(210)
  const d = add(310)
  rendered = (
    ipc('slides:group-elements', { slideIndex: 0, sourceIds: [c, d] }) as {
      slide: RenderSlide
    }
  ).slide
  session.undoStack.length = 0
  vi.stubGlobal('window', {
    slidesApi: { setElementFont: async (op: unknown) => ipc('slides:set-element-font', op) },
  })
})

function ctx(selectedIds = rendered.nodes.map((n) => n.sourceId)): ActionCtx {
  return {
    current: 0,
    selectedIds,
    findNodeCtx: (id: string) => {
      const node = rendered.nodes.find((n) => n.sourceId === id)
      return node ? { node } : null
    },
    groupIdOf: () => undefined,
    applySlide: (_i: number, updated: RenderSlide) => {
      rendered = updated
    },
  } as unknown as ActionCtx
}

describe('the objects a format pick reaches', () => {
  it('each selected shape, and the direct children of a selected group', () => {
    const [a, b, g] = rendered.nodes as [RenderNode, RenderNode, GroupRenderNode]
    expect(g.type).toBe('group')
    expect(selectionTargets(ctx(), isShapeNode)).toEqual([
      { sourceId: a.sourceId },
      { sourceId: b.sourceId },
      ...g.children.map((c) => ({ sourceId: c.sourceId, groupId: g.sourceId })),
    ])
    expect(fontTargets(ctx())).toEqual({
      sourceIds: [a.sourceId, b.sourceId],
      members: g.children.map((c) => ({ sourceId: c.sourceId, groupId: g.sourceId })),
    })
    // nothing to add for a selection with no group in it
    expect(fontTargets(ctx([a.sourceId]))).toEqual({ sourceIds: [a.sourceId] })
  })
})

describe('one pick on a multiple selection is one undo step', () => {
  it('Shape Effects reaches the shapes and the group members, and one undo takes it all back', () => {
    const before = xmlOf()
    const targets = selectionTargets(ctx(), isShapeNode)
    const r = ipc('slides:set-effects', {
      slideIndex: 0,
      sourceId: targets[0]!.sourceId,
      effects: SHADOW,
      targets,
    })
    expect(r).toBeTruthy()
    expect(xmlOf().match(/<a:outerShdw /g)).toHaveLength(4)
    const grp = elements().find((e) => e.type === 'group') as GroupElement
    expect(grp.children.every((c) => !!(c as TextElement).shadow)).toBe(true)
    expect(session.undoStack).toHaveLength(1)

    ipc('slides:undo')
    expect(xmlOf()).toBe(before)
    expect(session.undoStack).toHaveLength(0)
  })

  it('a member that takes no effects does not hold back the others', () => {
    const targets = [...selectionTargets(ctx(), isShapeNode), { sourceId: 'e_gone' }]
    expect(
      ipc('slides:set-effects', { slideIndex: 0, sourceId: 'x', effects: SHADOW, targets }),
    ).toBeTruthy()
    expect(xmlOf().match(/<a:outerShdw /g)).toHaveLength(4)
    expect(session.undoStack).toHaveLength(1)
  })

  it('Text Fill and Text Outline reach the group members too, each as one step', async () => {
    const runs = () =>
      elements()
        .flatMap((e) => (e.type === 'group' ? (e as GroupElement).children : [e]))
        .map((e) => (e as TextElement).text!.paragraphs[0]!.runs[0]!)
    onElementTextColor(ctx(), '#C00000')
    await new Promise((r) => setTimeout(r))
    expect(runs().map((r) => r.color)).toEqual(Array(4).fill('#C00000'))
    expect(session.undoStack).toHaveLength(1)

    await onElementTextOutline(ctx(), { widthPt: 1.5 })
    expect(runs().map((r) => r.outline)).toEqual(
      Array(4).fill({ color: '#C00000', widthEmu: 19050 }),
    )
    const grp = elements().find((e) => e.type === 'group')!
    expect(grp.anchor.originalXml.match(/<a:ln w="19050">/g)).toHaveLength(2)
    expect(session.undoStack).toHaveLength(2)

    ipc('slides:undo')
    expect(runs().some((r) => r.outline)).toBe(false)
    expect(runs().map((r) => r.color)).toEqual(Array(4).fill('#C00000'))
    ipc('slides:undo')
    expect(runs().some((r) => r.color === '#C00000')).toBe(false)
  })
})

const XFRM =
  '<a:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="1000000"/>' +
  '<a:chOff x="0" y="0"/><a:chExt cx="1000000" cy="1000000"/></a:xfrm>'
const SP_PR =
  '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="500000" cy="500000"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
const shapeXml = (id: number) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>${SP_PR}` +
  '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>word</a:t></a:r></a:p></p:txBody></p:sp>'
const picXml = (id: number) =>
  `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="P${id}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>` +
  `<p:blipFill><a:blip/><a:stretch><a:fillRect/></a:stretch></p:blipFill>${SP_PR}</p:pic>`
const grpXml = (id: number, inner: string) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="G${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
  `<p:grpSpPr>${XFRM}</p:grpSpPr>${inner}</p:grpSp>`

describe('a group inside a group, with a picture in it', () => {
  // [shape 41, [shape 43, picture 44]]
  let outerId: string
  beforeEach(() => {
    const r = appendRawElements(session.opened, 0, [
      grpXml(40, shapeXml(41) + grpXml(42, shapeXml(43) + picXml(44))),
    ])!
    outerId = r.elementIds[0]!
    rendered = (ipc('slides:get-render-slides') as RenderSlide[])[0]!
    session.undoStack.length = 0
  })
  const outerXml = () => elements().find((e) => e.id === outerId)!.anchor.originalXml

  it('the walker reaches every member through the inner group, named with the outer one', () => {
    const outer = rendered.nodes.find((n) => n.sourceId === outerId) as GroupRenderNode
    const inner = outer.children.find((c) => c.type === 'group') as GroupRenderNode
    expect(selectionTargets(ctx([outerId]), takesEffects)).toEqual(
      [outer.children[0]!, ...inner.children].map((c) => ({
        sourceId: c.sourceId,
        groupId: outerId,
      })),
    )
    expect(inner.children.map((c) => c.type)).toEqual(['shape', 'picture'])
    // text picks leave the picture out
    expect(fontTargets(ctx([outerId]))).toEqual({
      sourceIds: [],
      members: [outer.children[0]!, inner.children[0]!].map((c) => ({
        sourceId: c.sourceId,
        groupId: outerId,
      })),
    })
  })

  it('one effects pick reaches the two shapes and the picture, and one undo takes it back', () => {
    const before = outerXml()
    const targets = selectionTargets(ctx([outerId]), takesEffects)
    expect(
      ipc('slides:set-effects', {
        slideIndex: 0,
        sourceId: targets[0]!.sourceId,
        effects: SHADOW,
        targets,
      }),
    ).toBeTruthy()
    expect(outerXml().match(/<a:outerShdw /g)).toHaveLength(3)
    expect(outerXml()).toMatch(/<p:pic>.*<a:outerShdw .*<\/p:pic>/s)
    expect(session.undoStack).toHaveLength(1)
    ipc('slides:undo')
    expect(outerXml()).toBe(before)
    ipc('slides:redo')
    expect(outerXml().match(/<a:outerShdw /g)).toHaveLength(3)
  })

  it('Text Fill reaches the shape inside the inner group as the same undo step', async () => {
    onElementTextColor(ctx([outerId]), '#C00000')
    await new Promise((r) => setTimeout(r))
    expect(outerXml().match(/<a:srgbClr val="C00000"\/>/g)).toHaveLength(2)
    expect(session.undoStack).toHaveLength(1)
    ipc('slides:undo')
    expect(outerXml()).not.toContain('C00000')
  })

  it('Bold and the font size reach it too, and Bold on a bold group turns it off', async () => {
    const pick = async (act: () => void) => {
      act()
      await new Promise((r) => setTimeout(r))
      rendered = (ipc('slides:get-render-slides') as RenderSlide[])[0]!
    }
    await pick(() => onTextToggle(ctx([outerId]), 'bold'))
    expect(outerXml().match(/<a:rPr[^>]* b="1"/g)).toHaveLength(2)
    expect(session.undoStack).toHaveLength(1)
    await pick(() => onFontSize(ctx([outerId]), 30))
    expect(outerXml().match(/<a:rPr[^>]* sz="3000"/g)).toHaveLength(2)
    await pick(() => onTextToggle(ctx([outerId]), 'bold'))
    expect(outerXml()).not.toMatch(/<a:rPr[^>]* b="1"/)
    expect(session.undoStack).toHaveLength(3)
  })
})
