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
vi.mock('../src/main/shaped-metrics', () => ({
  shapedMetricsReady: async () => {},
  refineComplexWidths: async () => {},
  complexScriptOf: () => null,
  initShapedMetrics: () => {},
  gtMeasure: (t: string) => ({ width: t.length * 8 }),
  shapedFamily: () => null,
  shapedMeasure: () => ({ width: 0 }),
}))

import {
  appendRawElements,
  createBlankPptx,
  openPptx,
  type GroupElement,
  type TextElement,
} from '@genoffice/pptx-engine'
import type { GroupRenderNode, RenderSlide } from '@genoffice/pptx-render'
import { registerSlidesIpc } from '../src/main/slides-main'
import { sessions, type Session } from '../src/main/session-state'
import type { ObjectActions } from '../src/shared/ipc'

const WC = 1
const event = { sender: { id: WC } } as never

function ipc<T>(channel: string, ...args: unknown[]): T {
  const fn = handlers.get(channel)
  if (!fn) throw new Error(`handler not registered: ${channel}`)
  return (fn as (...a: unknown[]) => T)(event, ...args)
}

const XFRM =
  '<a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/>' +
  '<a:chOff x="0" y="0"/><a:chExt cx="914400" cy="914400"/></a:xfrm>'
const member = (id: number, text: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
  '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
  `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`
const grp = (id: number, inner: string) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="G${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
  `<p:grpSpPr>${XFRM}</p:grpSpPr>${inner}</p:grpSp>`

let session: Session
const top = () =>
  session.opened.deck.slides[0]!.elements.find((e) => e.type === 'group') as GroupElement
const sub = () => top().children.find((c) => c.type === 'group') as GroupElement
const direct = () => top().children.find((c) => c.type !== 'group') as TextElement
const deep = () => sub().children[1] as TextElement

beforeAll(() => {
  registerSlidesIpc()
})

beforeEach(async () => {
  sessions.clear()
  session = {
    path: '',
    fitWidthPx: 1280,
    undoStack: [],
    redoStack: [],
    opened: await openPptx(await createBlankPptx()),
  }
  appendRawElements(session.opened, 0, [
    grp(20, member(21, 'outer') + grp(22, member(23, 'inner a') + member(24, 'inner b'))),
  ])
  sessions.set(WC, session)
})

describe('format IPC on group members', () => {
  it('Action Settings on a member: the new ids of the member and its group come back, and one undo takes it out', () => {
    const before = { group: top().id, member: deep().id }
    const r = ipc<{ slide: RenderSlide; sourceId: string; groupId?: string } | null>(
      'slides:set-actions',
      {
        slideIndex: 0,
        sourceId: before.member,
        groupId: before.group,
        click: { link: { kind: 'action', action: 'lastslide' } },
      },
    )
    expect(r).not.toBeNull()
    // the slide was re-read: the answer names the same member where it now is
    expect(r!.groupId).toBe(top().id)
    expect(r!.sourceId).toBe(deep().id)
    const group = r!.slide.nodes.find((n) => n.sourceId === r!.groupId) as GroupRenderNode
    expect(JSON.stringify(group)).toContain(r!.sourceId)

    const read = ipc<ObjectActions>('slides:get-actions', 0, r!.sourceId, r!.groupId)
    expect(read.click?.link).toEqual({ kind: 'action', action: 'lastslide' })
    expect(ipc<ObjectActions>('slides:get-actions', 0, direct().id, top().id)).toEqual({})
    expect(top().anchor.originalXml).toMatch(/name="S24">\s*<a:hlinkClick\b/)

    expect(session.undoStack).toHaveLength(1)
    ipc('slides:undo')
    expect(top().anchor.originalXml).not.toContain('a:hlinkClick')
  })

  it('refuses an unsafe link on a member like on any object', () => {
    const r = ipc('slides:set-actions', {
      slideIndex: 0,
      sourceId: deep().id,
      groupId: top().id,
      click: { link: { kind: 'url', url: 'javascript:alert(1)' } },
    })
    expect(r).toBeNull()
    expect(session.undoStack).toHaveLength(0)
  })

  it('Align Text and paragraph alignment reach the members named with their group, as one undo step each', () => {
    const members = [
      { sourceId: direct().id, groupId: top().id },
      { sourceId: deep().id, groupId: top().id },
    ]
    expect(
      ipc('slides:set-text-anchor', {
        slideIndex: 0,
        sourceId: members[0]!.sourceId,
        sourceIds: [],
        members,
        anchor: 'bottom',
      }),
    ).not.toBeNull()
    expect([direct(), deep()].map((m) => m.text!.anchor)).toEqual(['bottom', 'bottom'])
    expect((sub().children[0] as TextElement).text!.anchor).not.toBe('bottom')
    expect(session.undoStack).toHaveLength(1)

    expect(
      ipc('slides:set-element-paragraph-format', {
        slideIndex: 0,
        sourceIds: [],
        members,
        align: 'center',
      }),
    ).not.toBeNull()
    expect([direct(), deep()].map((m) => m.text!.paragraphs[0]!.align)).toEqual([
      'center',
      'center',
    ])
    expect(top().anchor.originalXml.match(/algn="ctr"/g)).toHaveLength(2)
    expect(session.undoStack).toHaveLength(2)
    ipc('slides:undo')
    expect(top().anchor.originalXml).not.toContain('algn="ctr"')
    expect(top().anchor.originalXml.match(/anchor="b"/g)).toHaveLength(2)
  })
})
