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

import { createBlankPptx, openPptx, savePptx, type TextElement } from '@genoffice/pptx-engine'
import { registerSlidesIpc } from '../src/main/slides-main'
import { sessions, type Session } from '../src/main/session-state'
import { insertShapeAt, insertTextBoxAt } from '../src/renderer/insert-actions'
import type { ActionCtx } from '../src/renderer/action-context'
import type { RenderSlide, ShapeRenderNode } from '@genoffice/pptx-render'

const WC = 1
const event = { sender: { id: WC } } as never

/** Forward a renderer call straight into the real main-process handler. */
function ipc(channel: string, ...args: unknown[]): unknown {
  const fn = handlers.get(channel)
  if (!fn) throw new Error(`handler not registered: ${channel}`)
  return (fn as (...a: unknown[]) => unknown)(event, ...args)
}

let session: Session
let applied: RenderSlide | null

beforeAll(() => {
  // registerSlidesIpc is guarded by a module-level flag, so it must run exactly once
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
  sessions.set(WC, session)
  applied = null

  // Only the four calls insertShapeAt makes; each lands on the real handler, so
  // the history stack under test is the one the user would actually undo.
  vi.stubGlobal('window', {
    slidesApi: {
      addElement: (op: unknown) => ipc('slides:add-element', op),
      flipElements: (op: unknown) => ipc('slides:flip-elements', op),
      beginHistoryBatch: () => ipc('slides:history-batch-begin'),
      endHistoryBatch: () => ipc('slides:history-batch-end'),
    },
  })
})

function ctx(): ActionCtx {
  return {
    slide: session.opened.deck.slides[0],
    current: 0,
    applySlide: (_i: number, updated: RenderSlide) => {
      applied = updated
    },
    setSelectedIds: () => {},
    setEditing: () => {},
  } as unknown as ActionCtx
}

function nodeCount(): number {
  return applied ? applied.nodes.length : 0
}

describe('drawing a line right-to-left is one undo step', () => {
  it('adds the line and both flips as a single undoable insert', async () => {
    await insertShapeAt(ctx(), 'lineArrow', { x: 400, y: 100, w: 200, h: 0, flipH: true })

    expect(nodeCount()).toBe(1)
    expect(session.undoStack).toHaveLength(1)

    ipc('slides:undo')

    // one undo must drop the line outright, not merely un-flip it
    expect(session.opened.deck.slides[0]!.elements).toHaveLength(0)
    expect(session.undoStack).toHaveLength(0)
  })

  it('collapses a bottom-to-top drag into one undo step too', async () => {
    await insertShapeAt(ctx(), 'lineArrow', { x: 100, y: 400, w: 0, h: 200, flipV: true })

    expect(nodeCount()).toBe(1)
    expect(session.undoStack).toHaveLength(1)
    ipc('slides:undo')
    expect(session.opened.deck.slides[0]!.elements).toHaveLength(0)
  })

  it('keeps a plain unflipped shape insert at one undo step', async () => {
    await insertShapeAt(ctx(), 'rect', { x: 10, y: 10, w: 100, h: 100 })

    expect(nodeCount()).toBe(1)
    expect(session.undoStack).toHaveLength(1)
    ipc('slides:undo')
    expect(session.opened.deck.slides[0]!.elements).toHaveLength(0)
  })
})

function element(i = 0): TextElement {
  return session.opened.deck.slides[0]!.elements[i] as TextElement
}

/** A commit from the text editor: one paragraph traced to the first one */
function type(text: string, align: 'left' | 'center' | 'right'): void {
  ipc('slides:edit-text', {
    slideIndex: 0,
    sourceId: element().id,
    paragraphs: [{ runs: [{ text, srcRun: 0 }], srcPara: 0, align }],
  })
}

/** The element's own bytes after a save, and the element as a reopened file reads it */
async function saved(i = 0) {
  const reopened = await openPptx(await savePptx(session.opened))
  const slide = reopened.deck.slides[0]!
  return { xml: slide.elements[i]!.anchor.originalXml, el: slide.elements[i] as TextElement }
}

describe('text in a newly drawn shape starts centred', () => {
  it.each(['rect', 'rightArrow'])('centres %s text both ways', async (kind) => {
    await insertShapeAt(ctx(), kind, { x: 100, y: 100, w: 300, h: 150 })

    expect(element().text?.anchor).toBe('middle')
    expect(element().text?.paragraphs[0]?.align).toBe('center')
    expect((applied?.nodes[0] as ShapeRenderNode | undefined)?.text?.anchor).toBe('middle')
  })

  it('stays centred after the first typing and a save and reopen', async () => {
    await insertShapeAt(ctx(), 'rect', { x: 100, y: 100, w: 300, h: 150 })
    // the editor sends the centring it shows
    type('hello', 'center')

    const { xml, el } = await saved()
    expect(xml).toContain('anchor="ctr"')
    expect(xml).toContain('algn="ctr"')
    expect(el.text?.anchor).toBe('middle')
    expect(el.text?.paragraphs[0]?.align).toBe('center')
    expect(el.text?.paragraphs[0]?.runs[0]?.text).toBe('hello')
  })

  it.each(['left', 'right'] as const)('saves %s alignment set while typing', async (align) => {
    await insertShapeAt(ctx(), 'rect', { x: 100, y: 100, w: 300, h: 150 })
    type('hello', 'center')
    type('hello', align)

    const { xml, el } = await saved()
    expect(xml).toContain(`algn="${align === 'left' ? 'l' : 'r'}"`)
    expect(el.text?.paragraphs[0]?.align).toBe(align)
  })

  it('leaves text boxes at the top left', async () => {
    await insertTextBoxAt(ctx(), { x: 100, y: 100, w: 300, h: 0 })

    const { xml } = await saved()
    expect(xml).not.toContain('anchor=')
    expect(xml).not.toContain('algn=')
  })

  it('gives lines no text body', async () => {
    await insertShapeAt(ctx(), 'lineArrow', { x: 100, y: 100, w: 300, h: 0 })

    const { xml } = await saved()
    expect(xml).not.toContain('txBody')
  })
})
