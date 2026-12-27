import { tmpdir } from 'node:os'
import { beforeAll, beforeEach, describe, expect, it, vi } from 'vitest'

const handlers = new Map<string, (...args: never[]) => unknown>()
const render = vi.hoisted(() => ({ failOn: '' }))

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
vi.mock('@genoffice/pptx-render', async (original) => {
  const real = await original<typeof import('@genoffice/pptx-render')>()
  return {
    ...real,
    buildRenderSlide: (...args: Parameters<typeof real.buildRenderSlide>) => {
      if (render.failOn && JSON.stringify(args[0].elements).includes(render.failOn)) {
        throw new Error('render failed')
      }
      return real.buildRenderSlide(...args)
    },
  }
})

import { createBlankPptx, openPptx, type Paragraph, type TextElement } from '@genoffice/pptx-engine'
import type { EditParagraph } from '@genoffice/pptx-ops'
import type { RenderSlide } from '@genoffice/pptx-render'
import { registerSlidesIpc } from '../src/main/slides-main'
import { sessions, takeSnapshot, type Session } from '../src/main/session-state'

const WC = 1
const event = { sender: { id: WC } } as never

function ipc(channel: string, ...args: unknown[]): unknown {
  const fn = handlers.get(channel)
  if (!fn) throw new Error(`handler not registered: ${channel}`)
  return (fn as (...a: unknown[]) => unknown)(event, ...args)
}

let session: Session
let sourceId: string

const paragraphs = (): Paragraph[] =>
  (session.opened.deck.slides[0]!.elements.find((el) => el.id === sourceId) as TextElement).text!
    .paragraphs
const copyOfText = (): Paragraph[] => structuredClone(paragraphs())
const deck = () => structuredClone(session.opened.deck.slides)

const LINK = 'https://example.com/'
const first: EditParagraph = { srcPara: 0, runs: [{ text: 'First', srcRun: 0 }] }
const linked: EditParagraph = {
  srcPara: 1,
  runs: [
    { text: 'see ', srcRun: 0 },
    { text: 'link', srcRun: 1 },
  ],
}
/** Enter at the end of the first paragraph, then a letter in the new one */
const entered: EditParagraph[] = [first, { srcPara: 0, runs: [{ text: '', srcRun: 0 }] }, linked]
const typed: EditParagraph[] = [first, { srcPara: 0, runs: [{ text: 'QZ', srcRun: 0 }] }, linked]

const editText = (state: EditParagraph[]) =>
  ipc('slides:edit-text', { slideIndex: 0, sourceId, paragraphs: state })
const keep = (states: EditParagraph[][]) =>
  ipc('slides:keep-undone-text', { slideIndex: 0, sourceId, states })

/** What the states give set one after the other, and each one alone, on the text as it is */
function outcomes() {
  editText(entered)
  const enteredAlone = copyOfText()
  editText(typed)
  const sequential = copyOfText()
  ipc('slides:undo')
  ipc('slides:undo')
  editText(typed)
  const typedAlone = copyOfText()
  ipc('slides:undo')
  session.undoStack.length = 0
  session.redoStack.length = 0
  return { enteredAlone, typedAlone, sequential }
}

beforeAll(() => {
  registerSlidesIpc()
})

beforeEach(async () => {
  render.failOn = ''
  sessions.clear()
  session = {
    path: '',
    fitWidthPx: 1280,
    undoStack: [],
    redoStack: [],
    opened: await openPptx(await createBlankPptx()),
  }
  sessions.set(WC, session)
  const added = ipc('slides:add-element', {
    slideIndex: 0,
    kind: 'rect',
    xPx: 10,
    yPx: 10,
    wPx: 400,
    hPx: 300,
    fitWidthPx: 1280,
    paragraphs: [{ runs: [{ text: 'First' }] }, { runs: [{ text: 'see ' }, { text: 'link' }] }],
  }) as { slide: RenderSlide; sourceId: string }
  sourceId = added.sourceId
  const [p0, p1] = paragraphs()
  Object.assign(p0!, { bullet: { type: 'char', char: '-' }, level: 1, align: 'left' })
  Object.assign(p1!, { align: 'center' })
  p1!.runs[1]!.hyperlink = LINK
  session.undoStack.length = 0
})

describe('typing undone in an open text, kept as redo steps of the deck', () => {
  it('redoes each state as it is on the text the edit opened with, the first one first', () => {
    const { enteredAlone, typedAlone, sequential } = outcomes()
    // set after the first state, the second is rebuilt from the wrong paragraphs
    expect(sequential).not.toEqual(typedAlone)
    expect(sequential[2]!.align).toBe('left')
    expect(sequential[2]!.runs[1]!.hyperlink).toBeUndefined()
    const before = deck()

    expect(keep([entered, typed])).toBe(true)
    expect(deck()).toEqual(before)
    expect(session.undoStack).toHaveLength(0)
    expect(session.redoStack).toHaveLength(2)

    ipc('slides:redo')
    expect(paragraphs()).toEqual(enteredAlone)
    ipc('slides:redo')
    expect(paragraphs()).toEqual(typedAlone)
    expect(paragraphs()[2]).toMatchObject({ align: 'center' })
    expect(paragraphs()[2]!.runs[1]!.hyperlink).toBe(LINK)
    expect(paragraphs()[1]).toMatchObject({ level: 1, bullet: { type: 'char' } })
    expect(session.redoStack).toHaveLength(0)
  })

  it('leaves a full undo stack as it is', () => {
    const snap = takeSnapshot(session)
    session.undoStack = Array.from({ length: 50 }, () => ({ ...snap }))
    const steps = [...session.undoStack]

    expect(keep([entered, typed])).toBe(true)
    expect(session.undoStack).toHaveLength(50)
    session.undoStack.forEach((step, i) => expect(step).toBe(steps[i]))
    expect(session.redoStack).toHaveLength(2)
  })

  it('changes nothing when a state cannot be set', () => {
    const snap = takeSnapshot(session)
    session.undoStack = [snap]
    session.redoStack = [snap]
    session.opLog = [{ seq: 1, source: 'edit', ops: [] }]
    session.opSeq = 1
    const before = deck()
    const entries = new Map(session.opened.archive.entries)

    render.failOn = 'QZ'
    expect(() => keep([entered, typed])).toThrow('render failed')
    render.failOn = ''

    expect(deck()).toEqual(before)
    expect(new Map(session.opened.archive.entries)).toEqual(entries)
    expect(session.undoStack).toEqual([snap])
    expect(session.undoStack[0]).toBe(snap)
    expect(session.redoStack).toEqual([snap])
    expect(session.redoStack[0]).toBe(snap)
    expect(session.opLog).toEqual([{ seq: 1, source: 'edit', ops: [] }])
    expect(session.opSeq).toBe(1)
  })
})
