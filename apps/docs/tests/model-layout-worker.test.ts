import {
  buildBlankDocx,
  parseDocx,
  readSections,
  readSectionSettings,
} from '@genoffice/docx-engine'
import { expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import { EditorState } from '@tiptap/pm/state'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { buildPageCuts } from '../src/renderer/pagination-cuts'
import { sliceWithLineSplit } from '../src/renderer/pagination-lines'
import { measureBlocks } from '../src/renderer/pagination-measure'
import { modelLayoutEnvironment } from '../src/renderer/model-layout-environment'
import * as pagination from '../src/renderer/pagination-model-layout'
import { runModelLayoutPort } from '../src/renderer/model-layout-worker'
import { INITIAL_LAYOUT_BLOCKS } from '../src/renderer/model-layout-protocol'
import type {
  LayoutRequest,
  LayoutResponse,
  LayoutAncestor,
} from '../src/renderer/model-layout-protocol'
import { sectionGeoms } from '../src/renderer/pagination-sections'

it('publishes cloned geometry through a port, discards canceled splices, and reads the current page', async () => {
  const parsed = await parseDocx(await buildBlankDocx())
  const sections = readSections(parsed)
  const settings = {
    sections,
    geoms: sectionGeoms(sections).map((g) => ({ ...g, contentHeight: 40 })),
    hfHeights: [],
    endnotes: [],
    noteSeparatorHeight: 0,
    bottomOverhang: 0,
    titlePg: [],
    pageNumberFormats: [],
  }
  const ancestor = (tag: string, className = ''): LayoutAncestor => ({ tag, className, style: '' })
  const environment = modelLayoutEnvironment(parsed)
  const port = new MessageChannel(),
    replies: LayoutResponse[] = []
  port.port1.onmessage = (e) => replies.push(e.data)
  const send = (m: LayoutRequest) => port.port1.postMessage(m)
  const next = async <T extends LayoutResponse['type']>(type: T, revision?: number) => {
    let found: Extract<LayoutResponse, { type: T }> | undefined
    await vi.waitFor(() => {
      const error = replies.find((r) => r.type === 'error')
      if (error?.type === 'error') throw new Error(error.message)
      found = replies.find(
        (r) => r.type === type && (!('revision' in r) || r.revision === revision),
      ) as typeof found
      expect(found).toBeDefined()
    })
    return found!
  }
  const bounds = function (this: HTMLElement) {
    const parent = this.parentElement
    const index = parent ? Array.from(parent.children).indexOf(this) : 0
    return new DOMRect(
      0,
      index * 24,
      400,
      this.matches('.doc-page') ? this.childElementCount * 24 : 24,
    )
  }
  const rect = vi.spyOn(HTMLElement.prototype, 'getBoundingClientRect').mockImplementation(bounds)
  const rects = vi.spyOn(HTMLElement.prototype, 'getClientRects').mockImplementation(function (
    this: HTMLElement,
  ) {
    return [bounds.call(this)] as unknown as DOMRectList
  })
  const width = vi.spyOn(HTMLElement.prototype, 'offsetWidth', 'get').mockReturnValue(400)
  const oldRange = Object.getOwnPropertyDescriptor(Range.prototype, 'getClientRects')
  const oldFonts = Object.getOwnPropertyDescriptor(document, 'fonts')
  Object.defineProperty(Range.prototype, 'getClientRects', { configurable: true, value: thisRange })
  function thisRange(this: Range) {
    return this.startContainer.parentElement?.getClientRects() ?? []
  }
  Object.defineProperty(document, 'fonts', {
    configurable: true,
    value: Object.assign(new EventTarget(), { ready: Promise.resolve() }),
  })
  const dispose = vi.fn()
  const stop = runModelLayoutPort(port.port2, dispose)
  const para = (text: string) => ({
    node: { type: 'docParagraph', content: [{ type: 'text', text }] },
  })
  const begin = (
    revision: number,
    from: number,
    remove: number,
  ): Extract<LayoutRequest, { type: 'begin' }> => ({
    type: 'begin',
    revision,
    from,
    remove,
    prefix: false,
    settings,
    marginTopPx: 0,
    hasVertical: false,
  })
  try {
    await next('ready')
    send({
      type: 'init',
      environment,
      appearance: {
        html: ancestor('html'),
        body: ancestor('body'),
        ancestors: [ancestor('div', 'editor-scroll')],
        css: [],
        pageAttributes: { class: 'doc-page', style: 'width:400px' },
      },
      fallback: readSectionSettings(parsed),
      mirrorMargins: false,
    })
    send(begin(1, 0, 0))
    send({ type: 'append', revision: 1, blocks: [para('one'), para('two')] })
    send({ type: 'solve', revision: 1 })
    const first = await next('layout', 1)
    expect(first.layout.blocks.map((b) => b.sourcePos)).toEqual([0, 5])
    expect(first.layout).not.toHaveProperty('document')
    expect(first.layout.blocks.every((b) => !b.el)).toBe(true)
    send(begin(2, 0, 1))
    send({ type: 'append', revision: 2, blocks: [para('discarded')] })
    send({ type: 'cancel', revision: 2 })
    send({ ...begin(3, 1, 1), visiblePages: [0, 100] })
    send({ type: 'append', revision: 3, blocks: [para('edited'), para('three')] })
    send({ type: 'solve', revision: 3 })
    const final = await next('layout', 3)
    expect(final.layout.blocks.map((b) => b.sourcePos)).toEqual([0, 5, 13])
    const reference = new Editor({
      extensions: editorExtensions,
      element: document.createElement('div'),
      content: { type: 'doc', content: ['one', 'edited', 'three'].map((text) => para(text).node) },
    })
    try {
      const { blocks } = measureBlocks(
        reference.view.dom,
        reference.view.dom.getBoundingClientRect().top,
        1,
      )
      const height = Math.max(...blocks.map((b) => b.top + b.height))
      const slices = sliceWithLineSplit(blocks, settings.geoms, height, 1)
      const cuts = buildPageCuts(blocks, slices, settings.geoms, settings.hfHeights)
      expect(cuts.length).toBeGreaterThan(1)
      expect(final.layout.cuts).toEqual(cuts)
    } finally {
      reference.destroy()
    }
    send({ type: 'page', revision: 3, publication: final.publication, request: 1, index: 0 })
    const visible = (await next('page', 3)).body
    expect(visible).toHaveProperty('content')
    expect(final.layout.preparedPages).toEqual([{ index: 0, body: visible }])
    // Undo while the edited revision is still measuring. The restored text
    // crosses the port as new PM nodes, and its last page must immediately work.
    const paginate = vi.spyOn(pagination, 'paginateModelDocument')
    const createState = vi.spyOn(EditorState, 'create')
    try {
      paginate.mockImplementationOnce(
        (source) =>
          new Promise((_resolve, reject) => {
            source.signal.addEventListener('abort', () => reject(source.signal.reason), {
              once: true,
            })
          }),
      )
      send(begin(4, 0, 1))
      send({ type: 'append', revision: 4, blocks: [para('中文')] })
      send({ type: 'solve', revision: 4 })
      await vi.waitFor(() => expect(paginate).toHaveBeenCalledTimes(1))
      const stateCreations = createState.mock.calls.length
      send({ type: 'cancel', revision: 4 })
      send({ ...begin(5, 0, 1), visiblePages: [0] })
      send({ type: 'append', revision: 5, blocks: [para('one')] })
      send({ type: 'solve', revision: 5 })
      const restored = await next('layout', 5)
      expect(paginate.mock.calls[0][0].signal.aborted).toBe(true)
      expect(paginate).toHaveBeenCalledTimes(1)
      expect(createState.mock.calls).toHaveLength(stateCreations)
      expect(restored.partial).toBe(false)
      expect(restored.publication).toBeGreaterThan(final.publication)
      expect(restored.layout.cuts).toEqual(final.layout.cuts)
      expect(restored.layout.preparedPages).toEqual([{ index: 0, body: visible }])
      send({
        type: 'page',
        revision: 5,
        publication: restored.publication,
        request: 2,
        index: restored.layout.cuts.length - 1,
      })
      expect((await next('page', 5)).body).toHaveProperty('content')
      expect(createState.mock.calls).toHaveLength(stateCreations)

      // A fully measured edit also leaves the restored revision as the seed
      // for a different paragraph typed immediately after undo.
      send(begin(6, 0, 1))
      send({ type: 'append', revision: 6, blocks: [para('changed')] })
      send({ type: 'solve', revision: 6 })
      await next('layout', 6)
      send(begin(7, 0, 1))
      send({ type: 'append', revision: 7, blocks: [para('one')] })
      send({ type: 'solve', revision: 7 })
      await next('layout', 7)
      send(begin(8, 1, 1))
      send({ type: 'append', revision: 8, blocks: [para('changed elsewhere')] })
      send({ type: 'solve', revision: 8 })
      await next('layout', 8)
      expect(paginate.mock.lastCall?.[2]?.previous?.document.firstChild?.textContent).toBe('one')

      settings.geoms[0].contentHeight = 500
      send(begin(9, 0, 0))
      send({ type: 'solve', revision: 9 })
      const resized = await next('layout', 9)
      expect(paginate).toHaveBeenCalledTimes(4)
      expect(resized.layout.cuts.length).toBeLessThan(restored.layout.cuts.length)

      send(begin(10, 0, 1))
      send({ type: 'append', revision: 10, blocks: [{ ...para('one'), meta: { keepNext: true } }] })
      send({ type: 'solve', revision: 10 })
      await next('layout', 10)
      expect(paginate).toHaveBeenCalledTimes(5)
    } finally {
      createState.mockRestore()
      paginate.mockRestore()
    }
    send({ ...begin(11, 0, 3), prefix: true })
    send({
      type: 'append',
      revision: 11,
      blocks: Array.from({ length: INITIAL_LAYOUT_BLOCKS }, (_, i) => para(`prefix ${i}`)),
    })
    const initial = await next('layout', 11)
    expect(initial.partial).toBe(true)
    expect(initial.layout.preparedPages?.[0]).toMatchObject({
      index: 0,
      body: { content: { blocks: expect.arrayContaining([expect.objectContaining({ from: 0 })]) } },
    })
    expect(initial.layout).not.toHaveProperty('paint')
    await next('opening-complete', 11)
    send({ type: 'append', revision: 11, blocks: [para('tail kept')] })
    send({ type: 'solve', revision: 11 })
    await vi.waitFor(() => {
      const complete = replies.find((r) => r.type === 'layout' && r.revision === 11 && !r.partial)
      expect(complete).toMatchObject({ layout: { blocks: { length: INITIAL_LAYOUT_BLOCKS + 1 } } })
    })
    send({ type: 'close' })
    await vi.waitFor(() => expect(dispose).toHaveBeenCalledOnce())
  } finally {
    stop()
    port.port1.close()
    rect.mockRestore()
    rects.mockRestore()
    width.mockRestore()
    if (oldRange) Object.defineProperty(Range.prototype, 'getClientRects', oldRange)
    else Reflect.deleteProperty(Range.prototype, 'getClientRects')
    if (oldFonts) Object.defineProperty(document, 'fonts', oldFonts)
    else Reflect.deleteProperty(document, 'fonts')
  }
})
