import { Schema } from '@tiptap/pm/model'
import { EditorState } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { applyModelRowFills } from '../src/renderer/pagination-model-tables'
import { createModelMeasureWindow } from '../src/renderer/editor/model-measure-window'
import {
  measureModelFlow,
  readNaturalModelWindow,
  sliceModelFlow,
  type ModelFlowSource,
} from '../src/renderer/pagination-model'
import { sliceWithLineSplit } from '../src/renderer/pagination-lines'
import { measureBlocks } from '../src/renderer/pagination-measure'
import {
  remeasureModelEdit,
  sameLocalFlowInputs,
  type ModelLayoutSeed,
} from '../src/renderer/pagination-model-edit'
import { buildBlockPlan } from '../src/renderer/pagination-plan'
import { paginateModelDocument } from '../src/renderer/pagination-model-layout'
import { MeasurementRecords } from '../src/renderer/pagination-measurement-records'

const originalRects = Object.getOwnPropertyDescriptor(Range.prototype, 'getClientRects')
beforeEach(() => {
  Object.defineProperty(Range.prototype, 'getClientRects', {
    configurable: true,
    writable: true,
    value(this: Range) {
      return this.startContainer.parentElement?.getClientRects() ?? []
    },
  })
})
afterEach(() => {
  if (originalRects) Object.defineProperty(Range.prototype, 'getClientRects', originalRects)
  else Reflect.deleteProperty(Range.prototype, 'getClientRects')
})

const schema = new Schema({
  nodes: {
    doc: { content: '(paragraph | table | float | docProtected)+' },
    docProtected: {
      atom: true,
      attrs: { fieldDisplay: { default: null } },
      toDOM: ({ attrs }) => ['div', { class: 'doc-toc-line' }, attrs.fieldDisplay.right],
    },
    table: {
      attrs: { widthPx: { default: null } },
      tableRole: 'table',
      content: 'docTableRow+',
      toDOM: () => ['table', { 'data-idx': '12' }, ['tbody', 0]],
    },
    docTableRow: {
      attrs: { heightTwips: { default: null }, heightRule: { default: null } },
      content: 'cell',
      toDOM: () => ['tr', 0],
    },
    cell: { content: 'paragraph', toDOM: () => ['td', 0] },
    float: {
      atom: true,
      toDOM: () => [
        'div',
        { class: 'doc-protected-floating doc-protected-pagepinned' },
        ['div', { class: 'doc-textbox' }],
      ],
    },
    paragraph: {
      attrs: { style: { default: null }, class: { default: null } },
      content: 'inline*',
      toDOM: (node) => ['p', node.attrs, 0],
    },
    picture: {
      inline: true,
      group: 'inline',
      toDOM: () => [
        'img',
        { class: 'doc-inline-img--wrap-square-left', style: 'float:left;margin-bottom:75px' },
      ],
    },
    text: { group: 'inline' },
  },
})

function setup(
  count: number,
  attrs?: (index: number) => { style?: string; class?: string } | null,
  pictureAt?: number,
) {
  const children = Array.from({ length: count }, (_, i) =>
    schema.nodes.paragraph.create(
      attrs?.(i),
      i === pictureAt
        ? [schema.text(String(i)), schema.nodes.picture.create()]
        : schema.text(String(i)),
    ),
  )
  const doc = schema.topNodeType.create(null, children)
  const state = EditorState.create({ doc })
  const host = document.createElement('div')
  const controller = new AbortController()
  const windows: number[] = []
  const source: ModelFlowSource = {
    doc,
    window: createModelMeasureWindow(host, state),
    signal: controller.signal,
    marginTopPx: 0,
    async prepare({ view }) {
      windows.push(view.state.doc.childCount)
      Array.from(view.dom.children).forEach((el, i) => {
        const rect = new DOMRect(0, i * 25, 400, 20)
        el.getBoundingClientRect = () => rect
        el.getClientRects = () => [rect] as unknown as DOMRectList
      })
    },
  }
  return { source, host, windows, controller }
}

describe('model-backed pagination', () => {
  it('composes a split and join from preserved downstream windows and matches a fresh flow', async () => {
    const { source, host, windows } = setup(274)
    source.prepare.sectionAt = () => 0
    source.records = new MeasurementRecords()
    const baseline = await measureModelFlow(source)
    expect(windows).toHaveLength(5)
    const transaction = EditorState.create({ doc: source.doc }).tr.split(2)
    const splitDoc = transaction.doc
    const forDoc = (doc: typeof splitDoc) => ({
      ...source,
      doc,
      window: createModelMeasureWindow(host, EditorState.create({ doc })),
    })
    const split = forDoc(splitDoc)
    windows.length = 0
    const composed = await measureModelFlow(split)
    expect(windows).toEqual([66])
    expect(composed).toEqual(await measureModelFlow({ ...split, records: undefined }))
    const joined = forDoc(EditorState.create({ doc: splitDoc }).tr.join(3).doc)
    expect(joined.doc.eq(source.doc)).toBe(true)
    windows.length = 0
    expect(await measureModelFlow(joined)).toEqual(baseline)
    expect(windows.length).toBeLessThan(5)
    expect(host.childElementCount).toBe(0)
  })

  it('distinguishes local decorations from presentation elsewhere', () => {
    const { source, host } = setup(14)
    const state = EditorState.create({ doc: source.doc })
    const window = (decorations: Decoration[]) =>
      createModelMeasureWindow(host, state, {
        decorations: () => DecorationSet.create(state.doc, decorations),
      })
    const w = window([])
    const clean = w.presentation(0, 3)
    const anotherTabStop = createModelMeasureWindow(host, state, { attributes: { tabindex: '0' } })
    expect(anotherTabStop.presentation(0, 3)).toEqual(clean)
    expect(anotherTabStop.render(0, 3).view.dom.tabIndex).toBe(-1)
    anotherTabStop.destroy()
    expect(
      window([Decoration.inline(19, 20, { style: 'font-size:28px' })]).presentation(0, 3),
    ).toEqual(clean)
    expect(
      window([Decoration.inline(1, 2, { style: 'font-size:28px' })]).presentation(0, 3),
    ).not.toEqual(clean)
    expect(
      window([Decoration.widget(1, () => document.createElement('span'))]).presentation(0, 3),
    ).toBeUndefined()
  })

  it('retains independent completed windows when a revision is interrupted', async () => {
    const { source, host, windows, controller } = setup(274)
    source.prepare.sectionAt = () => 0
    let fontEpoch: number | undefined = 1
    source.records = new MeasurementRecords(() => fontEpoch)
    await expect(measureModelFlow(source, async () => controller.abort())).rejects.toMatchObject({
      name: 'AbortError',
    })
    expect(windows).toHaveLength(2)
    windows.length = 0
    const revised = {
      ...source,
      signal: new AbortController().signal,
      window: createModelMeasureWindow(host, EditorState.create({ doc: source.doc })),
    }
    const after = await measureModelFlow(revised)
    expect(windows).toHaveLength(3)
    fontEpoch = 2
    windows.length = 0
    expect(await measureModelFlow(revised)).toEqual(after)
    expect(windows).toHaveLength(5)
    source.prepare.sectionAt = () => 1
    windows.length = 0
    expect(await measureModelFlow(revised)).toEqual(after)
    expect(windows).toHaveLength(5)
  })

  it('publishes growing measured prefixes without remounting or mutating earlier windows', async () => {
    const { source, windows } = setup(274)
    const settings = {
      sections: [],
      geoms: [{ contentHeight: 100, forceBreak: false }],
      hfHeights: [{ headerPx: 0, footerPx: 0 }],
      endnotes: [],
      noteSeparatorHeight: 0,
      bottomOverhang: 0,
      cuts: {},
    }
    const reports: Awaited<ReturnType<typeof paginateModelDocument>>[] = []
    const heights: number[] = []
    const final = await paginateModelDocument(source, settings, undefined, (layout) => {
      expect(layout.document).toBe(source.doc)
      reports.push(layout)
      heights.push(layout.blocks.at(-1)!.height)
    })
    expect(reports.map((r) => r.blocks.length)).toEqual([128, 256])
    expect(windows).toEqual([65, 66, 66, 66, 19])
    for (const [i, report] of reports.entries()) {
      expect(report.blocks.at(-1)!.height).toBe(heights[i])
      expect(report.blocks.at(-1)!.height).toBeLessThan(
        final.blocks[report.blocks.length - 1].height,
      )
      const completed = report.cuts.slice(0, -1)
      expect(completed).toEqual(final.cuts.slice(0, completed.length))
    }
  })

  it('publishes the opening paper from the first measured window and continues the same flow', async () => {
    const { source, windows } = setup(146)
    const settings = {
      sections: [],
      geoms: [{ contentHeight: 100, forceBreak: false }],
      hfHeights: [{ headerPx: 0, footerPx: 0 }],
      endnotes: [],
      noteSeparatorHeight: 0,
      bottomOverhang: 0,
      cuts: {},
    }
    const openings: Awaited<ReturnType<typeof paginateModelDocument>>[] = []
    const final = await paginateModelDocument(
      source,
      settings,
      undefined,
      (layout, prepared) => {
        if (openings.length === 0) {
          expect(windows).toEqual([33])
          expect(prepared?.mounted.view.isDestroyed).toBe(false)
          expect(prepared?.first).toBe(0)
        }
        openings.push(layout)
      },
      { opening: true },
    )
    expect(openings[0].document).toBe(source.doc)
    expect(openings[0].cuts.slice(0, -1)).toEqual(final.cuts.slice(0, openings[0].cuts.length - 1))
    expect(windows).toEqual([33, 66, 51])
    const canonical = await paginateModelDocument(source, settings)
    expect(final.cuts).toEqual(canonical.cuts)
    expect(final.blocks).toEqual(canonical.blocks)
  })

  it.each([
    { growth: 0, ink: 0, unequal: false, compatible: true, replay: true },
    { growth: 0, ink: 7, unequal: false, compatible: true, replay: false },
    { growth: 14, ink: 7, unequal: false, compatible: true, replay: false },
    { growth: 0, ink: 0, unequal: true, compatible: true, replay: false },
    { growth: 0, ink: 0, unequal: false, compatible: false, replay: false },
  ])(
    'remeasures edits with height delta $growth, ink delta $ink, unequal widths $unequal, independent tables $compatible',
    async ({ growth, ink, unequal, compatible, replay }) => {
      const { source, host } = setup(18)
      const changed = EditorState.create({ doc: source.doc }).tr.insertText('new', 17).doc
      const windows: number[] = []
      source.prepare = async ({ view }) => {
        let y = 0
        windows.push(view.state.doc.childCount)
        for (const el of view.dom.children) {
          const height = 20 + (el.textContent?.includes('new') ? growth : 0)
          const rect = new DOMRect(0, y, 400, height)
          el.getBoundingClientRect = () => rect
          el.getClientRects = () => [rect] as unknown as DOMRectList
          y += height + 5
        }
      }
      Range.prototype.getClientRects = function () {
        const element = this.startContainer.parentElement!
        const y = element.getBoundingClientRect().top
        const dy = 2 + (element.textContent?.includes('new') ? ink : 0)
        return [new DOMRect(0, y + dy, 80, 8)] as unknown as DOMRectList
      }
      let baseline: ModelLayoutSeed | undefined
      const settings = {
        sections: [],
        geoms: [{ contentHeight: 54, forceBreak: false, ...(unequal && { colWidths: [90, 140] }) }],
        hfHeights: [{ headerPx: 0, footerPx: 0 }],
        endnotes: [],
        noteSeparatorHeight: 0,
        bottomOverhang: 0,
        cuts: {},
      }
      const completed = await paginateModelDocument(source, settings, {
        remember: (seed) => {
          baseline = seed
        },
      })
      const flow = baseline!.flow
      const revised = {
        ...source,
        doc: changed,
        window: createModelMeasureWindow(host, EditorState.create({ doc: changed })),
      }
      const full = await measureModelFlow(revised)
      windows.length = 0
      expect((await remeasureModelEdit(revised, { document: source.doc, flow }))?.flow).toEqual(
        full,
      )
      expect(windows).toEqual([5])
      expect(host.childElementCount).toBe(0)
      windows.length = 0
      let next: ModelLayoutSeed | undefined
      const warm = await paginateModelDocument(revised, settings, {
        previous: { ...baseline!, independentTableFills: compatible ? true : undefined },
        completed,
        remember: (seed) => {
          next = seed
        },
      })
      expect(windows).toEqual([5])
      expect(next?.flow).toEqual(full)
      expect(warm.cuts === completed.cuts).toBe(replay)
      const cold = await paginateModelDocument(revised, settings)
      expect(warm).toEqual({
        ...cold,
        out: { ...cold.out, fillMs: expect.any(Number), sliceRunMs: expect.any(Number) },
      })
      const structural = { ...revised, doc: EditorState.create({ doc: changed }).tr.split(17).doc }
      expect(await remeasureModelEdit(structural, { document: source.doc, flow })).toBeUndefined()
    },
  )

  it.each([0, 20])(
    'remeasures consecutive TOC results with a %i px height change',
    async (growth) => {
      const { source, host, windows } = setup(24)
      const nodes = source.doc.content.content.slice()
      for (let i = 6; i <= 8; i++) {
        nodes[i] = schema.node('docProtected', {
          fieldDisplay: { kind: 'tocLine', left: String(i), right: '8' },
        })
      }
      const document = schema.node('doc', null, nodes.slice())
      const forDocument = (doc: typeof document): ModelFlowSource => ({
        ...source,
        doc,
        window: createModelMeasureWindow(host, EditorState.create({ doc })),
        async prepare({ view }) {
          windows.push(view.state.doc.childCount)
          let y = 0
          for (const el of view.dom.children) {
            const h =
              20 + (el.classList.contains('doc-toc-line') && el.textContent === '10' ? growth : 0)
            const rect = new DOMRect(0, y, 400, h)
            el.getBoundingClientRect = () => rect
            el.getClientRects = () => [rect] as unknown as DOMRectList
            y += h + 5
          }
        },
      })
      const setPage = (node: (typeof nodes)[number]) =>
        node.type.create({ fieldDisplay: { ...node.attrs.fieldDisplay, right: '10' } })
      nodes[6] = setPage(nodes[6])
      nodes[7] = schema.nodeFromJSON(nodes[7].toJSON())
      nodes[8] = setPage(nodes[8])
      const changed = schema.node('doc', null, nodes)
      const flow = await measureModelFlow(forDocument(document))
      const revised = forDocument(changed)
      const expected = await measureModelFlow(revised)
      windows.length = 0
      expect((await remeasureModelEdit(revised, { document, flow }))?.flow).toEqual(expected)
      expect(windows).toEqual([7])
      expect(host.childElementCount).toBe(0)
    },
  )

  it.each([0, 18])(
    'preserves split rows, float anchors and notes at an edit height delta of %i',
    async (growth) => {
      const { source, host } = setup(12)
      const cell = schema.node('cell', null, schema.node('paragraph', null, schema.text('row')))
      const table = schema.node('table', null, schema.node('docTableRow', null, cell))
      const doc = schema.node('doc', null, [
        ...source.doc.content.content,
        table,
        schema.node('float'),
      ])
      const forDoc = (doc: typeof source.doc): ModelFlowSource => ({
        ...source,
        doc,
        window: createModelMeasureWindow(host, EditorState.create({ doc })),
        metaOf: (idx) =>
          idx === 12
            ? { tableRowFlags: [{ isHeader: false, cantSplit: false, minHPx: 45 }] }
            : undefined,
        async prepare(window, fills) {
          if (fills) applyModelRowFills(window, fills)
          let y = 0
          const place = (el: Element, top: number, height: number) => {
            const rect = new DOMRect(0, top, 400, height)
            el.getBoundingClientRect = () => rect
            el.getClientRects = () => [rect] as unknown as DOMRectList
          }
          for (const el of window.view.dom.children) {
            const tr = el.querySelector('tr')
            let h = 20 + (el.textContent?.includes('new') ? growth : 0)
            if (tr) {
              h = Math.max(100, parseFloat(tr.style.height) || 0)
              place(tr, y, h)
              place(tr.cells[0], y, h)
              place(tr.querySelector('p')!, y, 100)
            }
            place(el, y, h)
            const float = el.querySelector('.doc-textbox')
            if (float) place(float, 3, 10) // pinned to the page; the anchor moves in flow
            y += h
          }
        },
      })
      Range.prototype.getClientRects = function () {
        const el = this.startContainer.parentElement!
        const top = el.getBoundingClientRect().top
        const offsets = el.closest('td') ? [0, 20, 40, 60, 80] : [0]
        return offsets.map((d) => new DOMRect(0, top + d, 50, 15)) as unknown as DOMRectList
      }
      const settings = {
        sections: [],
        geoms: [{ contentHeight: 54, forceBreak: false }],
        hfHeights: [],
        endnotes: [{ no: 1, id: '1', text: 'Note', height: 18 }],
        noteSeparatorHeight: 4,
        bottomOverhang: 0,
        cuts: {},
      }
      let previous: ModelLayoutSeed | undefined
      const complete = await paginateModelDocument(forDoc(doc), settings, {
        remember(seed) {
          previous = seed
        },
      })
      expect(complete.rowFills.size).toBe(1)
      expect(complete.floats).toHaveLength(1)
      expect(complete.blocks.some((b) => b.isEndnotes)).toBe(true)
      const changed = EditorState.create({ doc }).tr.insertText('new', 17).doc
      const revised = forDoc(changed)
      const warm = await paginateModelDocument(revised, settings, {
        previous,
        completed: complete,
        remember() {},
      })
      const cold = await paginateModelDocument(revised, settings)
      expect(warm.cuts === complete.cuts).toBe(growth === 0)
      expect([...warm.rowFills.keys()][0]).toBe([...complete.rowFills.keys()][0] + 3)
      expect(warm.floats[0].sourcePos).toBe(complete.floats[0].sourcePos + 3)
      expect(warm).toEqual({
        ...cold,
        out: { ...cold.out, fillMs: expect.any(Number), sliceRunMs: expect.any(Number) },
      })
    },
  )

  it.each(['column width', 'row height', 'cell text'])(
    'does not remount distant split tables after a change to %s',
    async (changed) => {
      const { source, host } = setup(18)
      const paragraph = (text: string) => schema.node('paragraph', null, schema.text(text))
      const table = (text: string, widthPx: number) =>
        schema.node(
          'table',
          { widthPx },
          schema.node('docTableRow', null, schema.node('cell', null, paragraph(text))),
        )
      const makeDocument = (width: number) => {
        const children = source.doc.content.content.slice()
        children[2] = table('edited table', width)
        children[8] = table('distant table', 400)
        children[13] = table('another table', 400)
        return schema.node('doc', null, children)
      }
      const mountedForFills: string[] = []
      const forDoc = (doc: typeof source.doc): ModelFlowSource => ({
        ...source,
        doc,
        window: createModelMeasureWindow(host, EditorState.create({ doc })),
        metaOf: (idx) =>
          idx === 12
            ? { tableRowFlags: [{ isHeader: false, cantSplit: false, minHPx: 45 }] }
            : undefined,
        async prepare(window, fills) {
          if (fills) applyModelRowFills(window, fills)
          let y = 0
          for (const [i, el] of Array.from(window.view.dom.children).entries()) {
            const tr = el.querySelector('tr')
            const node = window.view.state.doc.child(i)
            const width = node.attrs.widthPx ?? 400
            let h = 20
            const place = (node: Element, height: number) => {
              const rect = new DOMRect(0, y, width, height)
              node.getBoundingClientRect = () => rect
              node.getClientRects = () => [rect] as unknown as DOMRectList
            }
            if (tr) {
              if (fills?.size) mountedForFills.push(el.textContent!)
              h = Math.max(
                100,
                Number(node.firstChild?.attrs.heightTwips) / 15,
                parseFloat(tr.style.height) || 0,
              )
              place(tr, h)
              place(tr.cells[0], h)
              place(tr.querySelector('p')!, 100)
            }
            place(el, h)
            y += h
          }
        },
      })
      Range.prototype.getClientRects = function () {
        const el = this.startContainer.parentElement!
        const top = el.getBoundingClientRect().top
        const offsets = el.closest('td') ? [0, 20, 40, 60, 80] : [0]
        return offsets.map((d) => new DOMRect(0, top + d, 50, 15)) as unknown as DOMRectList
      }
      const settings = {
        sections: [],
        geoms: [{ contentHeight: 54, forceBreak: false }],
        hfHeights: [],
        endnotes: [],
        noteSeparatorHeight: 0,
        bottomOverhang: 0,
        cuts: {},
      }
      let previous: ModelLayoutSeed | undefined
      const original = makeDocument(400)
      const complete = await paginateModelDocument(forDoc(original), settings, {
        remember(seed) {
          previous = seed
        },
      })
      expect(complete.rowFills.size).toBe(3)
      const tablePos = original.resolve(0).posAtIndex(2, 0)
      const edit = EditorState.create({ doc: original }).tr
      if (changed === 'column width') edit.setNodeAttribute(tablePos, 'widthPx', 360)
      else if (changed === 'row height') edit.setNodeAttribute(tablePos + 1, 'heightTwips', 1950)
      else edit.insertText('new ', tablePos + 4)
      const revised = edit.doc
      const editedText = changed === 'cell text' ? 'new edited table' : 'edited table'
      const cold = await paginateModelDocument(forDoc(revised), settings)
      expect(mountedForFills).toEqual(expect.arrayContaining([editedText, 'distant table']))
      mountedForFills.length = 0
      const warm = await paginateModelDocument(forDoc(revised), settings, {
        previous,
        completed: complete,
        remember() {},
      })
      expect(mountedForFills).toContain(editedText)
      expect(mountedForFills).not.toContain('distant table')
      expect(mountedForFills).not.toContain('another table')
      expect(warm.cuts).toEqual(cold.cuts)
      expect(warm.rowFills).toEqual(cold.rowFills)
      expect(warm.blocks).toEqual(cold.blocks)
    },
  )

  it('uses retained browser lines only when a page requests them, at the current capacity', async () => {
    const { source, windows } = setup(3)
    Range.prototype.getClientRects = function () {
      const y = this.startContainer.parentElement!.getBoundingClientRect().top
      return [new DOMRect(0, y, 80, 8), new DOMRect(0, y + 12, 60, 8)] as unknown as DOMRectList
    }
    const { blocks, totalHeight } = await measureModelFlow(source)
    expect(blocks[0].paragraphLines?.boundaries).toHaveLength(1)
    expect(blocks.every((b) => !b.lineBoxes)).toBe(true)
    const page = [{ contentHeight: 17, forceBreak: false }]
    const mounted = source.window.render(0, 3)
    await source.prepare(mounted)
    const live = blocks.map(({ paragraphLines: _ink, ...block }, i) => ({
      ...block,
      el: mounted.view.dom.children[i] as HTMLElement,
    }))
    const expected = sliceWithLineSplit(live, page, totalHeight, 1)
    source.window.destroy()
    windows.length = 0
    expect(await sliceModelFlow(source, blocks, page, totalHeight, {})).toEqual(expected)
    expect(blocks.map((b) => b.lineBoxes)).toEqual(live.map((b) => b.lineBoxes))
    expect(windows).toEqual([])
  })

  it.each(['block', 'wrapped image'])(
    'retains line ink measured beside a %s float and its margin',
    async (kind) => {
      const { source } = setup(
        95,
        (i) => (i === 61 && kind === 'block' ? { style: 'float:left;margin-bottom:75px' } : null),
        kind === 'wrapped image' ? 61 : undefined,
      )
      const ranges: number[][] = []
      source.prepare = async ({ view }) => {
        const elements = Array.from(view.dom.children) as HTMLElement[]
        const indices = elements.map((el) => Number(el.textContent))
        ranges.push(indices)
        const seesFloat = indices.includes(61)
        let top = 0
        for (const [i, el] of elements.entries()) {
          const index = indices[i]
          const height = index === 65 && seesFloat ? 35 : 20
          const rect = new DOMRect(0, top, 400, height)
          el.getBoundingClientRect = () => rect
          el.getClientRects = () => [rect] as unknown as DOMRectList
          const image = el.querySelector('img')
          if (image) image.getBoundingClientRect = () => rect
          top += height
        }
      }
      const all = source.window.render(0, source.doc.childCount)
      await source.prepare(all)
      const reference = measureBlocks(all.view.dom, 0, 1).blocks.map((b) => [b.top, b.height])
      source.window.destroy()
      ranges.length = 0
      const { blocks, totalHeight } = await measureModelFlow(source)
      expect(blocks.map((b) => [b.top, b.height])).toEqual(reference)
      expect(ranges.map((r) => r[0])).toEqual([0, 60])
      expect(blocks[65].measureSpan).toEqual({ first: 61, end: 66 })
      expect(blocks[66].measureSpan).toBeUndefined()
      ranges.length = 0
      blocks[64].keepNext = true
      await sliceModelFlow(
        source,
        blocks,
        [{ contentHeight: totalHeight + 1, forceBreak: false }],
        totalHeight,
        {},
      )
      expect(ranges).toEqual([])
      expect(blocks[65].paragraphLines?.soleLine?.bottom).toBe(35)
    },
  )

  it('keeps a joined head and tail together across hidden paragraphs at the seam', async () => {
    const { source } = setup(90, (i) => {
      if (i === 61) return { class: 'doc-para-join-head' }
      if (i === 65) return { class: 'doc-para-join-tail' }
      return i > 61 && i < 65 ? { style: 'display:none' } : null
    })
    const prepare = source.prepare
    source.prepare = async (window) => {
      await prepare(window)
      for (const el of Array.from(window.view.dom.children) as HTMLElement[]) {
        const index = Number(el.textContent)
        if (index > 61 && index < 65) {
          el.getClientRects = () => [] as unknown as DOMRectList
          el.getBoundingClientRect = () => new DOMRect()
        }
      }
    }
    const { blocks } = await measureModelFlow(source)
    const positions: number[] = []
    source.doc.forEach((_node, pos) => positions.push(pos))
    expect(blocks.find((b) => b.sourcePos === positions[61])?.measureSpan).toEqual({
      first: 61,
      end: 66,
    })
    expect(blocks.some((b) => b.sourcePos === positions[65])).toBe(false)
  })

  it('keeps a contained image float inside its own formatting context', async () => {
    const { source, windows } = setup(
      78,
      (i) => (i === 61 ? { style: 'display:flow-root' } : null),
      61,
    )
    const prepare = source.prepare
    source.prepare = async (window) => {
      await prepare(window)
      const image = window.view.dom.querySelector('img')
      if (image) image.getBoundingClientRect = () => new DOMRect(0, 0, 100, 5000)
    }
    const { blocks } = await measureModelFlow(source)
    expect(windows).toEqual([65, 15])
    expect(blocks.every((b) => b.measureSpan === undefined)).toBe(true)
  })

  it('reports a float that covers more than the entire supported window', async () => {
    const { source, host } = setup(120, (i) =>
      i === 0 ? { style: 'float:left;margin-bottom:5000px' } : null,
    )
    await expect(measureModelFlow(source)).rejects.toThrow(
      /source block 0 within the 66-block measurement window/,
    )
    expect(host.childElementCount).toBe(0)
  })

  it('keeps a visible float and its entire wrapped range together for HTML typography', async () => {
    const { source, windows } = setup(120, (i) =>
      i === 0 ? { style: 'float:left;margin-bottom:5000px' } : null,
    )
    try {
      const { end } = await readNaturalModelWindow(source, 0, true)
      expect(end).toBe(120)
      expect(windows).toEqual([65, 66, 120])
    } finally {
      source.window.destroy()
    }
  })

  it('includes each source block once and folds spacing across window seams', async () => {
    const { source, host, windows } = setup(195)
    const { blocks, totalHeight } = await measureModelFlow(source)
    expect(windows).toEqual([65, 66, 66, 4])
    expect(host.childElementCount).toBe(0)
    expect(totalHeight).toBe(194 * 25 + 20)
    expect(blocks).toHaveLength(195)
    source.doc.forEach((_node, pos, i) => {
      expect(blocks[i]).toMatchObject({ top: i * 25, height: i === 194 ? 20 : 25, sourcePos: pos })
      expect(blocks[i].el).toBeUndefined()
    })
    const geoms = [{ contentHeight: 250, forceBreak: false }]
    const expected = sliceWithLineSplit(blocks, geoms, totalHeight, 1)
    const mounts = windows.length
    expect(await sliceModelFlow(source, blocks, geoms, totalHeight, {})).toEqual(expected)
    expect(windows).toHaveLength(mounts)
    expect(host.childElementCount).toBe(0)
    expect(blocks.every((block) => !block.el)).toBe(true)
  })

  it('discards a superseded measurement and releases its mounted elements', async () => {
    const { source, host, controller } = setup(200)
    const prepare = source.prepare
    source.prepare = async (view) => {
      await prepare(view)
      controller.abort()
    }
    await expect(measureModelFlow(source)).rejects.toMatchObject({ name: 'AbortError' })
    expect(host.childElementCount).toBe(0)
  })
})

it('reuses compatible local-flow plans after position shifts, but not after pagination inputs change', () => {
  const { source } = setup(5)
  const doc = EditorState.create({ doc: source.doc }).tr.insertText('x', 2).doc
  const props = {
    paraEffective: () => undefined,
    additiveSpacing: false,
    autoSpacingPt: 0,
    showDeleted: false,
  }
  const plansFor = (model: typeof doc) => {
    const plans = buildBlockPlan(model, props)
    for (const [node, plan] of plans) plans.set(node, { ...plan, docxIndex: 12 })
    return plans
  }
  const before = { ...source, plans: plansFor(source.doc), metaOf: () => ({ keepNext: true }) }
  const after = { ...before, doc, plans: plansFor(doc) }
  expect(sameLocalFlowInputs(before, after)).toBe(true)
  expect(sameLocalFlowInputs(before, { ...after, marginTopPx: 1 })).toBe(false)
  expect(sameLocalFlowInputs(before, { ...after, metaOf: () => ({ keepNext: false }) })).toBe(false)
  const plan = after.plans.get(doc.lastChild!)!
  after.plans.set(doc.lastChild!, { ...plan, pageBreakBefore: true })
  expect(sameLocalFlowInputs(before, after)).toBe(false)
})
