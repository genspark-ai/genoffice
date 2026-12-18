import type { SectionSettings } from '@genoffice/docx-engine'
import { Schema } from '@tiptap/pm/model'
import { EditorState } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import { expect, it, vi } from 'vitest'
import { createModelMeasureWindow } from '../src/renderer/editor/model-measure-window'
import { captureModelBlockPaint } from '../src/renderer/editor/model-paint-facts'
import { locateModelViewportTarget } from '../src/renderer/editor/model-viewport-navigation'
import {
  modelViewportPages,
  readModelViewportPage,
  type ModelViewportReadCache,
} from '../src/renderer/editor/model-viewport-layout'
import { buildPageCuts } from '../src/renderer/pagination-cuts'
import type { ModelFlowSource } from '../src/renderer/pagination-model'
import type { PageSlice } from '../src/renderer/pagination-types'

it('publishes measured body boxes, source positions and presentation on a mirrored sheet', async () => {
  const schema = new Schema({
    nodes: {
      doc: { content: 'paragraph+' },
      paragraph: { content: 'text*', toDOM: () => ['p', 0] },
      text: {},
    },
  })
  const nodes = ['a', 'bb', 'ccc', 'dddd'].map((t) =>
    schema.node('paragraph', null, schema.text(t)),
  )
  const doc = schema.node('doc', null, nodes)
  const positions = [0, 3, 7, 12]
  const host = document.createElement('div')
  const source: ModelFlowSource = {
    doc,
    marginTopPx: 0,
    signal: new AbortController().signal,
    window: createModelMeasureWindow(host, EditorState.create({ doc }), {
      attributes: { style: 'padding-left:12px' },
      decorations: () =>
        DecorationSet.create(doc, [Decoration.inline(8, 10, { style: 'letter-spacing:1px' })]),
    }),
    async prepare({ view }) {
      view.dom.getBoundingClientRect = () => new DOMRect(200, 70, 600, 60)
      for (const child of view.dom.children)
        child.getBoundingClientRect = () => new DOMRect(215, 0, 525, 20)
    },
  }
  const section: SectionSettings = {
    pageWidth: 9000,
    pageHeight: 1800,
    marginTop: 150,
    marginRight: 600,
    marginBottom: 150,
    marginLeft: 300,
    columns: 1,
    pageBorder: false,
    orientation: 'portrait',
  }
  const settings = {
    sections: [],
    geoms: [{ contentHeight: 100, forceBreak: false }],
    hfHeights: [{ headerPx: 0, footerPx: 0 }],
    endnotes: [],
    noteSeparatorHeight: 0,
    bottomOverhang: 0,
    cuts: {},
  }
  const blocks = positions.map((sourcePos, i) => ({
    sourcePos,
    sourceKind: 'body' as const,
    top: i * 20,
    height: 20,
    domHeight: 20,
    widthPx: 525,
  }))
  const slices = [
    { section: 0, start: 0, end: 40 },
    { section: 0, start: 40, end: 80 },
  ]
  const cuts = buildPageCuts(blocks, slices, settings.geoms, settings.hfHeights)
  const layout = { document: doc, blocks, slices, cuts, rowFills: new Map(), out: {}, floats: [] }
  const pages = modelViewportPages(layout, settings, section)
  expect(pages.map((p) => [p.top, p.width, p.height])).toEqual([
    [0, 600, 120],
    [148, 600, 120],
  ])
  const page = await readModelViewportPage(source, layout, pages[1], true)
  expect(page).toMatchObject({
    clip: { top: 158, left: 0, width: 600, height: 100 },
    content: {
      blocks: [
        { from: 7, to: 12, box: { left: 43, top: 158, width: 525, height: 20 } },
        { from: 12, to: 18, box: { top: 178 } },
      ],
      decorations: [{ from: 8, to: 10, inline: true, attrs: { style: 'letter-spacing:1px' } }],
    },
  })
  expect(host.childElementCount).toBe(0)
  const mismatch = { ...layout, blocks: blocks.map((b) => ({ ...b, domHeight: 24 })) }
  expect(await readModelViewportPage(source, mismatch, pages[1], true)).toHaveProperty(
    'unavailable',
  )
  expect(host.childElementCount).toBe(0)
})

it('reveals the painted cell fragment when another cell turns at a different source position', async () => {
  const schema = new Schema({
    nodes: {
      doc: { content: 'docTable' },
      docTable: { content: 'docTableRow', toDOM: () => ['table', ['tbody', 0]] },
      docTableRow: { content: 'docTableCell+', toDOM: () => ['tr', 0] },
      docTableCell: { content: 'paragraph', toDOM: () => ['td', 0] },
      paragraph: { content: 'text*', toDOM: () => ['p', 0] },
      text: {},
    },
  })
  const cells = ['first cell', 'second cell'].map((text) =>
    schema.node('docTableCell', null, schema.node('paragraph', null, schema.text(text))),
  )
  const doc = schema.node(
    'doc',
    null,
    schema.node('docTable', null, schema.node('docTableRow', null, cells)),
  )
  const host = document.createElement('div')
  const source: ModelFlowSource = {
    doc,
    marginTopPx: 0,
    signal: new AbortController().signal,
    window: createModelMeasureWindow(host, EditorState.create({ doc })),
    async prepare({ view }) {
      view.dom.querySelector('table')!.getBoundingClientRect = () => new DOMRect(0, 20, 120, 100)
      for (const p of view.dom.querySelectorAll('p'))
        p.getBoundingClientRect = () => new DOMRect(0, 20, 50, 50)
      view.coordsAtPos = () => ({ top: 40, bottom: 50, left: 0, right: 0 })
    },
  }
  const section: SectionSettings = {
    pageWidth: 1800,
    pageHeight: 750,
    marginTop: 0,
    marginBottom: 0,
    marginLeft: 0,
    marginRight: 0,
    columns: 1,
    pageBorder: false,
    orientation: 'portrait',
  }
  const settings = {
    sections: [],
    geoms: [{ contentHeight: 50, forceBreak: false }],
    hfHeights: [{ headerPx: 0, footerPx: 0 }],
    endnotes: [],
    noteSeparatorHeight: 0,
    bottomOverhang: 0,
    cuts: {},
  }
  const blocks = [
    {
      sourcePos: 0,
      sourceKind: 'table' as const,
      top: 0,
      height: 100,
      tableRows: [{ height: 100 }],
    },
  ]
  const slices = [
    { section: 0, start: 0, end: 50 },
    { section: 0, start: 50, end: 100, cutTable: true },
  ] satisfies PageSlice[]
  const cuts = buildPageCuts(blocks, slices, settings.geoms, settings.hfHeights)
  cuts[1].lead = { kind: 'cell', block: 0, row: 0, lineOffset: 50 }
  const rules = [
    { from: 0, cell: 0, child: 0, clipBottom: 40 },
    { from: 50, cell: 0, child: 0, clipTop: 10 },
    { from: 50, cell: 0, child: 0, dy: 50 },
    { from: 50, cell: 1, child: 0, hide: true as const },
  ]
  const layout = {
    document: doc,
    blocks,
    slices,
    cuts,
    out: { rowSplits: [{ blockTop: 0, row: 0, rules }] },
    rowFills: new Map(),
    floats: [],
  }
  const pages = modelViewportPages(layout, settings, section)
  expect(await locateModelViewportTarget(source, layout, pages, 6, 0)).toEqual({ index: 1, y: 103 })
  expect(await locateModelViewportTarget(source, layout, pages, 6 + cells[0].nodeSize, 1)).toEqual({
    index: 0,
    y: 25,
  })
  expect(host.childElementCount).toBe(0)
})

it('keeps a standalone floating picture on its anchor sheet across a body cut', async () => {
  const schema = new Schema({
    nodes: {
      doc: { content: 'docProtected paragraph' },
      docProtected: {
        attrs: { blockType: { default: 'image' }, imageWrap: { default: 'front' } },
        toDOM: () => [
          'div',
          { class: 'doc-img-float-line' },
          ['span', { class: 'doc-img-wrap', style: 'position:absolute' }, ['img']],
        ],
      },
      paragraph: { content: 'text*', toDOM: () => ['p', 0] },
      text: {},
    },
  })
  const doc = schema.node('doc', null, [schema.node('docProtected'), schema.node('paragraph')])
  const host = document.createElement('div')
  const source: ModelFlowSource = {
    doc,
    window: createModelMeasureWindow(host, EditorState.create({ doc })),
    marginTopPx: 0,
    signal: new AbortController().signal,
    async prepare({ view }) {
      for (const child of view.dom.children)
        child.getBoundingClientRect = () => new DOMRect(0, 0, 60, 10)
      view.dom.querySelector('.doc-img-wrap')!.getBoundingClientRect = () =>
        new DOMRect(0, 12, 42, 30)
    },
  }
  const blocks = [0, 1].map((sourcePos, i) => ({
    sourcePos,
    sourceKind: 'body' as const,
    top: 10 * i,
    widthPx: 60,
    height: 10,
    domHeight: 10,
  }))
  const slices = [
    { start: 0, end: 10, section: 0 },
    { start: 10, end: 20, section: 0 },
  ]
  const settings = {
    sections: [],
    geoms: [{ contentHeight: 50, forceBreak: false }],
    hfHeights: [{ headerPx: 0, footerPx: 0 }],
    endnotes: [],
    noteSeparatorHeight: 0,
    bottomOverhang: 0,
    cuts: {},
  }
  const section: SectionSettings = {
    pageWidth: 900,
    pageHeight: 1050,
    marginTop: 150,
    marginBottom: 150,
    marginLeft: 0,
    marginRight: 0,
    orientation: 'portrait',
    columns: 1,
    pageBorder: false,
  }
  const cuts = buildPageCuts(blocks, slices, settings.geoms, settings.hfHeights)
  const float = { sourcePos: 0, anchorTop: 0, pinned: false, pageRelV: false, top: 12, height: 30 }
  const layout = {
    document: doc,
    blocks,
    slices,
    cuts,
    rowFills: new Map(),
    out: {},
    floats: [float],
  }
  const pages = modelViewportPages(layout, settings, section)
  expect(await readModelViewportPage(source, layout, pages[0], false)).toMatchObject({
    clip: { top: 0, height: 70 },
    content: { blocks: [{ from: 0, to: 1 }] },
  })
  expect(await readModelViewportPage(source, layout, pages[1], false)).toMatchObject({
    clip: { top: 108, height: 50 },
    content: { blocks: [{ from: 1, to: 3 }] },
  })
  const shifted = { ...layout, floats: [{ ...float, top: 15 }] }
  expect(await readModelViewportPage(source, shifted, pages[0], false)).toHaveProperty(
    'unavailable',
  )
  expect(host.childElementCount).toBe(0)
})

it('projects an owned row seam, repeat header and fragment styles from one native table', async () => {
  const schema = new Schema({
    nodes: {
      doc: { content: 'docTable' },
      text: {},
      docTable: { content: 'docTableRow+', toDOM: () => ['table', ['tbody', 0]] },
      docTableRow: { content: 'docTableCell', toDOM: () => ['tr', 0] },
      docTableCell: { content: 'paragraph', toDOM: () => ['td', 0] },
      paragraph: { content: 'text*', toDOM: () => ['p', 0] },
    },
  })
  const rows = ['header', 'middle', 'last'].map((text) =>
    schema.node(
      'docTableRow',
      null,
      schema.node('docTableCell', null, schema.node('paragraph', null, schema.text(text))),
    ),
  )
  const doc = schema.node('doc', null, schema.node('docTable', null, rows))
  const host = document.createElement('div')
  let prepared = 0
  const source: ModelFlowSource = {
    doc,
    window: createModelMeasureWindow(host, EditorState.create({ doc })),
    marginTopPx: 0,
    signal: new AbortController().signal,
    async prepare({ view }) {
      prepared++
      view.dom.querySelector('table')!.getBoundingClientRect = () => new DOMRect(0, 0, 120, 120)
    },
  }
  const section: SectionSettings = {
    pageWidth: 1800,
    pageHeight: 1200,
    marginTop: 0,
    marginBottom: 0,
    marginLeft: 0,
    marginRight: 0,
    columns: 1,
    pageBorder: false,
    orientation: 'portrait',
  }
  const settings = {
    sections: [],
    geoms: [{ contentHeight: 80, forceBreak: false }],
    hfHeights: [{ headerPx: 0, footerPx: 0 }],
    endnotes: [],
    noteSeparatorHeight: 0,
    bottomOverhang: 0,
    cuts: {},
  }
  const blocks = [
    {
      sourcePos: 0,
      sourceKind: 'table' as const,
      top: 0,
      height: 120,
      domHeight: 120,
      fixedWidthPx: 120,
      tableRows: [{ height: 40, isHeader: true }, { height: 40 }, { height: 40 }],
    },
  ]
  const slices = [
    { section: 0, start: 0, end: 40 },
    { section: 0, start: 40, end: 80, repeatHeader: { top: 0, height: 40 }, cutTable: true },
    { section: 0, start: 80, end: 120, cutTable: true },
  ] satisfies PageSlice[]
  const cuts = buildPageCuts(blocks, slices, settings.geoms, settings.hfHeights)
  const layout = {
    document: doc,
    blocks,
    slices,
    cuts,
    rowFills: new Map(),
    out: {
      rowSplits: [
        {
          blockTop: 0,
          row: 1,
          rules: [
            { from: 40, cell: 0, child: 0, dy: 4 },
            { from: 40, cell: 0, child: 1, tail: true as const, hide: true as const },
          ],
        },
      ],
    },
    floats: [],
  }
  const page = modelViewportPages(layout, settings, section)[1]
  const body = await readModelViewportPage(source, layout, page, false)
  if ('unavailable' in body) throw Error(body.unavailable)
  const rowStart = 1 + rows[0].nodeSize
  expect(body.content.blocks[0]).toMatchObject({
    from: 0,
    to: doc.content.size,
    box: { top: 108, height: 120 },
  })
  expect(body.clip).toMatchObject({ top: 148, height: 41 })
  expect(body.repeatedHeader?.clip).toMatchObject({ top: 107, height: 41 })
  expect(body.repeatedHeader?.content.blocks[0].box.top).toBe(108)
  expect(body.repeatedHeader?.content.decorations).toEqual([])
  expect(body.repeatedHeader?.copyFromBody).toBe(true)
  const changesHeader = {
    ...layout,
    out: {
      rowSplits: [{ blockTop: 0, row: 0, rules: [{ from: 40, cell: 0, child: 0, dy: 4 }] }],
    },
  }
  const headerWithOwnPlacement = await readModelViewportPage(source, changesHeader, page, false)
  expect(headerWithOwnPlacement).toMatchObject({ repeatedHeader: expect.any(Object) })
  expect(headerWithOwnPlacement).not.toHaveProperty('repeatedHeader.copyFromBody')
  expect(body.content.decorations).toEqual(
    expect.arrayContaining([
      expect.objectContaining({
        from: rowStart + 2,
        attrs: { style: 'transform:translateY(4.0px)' },
      }),
      expect.objectContaining({
        from: rowStart + rows[1].nodeSize + 2,
        attrs: { style: 'visibility:hidden' },
      }),
    ]),
  )
  expect(host.childElementCount).toBe(0)

  // The same published page can be materialized after its natural DOM has
  // gone, including its original table seam, header and authored block ranges.
  const natural = source.window.render(0, 1)
  await source.prepare(natural)
  // This test supplies row geometry, not text ink. jsdom doesn't read ranges.
  const previousRects = Range.prototype.getClientRects
  Range.prototype.getClientRects = vi.fn(() => [] as unknown as DOMRectList)
  let captured: ReturnType<typeof captureModelBlockPaint>
  try {
    captured = captureModelBlockPaint(natural, 0)
  } finally {
    Range.prototype.getClientRects = previousRects
    source.window.destroy()
  }
  expect(captured).toBeDefined()
  const measuredLayout = { ...layout, paint: new Map([[0, captured!]]) }
  prepared = 0
  expect(await readModelViewportPage(source, measuredLayout, page, false)).toEqual(body)
  expect(prepared).toBe(0)

  const measurement: ModelViewportReadCache = {}
  const pages = modelViewportPages(layout, settings, section)
  prepared = 0
  await readModelViewportPage(source, layout, pages[0], false, measurement)
  expect(await readModelViewportPage(source, layout, page, false, measurement)).toEqual(body)
  expect(prepared).toBe(1)

  const retained = measurement.window!.mounted.view.dom.querySelector('table')!
  retained.getBoundingClientRect = () => new DOMRect(0, 0, 90, 120)
  expect(await readModelViewportPage(source, layout, page, false, measurement)).toEqual(body)
  expect(prepared).toBe(2)

  await readModelViewportPage(source, layout, pages.at(-1)!, false, measurement)
  expect(host.childElementCount).toBe(0)
})

it('keeps a measured-out section marker in the model without treating it as unsupported paint', async () => {
  const schema = new Schema({
    nodes: {
      doc: { content: '(paragraph | docProtected)+' },
      paragraph: { content: 'text*', toDOM: () => ['p', 0] },
      docProtected: {
        atom: true,
        attrs: { label: { default: 'Section break paragraph' } },
        toDOM: () => ['div', ['span', 'section']],
      },
      text: {},
    },
  })
  const paragraph = schema.node('paragraph', null, schema.text('a'))
  const create = async (label: string) => {
    const marker = schema.node('docProtected', { label })
    const doc = schema.node('doc', null, [paragraph, marker, paragraph])
    const source: ModelFlowSource = {
      doc,
      marginTopPx: 0,
      signal: new AbortController().signal,
      window: createModelMeasureWindow(document.createElement('div'), EditorState.create({ doc })),
      async prepare({ view }) {
        view.dom.getBoundingClientRect = () => new DOMRect(0, 0, 400, 80)
        for (const child of view.dom.children)
          child.getBoundingClientRect = () =>
            new DOMRect(10, 0, 380, child.tagName === 'P' ? 20 : 0)
      },
    }
    const section: SectionSettings = {
      pageWidth: 6000,
      pageHeight: 1800,
      marginTop: 150,
      marginRight: 150,
      marginBottom: 150,
      marginLeft: 150,
      columns: 1,
      pageBorder: false,
      orientation: 'portrait',
    }
    const geoms = [{ contentHeight: 100, forceBreak: false }]
    const hfHeights = [{ headerPx: 0, footerPx: 0 }]
    const settings = {
      sections: [],
      geoms,
      hfHeights,
      endnotes: [],
      noteSeparatorHeight: 0,
      bottomOverhang: 0,
      cuts: {},
    }
    const blocks = [0, paragraph.nodeSize + marker.nodeSize].map((sourcePos, i) => ({
      sourcePos,
      sourceKind: 'body' as const,
      top: i * 20,
      height: 20,
      domHeight: 20,
      widthPx: 380,
    }))
    const slices = [{ start: 0, end: 40, section: 0 }]
    const cuts = buildPageCuts(blocks, slices, geoms, hfHeights)
    const layout = { document: doc, blocks, slices, cuts, rowFills: new Map(), out: {}, floats: [] }
    return readModelViewportPage(
      source,
      layout,
      modelViewportPages(layout, settings, section)[0],
      false,
    )
  }
  await expect(create('Section break paragraph')).resolves.toMatchObject({
    content: {
      blocks: [
        { from: 0 },
        { from: paragraph.nodeSize, hidden: true },
        { from: paragraph.nodeSize + 1 },
      ],
    },
  })
  await expect(create('Unsupported drawing')).resolves.toHaveProperty('unavailable')
})
