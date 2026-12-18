import { Schema } from '@tiptap/pm/model'
import { EditorState } from '@tiptap/pm/state'
import { EditorView } from '@tiptap/pm/view'
import { afterEach, beforeEach, expect, it } from 'vitest'
import { createModelMeasureWindow } from '../src/renderer/editor/model-measure-window'
import { rowFillPlugin, setRowFills } from '../src/renderer/editor/pagination-gaps'
import type { PageCut } from '../src/renderer/pagination-cuts'
import type { ModelFlowSource } from '../src/renderer/pagination-model'
import { MeasurementRecords } from '../src/renderer/pagination-measurement-records'
import {
  applyModelRowFills,
  changedRowFillTables,
  modelRowFills,
  remeasureModelRowFillTables,
  sameOutputRowGeometry,
} from '../src/renderer/pagination-model-tables'

const realRangeRects = Object.getOwnPropertyDescriptor(Range.prototype, 'getClientRects')
beforeEach(() => {
  Object.defineProperty(Range.prototype, 'getClientRects', {
    configurable: true,
    value: () => [],
  })
})
afterEach(() => {
  if (realRangeRects) Object.defineProperty(Range.prototype, 'getClientRects', realRangeRects)
  else Reflect.deleteProperty(Range.prototype, 'getClientRects')
})

it('keeps row fill identity across table movement and detects removals', () => {
  const table = { top: 100, height: 20, sourcePos: 34, tableRows: [{ height: 20 }] }
  const fill = { blockTop: 100, row: 0, targetPx: 37, extraPx: 17 }
  const original = modelRowFills([table], [fill])
  const moved = modelRowFills([{ ...table, top: 130 }], [{ ...fill, blockTop: 130 }])
  expect(changedRowFillTables(original, moved)).toEqual([])
  expect(changedRowFillTables(original, new Map())).toEqual([34])
  expect(
    changedRowFillTables(original, modelRowFills([table], [{ ...fill, targetPx: 42 }])),
  ).toEqual([34])
  const measured = (targetPx: number, extraPx: number, outsideRowPx: number) =>
    modelRowFills([table], [{ ...fill, targetPx, extraPx, outsideRowPx }])
  const edge = 0.4001007080078
  const filled = measured(288.5040629069, 31.9291575114, edge)
  expect(changedRowFillTables(filled, measured(288.5043070475, 31.929401652, edge))).toEqual([])
  expect(changedRowFillTables(filled, measured(288.5040629069, 31.9291575114, 0))).toEqual([34])
  expect(
    changedRowFillTables(filled, measured(288.5040629069, 31.9291575114 + 1 / 64, edge)),
  ).toEqual([34])
})

function tableDoc() {
  const schema = new Schema({
    nodes: {
      doc: { content: '(paragraph | table)+' },
      text: {},
      paragraph: { content: 'text*', toDOM: () => ['p', 0] },
      table: {
        content: 'docTableRow+',
        toDOM: () => [
          'table',
          { style: 'border-collapse:separate;border-spacing:1px 2px' },
          ['tbody', 0],
        ],
      },
      docTableRow: { content: 'cell', toDOM: () => ['tr', 0] },
      cell: { content: 'paragraph', toDOM: () => ['td', 0] },
    },
  })
  const p = schema.node('paragraph', null, schema.text('prefix'))
  const row = schema.node('docTableRow', null, schema.node('cell', null, p))
  const table = schema.node('table', null, [row, row])
  const doc = schema.node('doc', null, [p, table, table])
  return { doc, p, table }
}

it('replaces and clears inherited fills on local PM rows with separate border spacing', () => {
  const { doc, p } = tableDoc()
  const owner = new EditorView(document.createElement('div'), {
    state: EditorState.create({ doc, plugins: [rowFillPlugin()] }),
  })
  const ownerRow = owner.dom.querySelector('tr')!
  setRowFills(owner, [{ el: ownerRow, targetPx: 22, extraPx: 8 }])
  const measure = createModelMeasureWindow(document.createElement('div'), owner.state)
  try {
    const window = measure.render(1, 2)
    const rows = window.view.dom.querySelectorAll('tr')
    expect(rows[0].style.height).toBe('20px')
    const fills = new Map([[p.nodeSize, [{ row: 1, targetPx: 31.4, extraPx: 6.4 }]]])
    applyModelRowFills(window, fills)
    expect(rows[0].style.height).toBe('')
    expect(rows[1].style.height).toBe('29.40625px')
    expect(rows[1].dataset.splitExtra).toBe('6.40625')
    const edgeFills = new Map([
      [p.nodeSize, [{ row: 1, targetPx: 31.4, extraPx: 6.4, outsideRowPx: 2.4 }]],
    ])
    applyModelRowFills(window, edgeFills)
    expect(rows[1].style.height).toBe('29px')
    expect(Number(rows[1].dataset.splitExtra)).toBeCloseTo(6.4, 9)
    expect(ownerRow.style.height).toBe('20px')
    applyModelRowFills(window, new Map())
    expect(rows[1].style.height).toBe('')
    expect(rows[1].dataset.splitExtra).toBeUndefined()
    const other = measure.render(2, 3)
    applyModelRowFills(other, fills)
    expect(other.view.dom.querySelector('[data-split-extra]')).toBeNull()
  } finally {
    measure.destroy()
    owner.destroy()
  }
})

it('remeasures a filled table once, shifts later geometry, and releases the view', async () => {
  const { doc, p, table } = tableDoc()
  const pos = p.nodeSize
  const after = pos + table.nodeSize
  const before = {
    blocks: [
      { sourcePos: 0, sourceKind: 'body' as const, top: 0, height: 10, domHeight: 10 },
      {
        sourcePos: pos,
        sourceKind: 'table' as const,
        top: 10,
        height: 25,
        domHeight: 20,
        tableRows: [{ height: 10 }, { height: 10 }],
        spaceAfterPx: 5,
      },
      { sourcePos: after, sourceKind: 'table' as const, top: 35, height: 20, domHeight: 20 },
    ],
    totalHeight: 55,
    floats: [
      { sourcePos: after, top: 11, anchorTop: 35, height: 5, pinned: true, pageRelV: true },
      { sourcePos: after, top: 37, anchorTop: 35, height: 5, pinned: false, pageRelV: false },
    ],
    sectBreaks: new Set<number>(),
  }
  const fills = new Map([[pos, [{ row: 1, targetPx: 22, extraPx: 10 }]]])
  const host = document.createElement('div')
  let mounts = 0
  const source: ModelFlowSource = {
    doc,
    signal: new AbortController().signal,
    marginTopPx: 0,
    window: createModelMeasureWindow(host, EditorState.create({ doc })),
    rowFills: fills,
    async prepare(window, rowFills) {
      mounts++
      applyModelRowFills(window, rowFills!)
      const table = window.view.nodeDOM(pos - window.sourceFrom) as HTMLTableElement
      table.getBoundingClientRect = () =>
        new DOMRect(0, 10, 250, 10 + parseFloat(table.rows[1].style.height))
    },
  }
  const result = await remeasureModelRowFillTables(source, before, [pos], new Map())
  expect(mounts).toBe(1)
  expect(result?.blocks[1]).toMatchObject({ height: 35, domHeight: 30, spaceAfterPx: 5 })
  expect(result?.blocks[1].tableRows).toBeUndefined()
  expect(result?.blocks[1].tableLines?.textHeight).toBe(30)
  expect(before.blocks[1].tableRows).toHaveLength(2)
  expect(result?.blocks[2].top).toBe(45)
  expect(result?.totalHeight).toBe(65)
  expect(result?.floats.map((f) => [f.top, f.anchorTop])).toEqual([
    [11, 45],
    [47, 45],
  ])
  expect(host.childElementCount).toBe(0)
  const equivalent = new Map([[pos, [{ row: 1, targetPx: 22.001, extraPx: 10.001 }]]])
  expect(await remeasureModelRowFillTables(source, result!, [pos], equivalent)).toBe(result)
  expect(host.childElementCount).toBe(0)

  const nonlocal = {
    ...before,
    blocks: before.blocks.map((b) => ({ ...b, measureSpan: { first: 0, end: 3 } })),
  }
  expect(await remeasureModelRowFillTables(source, nonlocal, [pos])).toBeNull()
  expect(mounts).toBe(2)
})

it('reuses the exact filled table window after its PM position changes', async () => {
  const { doc, p, table } = tableDoc()
  const host = document.createElement('div')
  const records = new MeasurementRecords()
  let mounts = 0
  const fills = [{ row: 1, targetPx: 22, extraPx: 10 }]
  const make = (document: typeof doc, pos: number, top: number, addedPrefix: boolean) => {
    const source: ModelFlowSource = {
      doc: document,
      signal: new AbortController().signal,
      marginTopPx: 0,
      records,
      window: createModelMeasureWindow(host, EditorState.create({ doc: document })),
      rowFills: new Map([[pos, fills]]),
      prepare: Object.assign(
        async (...[window, rowFills]: Parameters<ModelFlowSource['prepare']>) => {
          mounts++
          applyModelRowFills(window, rowFills!)
          const el = window.view.nodeDOM(pos - window.sourceFrom) as HTMLTableElement
          el.getBoundingClientRect = () =>
            new DOMRect(0, 10, 250, 10 + parseFloat(el.rows[1].style.height))
        },
        { sectionAt: () => 0 },
      ),
    }
    const blocks = [
      ...(addedPrefix
        ? [{ sourcePos: 0, sourceKind: 'body' as const, top: 0, height: 10, domHeight: 10 }]
        : []),
      {
        sourcePos: pos - p.nodeSize,
        sourceKind: 'body' as const,
        top: top - 10,
        height: 10,
        domHeight: 10,
      },
      { sourcePos: pos, sourceKind: 'table' as const, top, height: 20, domHeight: 20 },
      {
        sourcePos: pos + table.nodeSize,
        sourceKind: 'table' as const,
        top: top + 20,
        height: 20,
        domHeight: 20,
      },
    ]
    return {
      source,
      geometry: { blocks, totalHeight: top + 40, floats: [], sectBreaks: new Set<number>() },
    }
  }
  const cold = make(doc, p.nodeSize, 10, false)
  expect(
    await remeasureModelRowFillTables(cold.source, cold.geometry, [p.nodeSize], new Map()),
  ).not.toBeNull()
  const prefixed = doc.copy(doc.content.cut(0, p.nodeSize).append(doc.content))
  const pos = p.nodeSize * 2
  const after = make(prefixed, pos, 20, true)
  const warm = await remeasureModelRowFillTables(after.source, after.geometry, [pos], new Map())
  expect(mounts).toBe(1)
  expect(warm).toEqual(
    await remeasureModelRowFillTables(
      { ...after.source, records: undefined },
      after.geometry,
      [pos],
      new Map(),
    ),
  )
  const changeFill = {
    ...after.source,
    rowFills: new Map([[pos, [{ ...fills[0], targetPx: 24 }]]]),
  }
  await remeasureModelRowFillTables(changeFill, after.geometry, [pos], new Map())
  expect(mounts).toBe(3)
})

it('accepts full-DOM pixel noise only with identical source rows and physical page cuts', () => {
  const cut = {
    section: 0,
    blank: false,
    pageNo: 2,
    lead: { kind: 'cell', block: 9, row: 2, lineOffset: 34.125 },
    usedPx: 715,
    physUsedPx: 715,
    floats: [],
  } as unknown as PageCut
  const make = (targetPx: number, at = cut, row = 2) => ({
    cuts: [at],
    fills: new Map([[9, [{ targetPx, row, extraPx: 12 }]]]),
  })
  const original = make(100)
  expect(sameOutputRowGeometry(original, make(100.125))).toBe(true)
  expect(sameOutputRowGeometry(original, make(100.5))).toBe(false)
  expect(sameOutputRowGeometry(original, make(100, cut, 3))).toBe(false)
  expect(
    sameOutputRowGeometry(original, make(100, { ...cut, lead: { ...cut.lead, block: 10 } })),
  ).toBe(false)
  expect(sameOutputRowGeometry(original, make(100, { ...cut, physUsedPx: 714.5 }))).toBe(false)
})
