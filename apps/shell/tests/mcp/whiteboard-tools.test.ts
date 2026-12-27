import { describe, expect, it, vi } from 'vitest'
import type { OpenDocumentTab } from '../../src/shared/tabs-api'
import { resolveOpenWhiteboard } from '../../src/main/mcp/tools/open-documents-tools'
import {
  boardReadout,
  createWhiteboardTools,
  type WhiteboardControl,
} from '../../src/main/mcp/tools/whiteboard-tools'
import { OP_CATALOG } from '../../../whiteboard/src/ops'
import type { PageView } from '../../../whiteboard/src/shared/board'

const BOARD: PageView = {
  title: 'Plan',
  page: 1,
  pages: 1,
  shapes: [
    { id: 'a', type: 'note', x: 0, y: 0, width: 100, height: 80, color: '#fef08a', text: 'A' },
    { id: 'b', type: 'note', x: 300, y: 0, width: 100, height: 80, color: '#fef08a', text: 'B' },
    {
      id: 'l',
      type: 'arrow',
      x: 100,
      y: 40,
      width: 200,
      height: 1,
      color: '#253247',
      points: [
        { x: 100, y: 40 },
        { x: 300, y: 40 },
      ],
      from: 'a',
      to: 'b',
    },
  ],
}

function tab(id: string, kind: OpenDocumentTab['kind'], filePath?: string): OpenDocumentTab {
  return { id, kind, title: id, active: false, dirty: false, ...(filePath ? { filePath } : {}) }
}

function tools(control: Partial<WhiteboardControl> = {}) {
  const whiteboard: WhiteboardControl = {
    read: vi.fn(async () => BOARD),
    applyOps: vi.fn(async () => ({ applied: [], rejected: [] })),
    ...control,
  }
  const resolveTarget = vi.fn(async () => 7)
  const [read, apply] = createWhiteboardTools({ whiteboard, resolveTarget })
  return { read: read!, apply: apply!, whiteboard, resolveTarget }
}

describe('whiteboard MCP tools', () => {
  it('are not registered without a control (headless runs)', () => {
    expect(createWhiteboardTools({})).toEqual([])
  })

  it('read_whiteboard returns the title and every object with its connector ends', async () => {
    const { read, resolveTarget } = tools()
    const out = (await read.handler({ document: ' tab-1 ' })) as {
      title: string
      count: number
      objects: { id: string; from?: string; to?: string }[]
    }
    expect(resolveTarget).toHaveBeenCalledWith('tab-1', undefined)
    expect(out).toMatchObject({ title: 'Plan', count: 3 })
    expect(out.objects[2]).toMatchObject({ id: 'l', type: 'arrow', from: 'a', to: 'b' })
  })

  it('says which page of how many it read only when the board has more than one', async () => {
    expect(boardReadout(BOARD)).toMatchObject({ title: 'Plan', count: 3 })
    for (const key of ['page', 'pages', 'pageName'])
      expect(boardReadout({ ...BOARD, name: 'Only' })).not.toHaveProperty(key)
    const second = { ...BOARD, page: 2, pages: 3 }
    expect(boardReadout(second)).toMatchObject({ title: 'Plan', page: 2, pages: 3, count: 3 })
    expect(boardReadout(second)).not.toHaveProperty('pageName')
    expect(boardReadout({ ...second, name: 'Risks' })).toMatchObject({ pageName: 'Risks' })
    const { read } = tools({ read: async () => ({ ...second, name: 'Risks' }) })
    expect(await read.handler({})).toMatchObject({ page: 2, pages: 3, pageName: 'Risks' })
  })

  it('marks a text it cut and returns the whole text on request', async () => {
    const long = 'x'.repeat(2500)
    const board = { ...BOARD, shapes: [{ ...BOARD.shapes[0]!, text: long }, BOARD.shapes[1]!] }
    const { read } = tools({ read: async () => board })
    type Out = { objects: { text: string; textTruncated?: true; textLength?: number }[] }
    const cut = (await read.handler({})) as Out
    expect(cut.objects[0]).toMatchObject({
      text: `${'x'.repeat(2000)}…(+500 chars)`,
      textTruncated: true,
      textLength: 2500,
    })
    expect(cut.objects[1]).not.toHaveProperty('textTruncated')
    const whole = (await read.handler({ full: true })) as Out
    expect(whole.objects[0]!.text).toBe(long)
    expect(whole.objects[0]).not.toHaveProperty('textTruncated')
    const short = (await read.handler({ maxChars: 10 })) as Out
    expect(short.objects[0]).toMatchObject({ text: 'xxxxxxxxxx…(+2490 chars)', textLength: 2500 })
  })

  it('apply_whiteboard_ops is atomic by default, focuses the tab and returns the touched ids', async () => {
    const applyOps = vi.fn(async () => ({
      applied: [{ index: 0, op: 'move', ids: ['a'] }],
      rejected: [],
    }))
    const { apply, resolveTarget } = tools({ applyOps })
    const ops = [{ op: 'move', id: 'a', x: 1, y: 2 }]
    expect(await apply.handler({ ops })).toEqual({
      applied: [{ index: 0, op: 'move', ids: ['a'] }],
    })
    expect(resolveTarget).toHaveBeenCalledWith(undefined, { focus: true })
    expect(applyOps).toHaveBeenCalledWith(7, ops, true, undefined)
    await apply.handler({ ops, isolation: 'per_op' })
    expect(applyOps).toHaveBeenLastCalledWith(7, ops, false, undefined)
  })

  it('reads and changes the page asked for, and says where a change left the board', async () => {
    const list = [{ objects: 3 }, { name: 'Risks', objects: 0 }]
    const second: PageView = { ...BOARD, page: 2, pages: 2, name: 'Risks', list, shapes: [] }
    const read = vi.fn(async (_wc: number, page?: number) => (page === 2 ? second : BOARD))
    const applyOps = vi.fn(async () => ({
      applied: [{ index: 0, op: 'add_page', ids: [] }],
      rejected: [],
    }))
    const t = tools({ read, applyOps })
    expect(await t.read.handler({ page: 2 })).toMatchObject({
      page: 2,
      pages: 2,
      pageName: 'Risks',
      pageList: [
        { page: 1, objects: 3 },
        { page: 2, name: 'Risks', objects: 0 },
      ],
      count: 0,
    })
    expect(read).toHaveBeenLastCalledWith(7, 2)

    read.mockImplementation(async () => second)
    const ops = [{ op: 'add_page', name: 'Risks' }]
    expect(await t.apply.handler({ ops, page: 1 })).toEqual({
      page: 2,
      pages: 2,
      applied: [{ index: 0, op: 'add_page', ids: [] }],
    })
    expect(applyOps).toHaveBeenLastCalledWith(7, ops, true, 1)
    expect(t.apply.description).toContain('{"op":"add_page"')
    expect(t.apply.description).toContain('{"op":"delete_page"}')

    // a page operation is refused in words about pages
    applyOps.mockImplementation(async () => ({
      applied: [],
      rejected: [
        { index: 0, op: 'use_page', reason: 'missing' },
        { index: 1, op: 'delete_page', reason: 'unsupported' },
        { index: 200, op: 'add_page', reason: 'limit' },
      ],
    }))
    await expect(t.apply.handler({ ops })).rejects.toThrow(
      /use_page: the board has no page with that number\n\[1\] delete_page: a board keeps one page.*\n\[200\] add_page: over the operation or object limit/,
    )
  })

  it('reports partial results and turns a batch that applied nothing into an error', async () => {
    const partial = tools({
      applyOps: async () => ({
        applied: [{ index: 0, op: 'lock', ids: ['a'] }],
        rejected: [{ index: 1, op: 'move', reason: 'locked' as const }],
      }),
    })
    const out = (await partial.apply.handler({ ops: [{}, {}], isolation: 'per_op' })) as {
      failures: { index: number; reason: string; error: string }[]
    }
    expect(out.failures).toEqual([
      { index: 1, op: 'move', reason: 'locked', error: 'the object is locked; unlock it first' },
    ])

    const none = tools({
      applyOps: async () => ({
        applied: [],
        rejected: [{ index: 0, op: 'move', reason: 'missing' as const }],
      }),
    })
    await expect(none.apply.handler({ ops: [{}] })).rejects.toThrow(
      '[0] move: no object has that id\nNothing was applied.',
    )
    await expect(none.apply.handler({ ops: [] })).rejects.toThrow('ops is empty')
  })

  it('lists an operation refused on some of its objects under partly_applied, not applied', async () => {
    const { apply } = tools({
      applyOps: async () => ({
        applied: [
          { index: 0, op: 'lock', ids: ['a'] },
          { index: 1, op: 'move', ids: ['b'] },
        ],
        rejected: [{ index: 1, op: 'move', reason: 'locked' as const }],
      }),
    })
    const out = await apply.handler({ ops: [{}, {}], isolation: 'per_op' })
    expect(out).toMatchObject({
      applied: [{ index: 0, op: 'lock', ids: ['a'] }],
      partly_applied: [{ index: 1, op: 'move', ids: ['b'] }],
      failures: [{ index: 1, op: 'move', reason: 'locked' }],
    })
  })

  it('describes every operation of the editor catalog', () => {
    const { apply } = tools()
    for (const entry of OP_CATALOG) expect(apply.description).toContain(`{"op":"${entry.name}"`)
  })
})

describe('resolving the whiteboard a tool means', () => {
  const docs = [tab('d1', 'docs', '/tmp/a.docx'), tab('w1', 'whiteboard', '/tmp/plan.whiteboard')]

  it('takes the only open whiteboard when no target is given', () => {
    expect(resolveOpenWhiteboard(docs, undefined).id).toBe('w1')
    expect(resolveOpenWhiteboard(docs, 'w1').id).toBe('w1')
    expect(resolveOpenWhiteboard(docs, '/tmp/plan.whiteboard').id).toBe('w1')
  })

  it('asks for a target when several are open, and refuses other document types', () => {
    expect(() => resolveOpenWhiteboard([...docs, tab('w2', 'whiteboard')], undefined)).toThrow(
      'several whiteboards are open',
    )
    expect(() => resolveOpenWhiteboard([docs[0]!], undefined)).toThrow('no whiteboard is open')
    expect(() => resolveOpenWhiteboard(docs, 'd1')).toThrow('works on AI Whiteboard documents')
  })
})
