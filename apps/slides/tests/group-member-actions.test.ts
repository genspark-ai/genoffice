// @vitest-environment jsdom
/**
 * The ribbon's paragraph controls and Action Settings on a selected group and
 * on a member picked inside the group being edited.
 */
import { beforeEach, describe, expect, it, vi } from 'vitest'

vi.mock('../src/renderer/active-edit', () => ({
  flushActiveEdit: vi.fn(async () => {}),
  afterActiveEdit: vi.fn(),
  editCommitted: vi.fn(async () => {}),
}))

import type { ActionCtx } from '../src/renderer/action-context'
import { applyActions, openActionSettings } from '../src/renderer/insert-actions'
import { onAlign, onParagraphFormat } from '../src/renderer/style-actions'

const api = {
  setElementParagraphFormat: vi.fn(async (_op: unknown) => ({ page: 1 })),
  getActions: vi.fn(async () => ({ click: { link: null, highlight: true } })),
  setActions: vi.fn(async () => ({ slide: { page: 2 }, sourceId: 'kid2', groupId: 'grp2' })),
}

const shape = (sourceId: string) => ({ type: 'shape', sourceId, text: { lines: [] } })
// a group holding a shape, a picture and a group of one more shape
const group = {
  type: 'group',
  sourceId: 'grp',
  children: [
    shape('kid'),
    { type: 'picture', sourceId: 'pic' },
    { type: 'group', sourceId: 'sub', children: [shape('deep')] },
  ],
}

function makeCtx(over: Record<string, unknown> = {}): ActionCtx {
  const top = [shape('a'), group]
  const entered = (over.enteredGroupId as string | undefined) === 'grp'
  return {
    current: 3,
    slide: { nodes: top },
    selectedIds: [],
    editing: null,
    editingCell: null,
    tableRange: null,
    findNodeCtx: (id: string) => {
      const node = top.find((n) => n.sourceId === id)
      if (node) return { node }
      const child = entered ? group.children.find((c) => c.sourceId === id) : undefined
      return child ? { node: child, groupId: 'grp' } : null
    },
    groupIdOf: (id: string) =>
      entered && group.children.some((c) => c.sourceId === id) ? 'grp' : undefined,
    applySlide: vi.fn(),
    setActionDialog: vi.fn(),
    setSelectedIds: vi.fn(),
    setEnteredGroupId: vi.fn(),
    setStatus: vi.fn(),
    ...over,
  } as unknown as ActionCtx
}

describe('paragraph controls and Action Settings on group members', () => {
  beforeEach(() => {
    vi.clearAllMocks()
    ;(window as unknown as { slidesApi: typeof api }).slidesApi = api
  })

  it('alignment on a selected group goes to every text member, through the groups inside it', () => {
    onAlign(makeCtx({ selectedIds: ['a', 'grp'] }), 'center')
    expect(api.setElementParagraphFormat).toHaveBeenCalledWith({
      slideIndex: 3,
      sourceIds: ['a'],
      members: [
        { sourceId: 'kid', groupId: 'grp' },
        { sourceId: 'deep', groupId: 'grp' },
      ],
      align: 'center',
    })
  })

  it('line spacing on a member picked inside the group names the group, and a group picked inside it gives its members', () => {
    onParagraphFormat(makeCtx({ selectedIds: ['kid'], enteredGroupId: 'grp' }), {
      lineSpacingPct: 150,
    })
    expect(api.setElementParagraphFormat).toHaveBeenLastCalledWith({
      slideIndex: 3,
      sourceIds: ['kid'],
      lineSpacingPct: 150,
      groupId: 'grp',
    })
    onParagraphFormat(makeCtx({ selectedIds: ['sub'], enteredGroupId: 'grp' }), {
      spaceAfterPt: 6,
    })
    expect(api.setElementParagraphFormat).toHaveBeenLastCalledWith({
      slideIndex: 3,
      sourceIds: [],
      members: [{ sourceId: 'deep', groupId: 'grp' }],
      spaceAfterPt: 6,
      groupId: 'grp',
    })
  })

  it('Action Settings opens on a member with what it has, and applying stays inside the re-read group', async () => {
    const ctx = makeCtx({ selectedIds: ['kid'], enteredGroupId: 'grp' })
    await openActionSettings(ctx)
    expect(api.getActions).toHaveBeenCalledWith(3, 'kid', 'grp')
    expect(ctx.setActionDialog).toHaveBeenCalledWith({
      sourceId: 'kid',
      groupId: 'grp',
      initial: { click: { link: null, highlight: true } },
    })

    const click = { link: { kind: 'action' as const, action: 'nextslide' as const } }
    await applyActions(ctx, 'kid', { click }, 'grp')
    expect(api.setActions).toHaveBeenCalledWith({
      slideIndex: 3,
      sourceId: 'kid',
      groupId: 'grp',
      click,
    })
    expect(ctx.applySlide).toHaveBeenCalledWith(3, { page: 2 })
    expect(ctx.setEnteredGroupId).toHaveBeenCalledWith('grp2')
    expect(ctx.setSelectedIds).toHaveBeenCalledWith(['kid2'])
  })

  it('Action Settings on a top-level object names no group', async () => {
    const ctx = makeCtx({ selectedIds: ['a'] })
    await openActionSettings(ctx)
    expect(api.getActions).toHaveBeenCalledWith(3, 'a', undefined)
    expect(ctx.setActionDialog).toHaveBeenCalledWith({
      sourceId: 'a',
      initial: { click: { link: null, highlight: true } },
    })
  })
})
