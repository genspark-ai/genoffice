import { afterEach, describe, expect, it, vi } from 'vitest'
import type { CopyElementsOp, DeleteElementsOp } from '../src/shared/ipc'
import type { ActionCtx } from '../src/renderer/action-context'
import {
  copySelected,
  cutSelected,
  deleteSelected,
  duplicateSelected,
  pasteAs,
  pasteClipboard,
  pasteParagraphs,
} from '../src/renderer/clipboard-actions'
import { flushActiveEdit } from '../src/renderer/active-edit'
import { restoreEditSelection } from '../src/renderer/TextEditOverlay'
import { renderSelectionToPngBase64 } from '../src/renderer/selection-image'

vi.mock('../src/renderer/selection-image', () => ({ renderSelectionToPngBase64: vi.fn() }))
vi.mock('../src/renderer/export-render', () => ({ renderSlidesToPngBase64: vi.fn() }))
vi.mock('../src/renderer/i18n/locale', () => ({ t: (key: string) => key }))
vi.mock('../src/renderer/TextEditOverlay', () => ({ restoreEditSelection: vi.fn(() => true) }))
vi.mock('../src/renderer/active-edit', () => ({ flushActiveEdit: vi.fn(async () => {}) }))

function setup() {
  const api = {
    copyElements: vi.fn(async (_op: CopyElementsOp) => 2),
    copyElementsImage: vi.fn(async () => true),
  }
  vi.stubGlobal('window', { slidesApi: api })
  const ctx = {
    current: 0,
    selectedIds: ['a', 'b'],
    slide: { nodes: [], widthPx: 1280, heightPx: 720 },
    images: new Map(),
    setHasClipboard: vi.fn(),
    setStatus: vi.fn(),
  } as unknown as ActionCtx
  return { api, ctx }
}

afterEach(() => {
  vi.unstubAllGlobals()
  vi.resetAllMocks()
})

describe('copy selected slide elements', () => {
  it('copies editable data immediately, then attaches the PNG to the same clipboard token', async () => {
    const { api, ctx } = setup()
    let complete!: (png: string) => void
    vi.mocked(renderSelectionToPngBase64).mockReturnValue(
      new Promise((r) => {
        complete = r
      }),
    )
    const copying = copySelected(ctx)
    await vi.waitFor(() => expect(renderSelectionToPngBase64).toHaveBeenCalled())
    const op = api.copyElements.mock.calls[0]![0]
    expect(op).toMatchObject({
      slideIndex: 0,
      sourceIds: ['a', 'b'],
      clipboardToken: expect.any(String),
    })
    expect(ctx.setHasClipboard).toHaveBeenCalledWith(true)
    expect(api.copyElementsImage).not.toHaveBeenCalled()
    complete('png-data')
    await copying
    expect(api.copyElementsImage).toHaveBeenCalledWith(op.clipboardToken, 'png-data')
  })

  it('keeps editable copying available when rendering fails', async () => {
    const { api, ctx } = setup()
    vi.mocked(renderSelectionToPngBase64).mockRejectedValue(new Error('image failed'))
    await expect(copySelected(ctx)).resolves.toBeUndefined()
    expect(ctx.setHasClipboard).toHaveBeenCalledWith(true)
    expect(api.copyElementsImage).not.toHaveBeenCalled()
  })

  it('does not render or modify the clipboard with no copied elements', async () => {
    const { api, ctx } = setup()
    api.copyElements.mockResolvedValue(0)
    await copySelected(ctx)
    expect(renderSelectionToPngBase64).not.toHaveBeenCalled()
    expect(api.copyElementsImage).not.toHaveBeenCalled()
    expect(ctx.setHasClipboard).not.toHaveBeenCalled()
  })
})

describe('delete selected slide elements', () => {
  function deleteSetup(selectedIds: string[]) {
    const api = {
      copyElements: vi.fn(async () => selectedIds.length),
      deleteElements: vi.fn(async (_op: DeleteElementsOp) => ({ nodes: [] })),
    }
    vi.stubGlobal('window', { slidesApi: api })
    const ctx = {
      current: 3,
      selectedIds,
      applySlide: vi.fn(),
      setSelectedIds: vi.fn(),
      setHasClipboard: vi.fn(),
      setStatus: vi.fn(),
    } as unknown as ActionCtx
    return { api, ctx }
  }

  it('deletes the whole selection in one call and applies the slide once', async () => {
    const { api, ctx } = deleteSetup(['a', 'b', 'c'])
    await deleteSelected(ctx)
    expect(api.deleteElements).toHaveBeenCalledTimes(1)
    expect(api.deleteElements).toHaveBeenCalledWith({ slideIndex: 3, sourceIds: ['a', 'b', 'c'] })
    expect(ctx.applySlide).toHaveBeenCalledTimes(1)
    expect(ctx.applySlide).toHaveBeenCalledWith(3, { nodes: [] })
    expect(ctx.setSelectedIds).toHaveBeenCalledWith([])
  })

  it('clears the selection without an IPC call when nothing is selected', async () => {
    const { api, ctx } = deleteSetup([])
    await deleteSelected(ctx)
    expect(api.deleteElements).not.toHaveBeenCalled()
    expect(ctx.setSelectedIds).toHaveBeenCalledWith([])
  })

  it('leaves the page alone when the main process refuses the batch', async () => {
    const { api, ctx } = deleteSetup(['a'])
    api.deleteElements.mockResolvedValue(null as never)
    await deleteSelected(ctx)
    expect(ctx.applySlide).not.toHaveBeenCalled()
    expect(ctx.setSelectedIds).toHaveBeenCalledWith([])
  })

  it('cut copies, deletes as one batch, then reports the cut count', async () => {
    const { api, ctx } = deleteSetup(['a', 'b'])
    await cutSelected(ctx)
    expect(api.copyElements).toHaveBeenCalledWith({
      slideIndex: 3,
      sourceIds: ['a', 'b'],
      cut: true,
    })
    expect(api.deleteElements).toHaveBeenCalledTimes(1)
    expect(ctx.setStatus).toHaveBeenCalledWith('appStatusCut')
  })
})

describe('pasteParagraphs', () => {
  it('maps lines to single-run paragraphs unchanged', () => {
    expect(pasteParagraphs('a\nb\r\nc')).toEqual({
      paragraphs: [{ runs: [{ text: 'a' }] }, { runs: [{ text: 'b' }] }, { runs: [{ text: 'c' }] }],
      truncated: false,
    })
  })

  it('keeps a large but ordinary paste intact', () => {
    const out = pasteParagraphs(`${'x'.repeat(200)}\n`.repeat(4000))
    expect(out.truncated).toBe(false)
    expect(out.paragraphs).toHaveLength(4001)
  })

  it('caps hostile clipboard text and reports the trim', () => {
    const start = Date.now()
    const out = pasteParagraphs(`${'x'.repeat(100000)}\n`.repeat(5000))
    expect(Date.now() - start).toBeLessThan(5000)
    expect(out.truncated).toBe(true)
    expect(out.paragraphs.length).toBeLessThanOrEqual(50_000)
    const chars = out.paragraphs.flatMap((p) => p.runs.map((r) => r.text)).join('').length
    expect(chars).toBeLessThanOrEqual(1_000_000)
    expect(pasteParagraphs('a\n'.repeat(60_000)).truncated).toBe(true)
  })
})

describe('Paste Special pastes the clipboard as the one format picked', () => {
  function pasteSetup(over: Record<string, unknown> = {}) {
    const api = {
      pasteSlide: vi.fn(async (_op: unknown) => null),
      pasteElements: vi.fn(async () => ({ slide: {}, sourceIds: ['n1'] })),
      clipboardExternal: vi.fn(async (only?: string) =>
        only === 'image'
          ? { kind: 'image', base64: 'AAAA', ext: 'png' }
          : { kind: 'text', text: 'one\ntwo' },
      ),
      addElement: vi.fn(async (_op: unknown) => ({ slide: {}, sourceId: 't1' })),
      nativeClipboard: vi.fn(async (_op: string) => {}),
    }
    vi.stubGlobal('window', { slidesApi: api })
    const ctx = {
      current: 2,
      selectedSlides: [1, 2],
      slide: { nodes: [], widthPx: 1280, heightPx: 720 },
      editing: null,
      editingCell: null,
      applySlide: vi.fn(),
      setSelectedIds: vi.fn(),
      setEditing: vi.fn(),
      setStatus: vi.fn(),
      ...over,
    } as unknown as ActionCtx
    return { api, ctx }
  }

  it('a slide in the mode the format stands for, after the last selected slide', async () => {
    const { api, ctx } = pasteSetup()
    await pasteAs(ctx, 'slide-source')
    expect(api.pasteSlide).toHaveBeenCalledWith(
      expect.objectContaining({ afterIndex: 2, mode: 'source' }),
    )
  })

  it('copied objects as objects, without asking what else the clipboard holds', async () => {
    const { api, ctx } = pasteSetup()
    await pasteAs(ctx, 'object')
    expect(api.pasteElements).toHaveBeenCalledTimes(1)
    expect(api.clipboardExternal).not.toHaveBeenCalled()
    expect(ctx.setSelectedIds).toHaveBeenCalledWith(['n1'])
  })

  it('plain text on the slide as a text box of its lines', async () => {
    const { api, ctx } = pasteSetup()
    await pasteAs(ctx, 'text')
    expect(api.clipboardExternal).toHaveBeenCalledWith('text')
    expect(api.addElement.mock.calls[0]![0]).toMatchObject({
      kind: 'textbox',
      paragraphs: [{ runs: [{ text: 'one' }] }, { runs: [{ text: 'two' }] }],
    })
  })

  it('an object picked while text is being edited: the edit is committed, then the object lands on the slide', async () => {
    const { api, ctx } = pasteSetup({ editing: { sourceId: 's1' } })
    await pasteAs(ctx, 'object')
    expect(restoreEditSelection).toHaveBeenCalledTimes(1)
    expect(flushActiveEdit).toHaveBeenCalledWith(ctx)
    expect(api.pasteElements).toHaveBeenCalledTimes(1)
    expect(api.nativeClipboard).not.toHaveBeenCalled()
  })

  it('text into the text being edited: at the caret, formatted or matching what is there', async () => {
    const { api, ctx } = pasteSetup({ editing: { sourceId: 's1' } })
    await pasteAs(ctx, 'html')
    await pasteAs(ctx, 'text')
    expect(restoreEditSelection).toHaveBeenCalledTimes(2)
    expect(api.nativeClipboard.mock.calls.map((c) => c[0])).toEqual(['paste', 'pasteAndMatchStyle'])
    expect(api.addElement).not.toHaveBeenCalled()
  })
})

describe('a member of the group being edited', () => {
  const box = { x: 10, y: 20, w: 30, h: 40, rotationDeg: 0 }
  const member = { sourceId: 'm', type: 'shape', box }
  const group = (flipH = false) => ({
    sourceId: 'g',
    type: 'group',
    box: { x: 100, y: 200, w: 300, h: 400, rotationDeg: 0, flipH },
    children: [member],
  })
  function memberSetup(top = group()) {
    const pasted = { slide: { nodes: ['after'] }, sourceIds: ['m2'], groupId: 'g2' }
    const api = {
      copyElements: vi.fn(async (_op: CopyElementsOp) => 1),
      copyElementsImage: vi.fn(async () => true),
      deleteElements: vi.fn(async (_op: DeleteElementsOp) => ({ nodes: [] })),
      clipboardExternal: vi.fn(async () => ({ kind: 'internal' })),
      pasteElements: vi.fn(async (_op: unknown): Promise<unknown> => pasted),
      duplicateElements: vi.fn(async (_op: unknown) => pasted),
    }
    vi.stubGlobal('window', { slidesApi: api })
    const ctx = {
      current: 0,
      selectedIds: ['m'],
      enteredGroupId: 'g',
      groupIdOf: (id: string) => (id === 'm' ? 'g' : undefined),
      findNodeCtx: (id: string) =>
        id === 'm' ? { node: member, groupId: 'g', groups: [top] } : null,
      slide: { nodes: [top], widthPx: 1280, heightPx: 720 },
      images: new Map(),
      setHasClipboard: vi.fn(),
      setStatus: vi.fn(),
      applySlide: vi.fn(),
      setSelectedIds: vi.fn(),
      setEnteredGroupId: vi.fn(),
      setEditing: vi.fn(),
    } as unknown as ActionCtx
    return { api, ctx, pasted }
  }

  it('is copied as a member, with a picture of it where it stands on the slide', async () => {
    const { api, ctx } = memberSetup()
    vi.mocked(renderSelectionToPngBase64).mockResolvedValue('png')
    await copySelected(ctx)
    expect(api.copyElements.mock.calls[0]![0]).toMatchObject({ sourceIds: ['m'], groupId: 'g' })
    const [from, ids] = vi.mocked(renderSelectionToPngBase64).mock.calls[0]!
    expect(ids).toEqual(['m'])
    expect(from.nodes).toHaveLength(1)
    expect(from.nodes[0]).toMatchObject({ sourceId: 'm', box: { x: 110, y: 220, w: 30, h: 40 } })
    expect(api.copyElementsImage).toHaveBeenCalled()
  })

  it('in a mirrored group is copied without the picture', async () => {
    const { api, ctx } = memberSetup(group(true))
    await copySelected(ctx)
    expect(api.copyElements).toHaveBeenCalled()
    expect(renderSelectionToPngBase64).not.toHaveBeenCalled()
    expect(api.copyElementsImage).not.toHaveBeenCalled()
  })

  it('is cut as a member and removed from its group', async () => {
    const { api, ctx } = memberSetup()
    await cutSelected(ctx)
    expect(api.copyElements.mock.calls[0]![0]).toMatchObject({ cut: true, groupId: 'g' })
    expect(api.deleteElements.mock.calls[0]![0]).toMatchObject({ sourceIds: ['m'], groupId: 'g' })
  })

  it('is pasted on the slide while a member is still selected: the paste leaves the group', async () => {
    const { api, ctx } = memberSetup()
    api.pasteElements.mockResolvedValue({ slide: { nodes: [] }, sourceIds: ['top'] })
    await pasteClipboard(ctx)
    expect(api.pasteElements.mock.calls[0]![0]).not.toHaveProperty('groupId')
    expect(ctx.setEnteredGroupId).toHaveBeenCalledWith(null)
    expect(ctx.setSelectedIds).toHaveBeenCalledWith(['top'])
  })

  it('is duplicated into its group: one step on the slide, or the drag turned to the slide', async () => {
    const { api, ctx } = memberSetup()
    await duplicateSelected(ctx, ['m'])
    expect(api.duplicateElements.mock.calls[0]![0]).toEqual({
      slideIndex: 0,
      sourceIds: ['m'],
      dxPx: 16,
      dyPx: 16,
      fitWidthPx: expect.any(Number),
      groupId: 'g',
    })
    expect(ctx.setEnteredGroupId).toHaveBeenCalledWith('g2')
    expect(ctx.setSelectedIds).toHaveBeenCalledWith(['m2'])
    await duplicateSelected(ctx, ['m'], { dxPx: 5, dyPx: -7, dragged: true })
    expect(api.duplicateElements.mock.calls[1]![0]).toMatchObject({ dxPx: 5, dyPx: -7 })
  })

  it('dragged inside a turned group is stepped along the slide, so every copy moves alike', async () => {
    const turned = group()
    turned.box.rotationDeg = 90
    const { api, ctx } = memberSetup(turned)
    await duplicateSelected(ctx, ['m'], { dxPx: 5, dyPx: -7, dragged: true })
    const op = api.duplicateElements.mock.calls[0]![0] as { dxPx: number; dyPx: number }
    expect(op.dxPx).toBeCloseTo(7)
    expect(op.dyPx).toBeCloseTo(5)
  })

  it('a top-level duplicate carries no group', async () => {
    const { api, ctx } = memberSetup()
    await duplicateSelected({ ...ctx, enteredGroupId: null } as ActionCtx, ['top'], {
      dxPx: 5,
      dyPx: 5,
      dragged: true,
    })
    const op = api.duplicateElements.mock.calls[0]![0] as Record<string, unknown>
    expect(op).toMatchObject({ dxPx: 5, dyPx: 5 })
    expect(op.groupId).toBeUndefined()
  })
})
