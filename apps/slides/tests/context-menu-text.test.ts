import { beforeEach, describe, expect, it, vi } from 'vitest'
import { buildCtxItems } from '../src/renderer/context-menu-items'
import * as styleActions from '../src/renderer/style-actions'
import * as tableActions from '../src/renderer/table-actions'
import * as insertActions from '../src/renderer/insert-actions'
import { restoreEditSelection } from '../src/renderer/TextEditOverlay'
import { flushActiveEdit } from '../src/renderer/active-edit'
import { t } from '../src/renderer/i18n/locale'
import type { ActionCtx } from '../src/renderer/action-context'

vi.mock('../src/renderer/konva-adapter', () => ({ isEditableText: () => false }))
vi.mock('../src/renderer/TextEditOverlay', () => ({ restoreEditSelection: vi.fn(() => true) }))
vi.mock('../src/renderer/active-edit', () => ({ flushActiveEdit: vi.fn(async () => {}) }))
vi.mock('../src/renderer/clipboard-actions', () => ({}))
vi.mock('../src/renderer/slide-actions', () => ({}))
vi.mock('../src/renderer/show-actions', () => ({}))
vi.mock('../src/renderer/arrange-actions', () => ({ lockTargets: vi.fn(() => []) }))
vi.mock('../src/renderer/insert-actions', () => ({ openLinkDialog: vi.fn() }))
vi.mock('../src/renderer/picture-edit-actions', () => ({}))
vi.mock('../src/renderer/table-actions', () => ({
  insertAtTarget: vi.fn(),
  deleteAtTarget: vi.fn(),
}))
vi.mock('../src/renderer/style-actions', () => ({
  onFormat: vi.fn(),
  onParagraphFormat: vi.fn(),
}))

const nativeClipboard = vi.fn()
const openFormat = vi.fn()
const newComment = vi.fn()

function makeTextCtx(collapsed: boolean, hasClipboard = true) {
  return {
    ctxMenu: { kind: 'text', x: 0, y: 0, collapsed },
    slides: [{}],
    sections: [],
    selectedIds: ['s1'],
    slide: null,
    current: 0,
    hasClipboard,
    canPasteSlide: false,
    editing: { sourceId: 's1' },
    editingCell: null,
    findNodeCtx: () => ({ node: { type: 'text' } }),
    openFormat,
    newComment,
  } as unknown as ActionCtx
}

const find = (ctx: ActionCtx, key: Parameters<typeof t>[0]) =>
  buildCtxItems(ctx).find((i) => i?.label === t(key))

describe('text edit context menu', () => {
  beforeEach(() => {
    vi.clearAllMocks()
    ;(window as unknown as { slidesApi: unknown }).slidesApi = { nativeClipboard }
    document.execCommand = vi.fn()
  })

  it('offers only commands the editor already supports, in PowerPoint order', () => {
    const labels = buildCtxItems(makeTextCtx(false)).map((i) => i?.label ?? '|')
    expect(labels).toEqual([
      t('appCtxCut'),
      t('appCtxCopy'),
      t('appCtxPaste'),
      '|',
      t('appCtxExitEditText'),
      t('appCtxFontDlg'),
      t('appCtxParagraphDlg'),
      t('ribbonBullets'),
      t('ribbonNumbering'),
      '|',
      t('appCtxThesaurus'),
      t('appCtxTranslate'),
      '|',
      t('appCtxFormatTextEffects'),
      t('appCtxFormatTyped', { type: t('paneFormatShape') }),
      '|',
      t('appCtxHyperlink'),
      t('redactMenuLabel'),
      '|',
      t('ribbonNewComment'),
    ])
  })

  it('Thesaurus… needs a picked word; it and Translate… run their commands on the saved selection', () => {
    const run = vi.fn()
    const item = (ctx: ActionCtx, key: Parameters<typeof t>[0]) =>
      buildCtxItems(ctx, run).find((i) => i?.label === t(key))
    expect(item(makeTextCtx(true), 'appCtxThesaurus')?.disabled).toBe(true)
    item(makeTextCtx(false), 'appCtxThesaurus')?.onClick?.()
    item(makeTextCtx(true), 'appCtxTranslate')?.onClick?.()
    expect(run.mock.calls).toEqual([['thesaurus'], ['translate']])
    expect(restoreEditSelection).toHaveBeenCalledTimes(2)
  })

  it('cut/copy need a ranged selection; paste needs clipboard content', () => {
    const caret = makeTextCtx(true, false)
    expect(find(caret, 'appCtxCut')?.disabled).toBe(true)
    expect(find(caret, 'appCtxCopy')?.disabled).toBe(true)
    expect(find(caret, 'appCtxPaste')?.disabled).toBe(true)
    const ranged = makeTextCtx(false)
    expect(find(ranged, 'appCtxCut')?.disabled).toBeFalsy()
    expect(find(ranged, 'appCtxCopy')?.disabled).toBeFalsy()
    expect(find(ranged, 'appCtxPaste')?.disabled).toBeFalsy()
  })

  it('clipboard commands go through the native clipboard so the edit session survives', () => {
    const ctx = makeTextCtx(false)
    find(ctx, 'appCtxCut')?.onClick?.()
    find(ctx, 'appCtxPaste')?.onClick?.()
    expect(nativeClipboard.mock.calls).toEqual([['cut'], ['paste']])
    expect(restoreEditSelection).toHaveBeenCalledTimes(2)
  })

  it('Font, Paragraph and the list commands restore the saved selection before they run', () => {
    const run = vi.fn()
    const ctx = makeTextCtx(true)
    const item = (key: Parameters<typeof t>[0]) =>
      buildCtxItems(ctx, run).find((i) => i?.label === t(key))
    item('appCtxFontDlg')?.onClick?.()
    item('appCtxParagraphDlg')?.onClick?.()
    expect(restoreEditSelection).toHaveBeenCalledTimes(2)
    expect(run.mock.calls).toEqual([['font-dialog'], ['paragraph-dialog']])
    item('ribbonNumbering')?.onClick?.()
    expect(styleActions.onParagraphFormat).toHaveBeenCalledWith(ctx, { bullet: 'number' })
    item('appCtxHyperlink')?.onClick?.()
    expect(insertActions.openLinkDialog).toHaveBeenCalledWith(ctx)
  })

  it('Exit Edit Text commits the edit; New Comment opens the composer', () => {
    const ctx = makeTextCtx(true)
    find(ctx, 'appCtxExitEditText')?.onClick?.()
    expect(restoreEditSelection).toHaveBeenCalled()
    expect(flushActiveEdit).toHaveBeenCalledWith(ctx)
    find(ctx, 'ribbonNewComment')?.onClick?.()
    expect(newComment).toHaveBeenCalled()
  })

  it('format entry names the edited element, also for a table cell edit', () => {
    const cell = {
      ...makeTextCtx(true),
      editing: null,
      editingCell: { sourceId: 'tbl', row: 0, col: 0 },
      findNodeCtx: () => ({ node: { type: 'table' } }),
    } as unknown as ActionCtx
    const item = buildCtxItems(cell).find(
      (i) => i?.label === t('appCtxFormatTyped', { type: t('paneFormatShape') }),
    )
    expect(item).toBeTruthy()
    item?.onClick?.()
    expect(openFormat).toHaveBeenCalled()
  })

  it.each([
    ['ribbonInsert', 'appCtxInsertColsLeft', 'insertAtTarget', 'left'],
    ['ribbonInsert', 'appCtxInsertColsRight', 'insertAtTarget', 'right'],
    ['ribbonInsert', 'appCtxInsertRowsAbove', 'insertAtTarget', 'above'],
    ['ribbonInsert', 'appCtxInsertRowsBelow', 'insertAtTarget', 'below'],
    ['appCtxDelete', 'ribbonTblDeleteCols', 'deleteAtTarget', 'col'],
    ['appCtxDelete', 'ribbonTblDeleteRows', 'deleteAtTarget', 'row'],
  ] as const)('commits the edited cell before %s > %s', async (menu, item, action, side) => {
    const ctx = {
      ...makeTextCtx(true),
      editing: null,
      editingCell: { sourceId: 'tbl', row: 2, col: 3 },
    }
    const command = find(ctx, menu)?.sub?.find((entry) => entry?.label === t(item))
    command?.onClick?.()
    expect(restoreEditSelection).toHaveBeenCalled()
    expect(flushActiveEdit).toHaveBeenCalledWith(ctx)
    expect(tableActions[action]).not.toHaveBeenCalled()
    await Promise.resolve()
    expect(tableActions[action]).toHaveBeenCalledWith(ctx, side)
  })

  it('a cell edit drops bullets/numbering (no cell-scoped path) but keeps selection commands', () => {
    const cell = {
      ...makeTextCtx(false),
      editing: null,
      editingCell: { sourceId: 'tbl', row: 0, col: 0 },
    } as unknown as ActionCtx
    const labels = buildCtxItems(cell).map((i) => i?.label ?? '|')
    expect(labels).not.toContain(t('ribbonBullets'))
    expect(labels).not.toContain(t('ribbonNumbering'))
    expect(labels.filter((l) => l === '|')).toHaveLength(5)
    expect(labels).toEqual(expect.arrayContaining([t('appCtxFontDlg'), t('appCtxHyperlink')]))
  })
})
