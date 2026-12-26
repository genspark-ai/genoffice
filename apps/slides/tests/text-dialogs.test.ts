import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, createElement, type ReactElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { ColorPickerThemeContext, fieldLabel } from '@genoffice/ui'
import { t, type StringKey } from '../src/renderer/i18n/locale'
import { ColumnsDialog, FontDialog, ParagraphDialog } from '../src/renderer/components/TextDialogs'
import {
  applyColumns,
  applyFontPatch,
  applyParagraphPatch,
  columnTargets,
  fontDialogPatch,
  kerningValues,
  indentFromFile,
  indentToFile,
  lengthEntry,
  lineAtFor,
  paragraphDialogPatch,
  paragraphValuesOf,
  applyProofing,
  applyProofingScope,
  readProofingScopes,
  readColumns,
  readFontValues,
  readProofing,
  scriptOf,
  type FontDialogValues,
  type ParagraphDialogValues,
} from '../src/renderer/text-dialogs'
import * as activeEdit from '../src/renderer/active-edit'
import * as styleActions from '../src/renderer/style-actions'
import * as overlay from '../src/renderer/TextEditOverlay'
import type { ActionCtx } from '../src/renderer/action-context'

vi.mock('../src/renderer/TextEditOverlay', () => ({
  applySelectionFontFamily: vi.fn(),
  applySelectionRunMarks: vi.fn(() => true),
  markSelectionColorScheme: vi.fn(),
  selectionRunMarks: vi.fn(() => null),
  selectionSourceParagraphs: vi.fn(() => null),
  setSelectionFontSizePt: vi.fn(),
  restoreEditSelection: vi.fn(() => true),
  selectWholeEdit: vi.fn(() => true),
}))
vi.mock('../src/renderer/style-actions', () => ({ onAlign: vi.fn(), onParagraphFormat: vi.fn() }))
vi.mock('../src/renderer/active-edit', () => ({
  flushActiveEdit: vi.fn(async () => {}),
  editCommitted: vi.fn(async () => {}),
}))

const run = (text: string, over: Record<string, unknown> = {}) => ({
  text,
  bold: false,
  italic: false,
  underline: false,
  color: '#112233',
  ...over,
})
const textNode = (sourceId: string, runs: unknown[], text: Record<string, unknown> = {}) => ({
  sourceId,
  type: 'shape',
  text: { lines: [{ runs }], ...text },
})

const api = {
  beginHistoryBatch: vi.fn(async () => true),
  endHistoryBatch: vi.fn(async () => 1),
  setElementFont: vi.fn(async () => ({ page: 1 })),
  setElementParagraphFormat: vi.fn(async () => ({ page: 1 })),
  setTextBodyProps: vi.fn(async () => ({ page: 1 })),
}

function makeCtx(
  nodes: Array<{ sourceId: string }>,
  over: Record<string, unknown> = {},
): ActionCtx {
  return {
    current: 2,
    selectedIds: nodes.map((n) => n.sourceId),
    editing: null,
    editingCell: null,
    findNodeCtx: (id: string) => {
      const node = nodes.find((n) => n.sourceId === id)
      return node ? { node } : null
    },
    groupIdOf: () => undefined,
    applySlide: vi.fn(),
    ...over,
  } as unknown as ActionCtx
}

const FONT: FontDialogValues = {
  family: 'Calibri',
  style: 'regular',
  size: '18',
  color: '#112233',
  asianFamily: '',
  underlineStyle: 'none',
  underlineColor: '',
  strike: 'none',
  offset: '0',
  cap: 'none',
  spacing: 'normal',
  spacingBy: '',
  kerning: true,
  kernFrom: '12',
}
const PARA: ParagraphDialogValues = {
  align: 'left',
  beforeTextEmu: 0,
  special: 'none',
  byEmu: 0,
  before: '',
  after: '',
  line: '',
  at: '',
}
const para = (over: Record<string, unknown> = {}) => ({
  marLEmu: 0,
  indentEmu: 0,
  spaceBeforePt: 0,
  spaceAfterPt: 0,
  lineSpacingPct: 100,
  cap: 'none',
  letterSpacingPt: 0,
  ...over,
})

describe('Format > Font', () => {
  beforeEach(() => {
    vi.clearAllMocks()
    ;(window as unknown as { slidesApi: typeof api }).slidesApi = api
  })

  it('patches only what was changed in the dialog', () => {
    expect(fontDialogPatch(FONT, FONT)).toEqual({})
    expect(
      fontDialogPatch(FONT, { ...FONT, family: 'Arial', style: 'boldItalic', size: '24' }),
    ).toEqual({ family: 'Arial', bold: true, italic: true, sizePt: 24 })
    expect(fontDialogPatch(FONT, { ...FONT, underlineStyle: 'sng', color: '#FF0000' })).toEqual({
      underline: true,
      underlineStyle: 'sng',
      underlineColor: '',
      color: '#FF0000',
    })
  })

  it('sends an underline its style and colour together, and takes both off with None', () => {
    const wavy: FontDialogValues = { ...FONT, underlineStyle: 'wavy', underlineColor: '#00AA00' }
    expect(fontDialogPatch(FONT, wavy)).toEqual({
      underline: true,
      underlineStyle: 'wavy',
      underlineColor: '#00AA00',
    })
    expect(fontDialogPatch(wavy, { ...wavy, underlineColor: '' })).toEqual({
      underline: true,
      underlineStyle: 'wavy',
      underlineColor: '',
    })
    expect(fontDialogPatch(wavy, { ...wavy, underlineColor: '#00aa00' })).toEqual({})
    expect(fontDialogPatch(wavy, { ...wavy, underlineStyle: 'none' })).toEqual({ underline: false })
    // shapes that differ in style: only the colour goes
    const mixed: FontDialogValues = { ...FONT, underlineStyle: '', underlineColor: null }
    expect(fontDialogPatch(mixed, mixed)).toEqual({})
    expect(fontDialogPatch(mixed, { ...mixed, underlineColor: '#0000FF' })).toEqual({
      underlineColor: '#0000FF',
    })
  })

  it('tells a single strikethrough from a double one', () => {
    expect(fontDialogPatch(FONT, { ...FONT, strike: 'double' })).toEqual({
      strike: true,
      strikeStyle: 'dblStrike',
    })
    expect(fontDialogPatch({ ...FONT, strike: 'double' }, { ...FONT, strike: 'single' })).toEqual({
      strike: true,
      strikeStyle: 'sngStrike',
    })
    expect(fontDialogPatch({ ...FONT, strike: 'double' }, { ...FONT, strike: 'none' })).toEqual({
      strike: false,
    })
  })

  it('takes the offset as typed, a superscript or subscript being an offset', () => {
    expect(scriptOf('30')).toBe('super')
    expect(scriptOf('-25%')).toBe('sub')
    expect(scriptOf('0')).toBe('none')
    expect(scriptOf('')).toBe('')
    expect(fontDialogPatch(FONT, { ...FONT, offset: '30' })).toEqual({ baselinePct: 30 })
    expect(fontDialogPatch(FONT, { ...FONT, offset: '-40%' })).toEqual({ baselinePct: -40 })
    expect(fontDialogPatch({ ...FONT, offset: '30' }, { ...FONT, offset: '0' })).toEqual({
      baselinePct: 0,
    })
    for (const offset of ['', 'up', '250'])
      expect(fontDialogPatch(FONT, { ...FONT, offset })).toEqual({})
  })

  it('sets an Asian text font apart from the Latin one', () => {
    expect(fontDialogPatch(FONT, { ...FONT, asianFamily: ' SimSun ' })).toEqual({
      asianFamily: 'SimSun',
    })
    expect(
      fontDialogPatch({ ...FONT, asianFamily: 'SimSun' }, { ...FONT, asianFamily: '' }),
    ).toEqual({})
  })

  it('leaves a mixed state alone until something is picked for it', () => {
    const mixed: FontDialogValues = { ...FONT, family: '', style: '', size: '', strike: '' }
    expect(fontDialogPatch(mixed, mixed)).toEqual({})
    expect(fontDialogPatch(mixed, { ...mixed, style: 'regular' })).toEqual({
      bold: false,
      italic: false,
    })
    expect(fontDialogPatch(mixed, { ...mixed, strike: 'single' })).toEqual({
      strike: true,
      strikeStyle: 'sngStrike',
    })
  })

  it('takes a theme colour with its link, also one that looks like the colour it had', () => {
    const colorScheme = { scheme: 'accent1', lumMod: 75000 }
    for (const color of ['#ABCDEF', FONT.color!])
      expect(fontDialogPatch(FONT, { ...FONT, color, colorScheme })).toEqual({ color, colorScheme })
  })

  it('ignores a size that is not a usable number', () => {
    for (const size of ['', 'big', '0', '-4', '5000'])
      expect(fontDialogPatch(FONT, { ...FONT, size })).toEqual({})
    expect(fontDialogPatch(FONT, { ...FONT, size: '10,5' })).toEqual({ sizePt: 10.5 })
  })

  it('opens with what the selected shapes share, and blanks where they differ', () => {
    const a = textNode('a', [run('one', { bold: true, strike: true }), run('  ')])
    const b = textNode('b', [run('two', { bold: true, color: '#445566' })])
    const font = { family: 'Calibri', sizePt: 18, sizeMixed: true }
    expect(readFontValues(makeCtx([a, b]), font)).toEqual({
      family: 'Calibri',
      asianFamily: '',
      size: '',
      style: 'bold',
      underlineStyle: 'none',
      underlineColor: '',
      strike: '',
      color: null,
      offset: '0',
      cap: '',
      spacing: '',
      spacingBy: '',
      kerning: '',
      kernFrom: '',
    })
    expect(readFontValues(makeCtx([a]), { family: 'Calibri', sizePt: 18 })).toMatchObject({
      size: '18',
      strike: 'single',
      color: '#112233',
    })
  })

  it('opens with the decorations, offset and Asian face the runs share', () => {
    const a = textNode('a', [
      run('one', {
        underline: true,
        underlineStyle: 'wavy',
        underlineColor: '#00AA00',
        strike: true,
        strikeDouble: true,
        baselinePct: 40,
        eaFont: 'SimSun',
      }),
    ])
    const b = textNode('b', [run('two', { underline: true })])
    const font = { family: 'Calibri', sizePt: 18 }
    expect(readFontValues(makeCtx([a]), font)).toMatchObject({
      underlineStyle: 'wavy',
      underlineColor: '#00AA00',
      strike: 'double',
      offset: '40',
      asianFamily: 'SimSun',
    })
    expect(readFontValues(makeCtx([a, b]), font)).toMatchObject({
      underlineStyle: '',
      underlineColor: null,
      strike: '',
      offset: '',
      asianFamily: '',
    })
  })

  it('opens while typing with the marks the selection stands at', () => {
    const state: Record<string, boolean> = { underline: true, strikeThrough: true }
    Object.assign(document, {
      queryCommandState: (cmd: string) => !!state[cmd],
      queryCommandValue: () => 'rgb(17, 34, 51)',
    })
    vi.mocked(overlay.selectionRunMarks).mockReturnValueOnce({
      cap: 'small',
      letterSpacingPt: 2,
      kernPt: 0,
      underlineStyle: 'dbl',
      underlineColor: '#FF0000',
      strikeStyle: 'dblStrike',
      baselinePct: null,
      eaFont: 'SimSun',
      lang: '',
      noProof: false,
    })
    const ctx = makeCtx([textNode('a', [run('x')])], { editing: { sourceId: 'a' } })
    expect(readFontValues(ctx, { family: 'Calibri', sizePt: 18 })).toMatchObject({
      cap: 'small',
      spacing: 'expanded',
      spacingBy: '2',
      underlineStyle: 'dbl',
      underlineColor: '#FF0000',
      strike: 'double',
      offset: '',
      asianFamily: 'SimSun',
      // the selection states kern="0"
      kerning: false,
      kernFrom: '12',
    })
  })

  it('Use kerning for fonts: on from 12 pt when the text states nothing, written only when changed', () => {
    expect(kerningValues(undefined)).toEqual({ kerning: true, kernFrom: '12' })
    expect(kerningValues(0)).toEqual({ kerning: false, kernFrom: '12' })
    expect(kerningValues(18)).toEqual({ kerning: true, kernFrom: '18' })
    expect(kerningValues(null)).toEqual({ kerning: '', kernFrom: '' })

    expect(fontDialogPatch(FONT, { ...FONT })).toEqual({})
    expect(fontDialogPatch(FONT, { ...FONT, kerning: false })).toEqual({ kernPt: 0 })
    expect(fontDialogPatch(FONT, { ...FONT, kernFrom: '24' })).toEqual({ kernPt: 24 })
    expect(fontDialogPatch(FONT, { ...FONT, kernFrom: '0' })).toEqual({})
    expect(fontDialogPatch(FONT, { ...FONT, kernFrom: '1001' })).toEqual({})
    const off: FontDialogValues = { ...FONT, kerning: false }
    expect(fontDialogPatch(off, { ...off, kerning: true })).toEqual({ kernPt: 12 })
    const mixed: FontDialogValues = { ...FONT, kerning: '', kernFrom: '' }
    expect(fontDialogPatch(mixed, { ...mixed })).toEqual({})

    const text = (over: Record<string, unknown>) => ({
      lines: [{ runs: [run('x')], para: para({ cap: 'none', letterSpacingPt: 0, ...over }) }],
    })
    const a = { sourceId: 'a', type: 'shape', text: text({}) }
    const b = { sourceId: 'b', type: 'shape', text: text({ kernPt: 0 }) }
    const font = { family: 'Calibri', sizePt: 18 }
    expect(readFontValues(makeCtx([a]), font)).toMatchObject({ kerning: true, kernFrom: '12' })
    expect(readFontValues(makeCtx([b]), font)).toMatchObject({ kerning: false, kernFrom: '12' })
    expect(readFontValues(makeCtx([a, b]), font)).toMatchObject({ kerning: '', kernFrom: '' })
  })

  it('sets casing and character spacing only when they were changed', () => {
    expect(fontDialogPatch(FONT, { ...FONT, cap: 'small' })).toEqual({ cap: 'small' })
    expect(fontDialogPatch({ ...FONT, cap: 'all' }, { ...FONT, cap: 'none' })).toEqual({
      cap: 'none',
    })
    expect(fontDialogPatch(FONT, { ...FONT, spacing: 'expanded', spacingBy: '1.5' })).toEqual({
      letterSpacingPt: 1.5,
    })
    expect(fontDialogPatch(FONT, { ...FONT, spacing: 'condensed', spacingBy: '2' })).toEqual({
      letterSpacingPt: -2,
    })
    // Expanded and back to Normal leaves the number of points behind
    expect(fontDialogPatch(FONT, { ...FONT, spacing: 'normal', spacingBy: '1' })).toEqual({})
    const wide: FontDialogValues = { ...FONT, spacing: 'expanded', spacingBy: '3' }
    expect(fontDialogPatch(wide, wide)).toEqual({})
    expect(fontDialogPatch(wide, { ...wide, spacing: 'normal' })).toEqual({ letterSpacingPt: 0 })
    // no amount yet
    expect(fontDialogPatch(FONT, { ...FONT, spacing: 'expanded', spacingBy: '' })).toEqual({})
  })

  it('opens with the casing and spacing the paragraphs share', () => {
    const lines = (over: Record<string, unknown>) => ({
      lines: [{ runs: [run('x')], para: para(over) }],
    })
    const a = { sourceId: 'a', type: 'shape', text: lines({ cap: 'small', letterSpacingPt: 2 }) }
    const b = { sourceId: 'b', type: 'shape', text: lines({ cap: 'all', letterSpacingPt: 2 }) }
    const font = { family: 'Calibri', sizePt: 18 }
    expect(readFontValues(makeCtx([a]), font)).toMatchObject({
      cap: 'small',
      spacing: 'expanded',
      spacingBy: '2',
    })
    expect(readFontValues(makeCtx([a, b]), font)).toMatchObject({ cap: '', spacing: 'expanded' })
  })

  it('Set Proofing Language reads what the selected text is marked as, and marks all of it', () => {
    const fr = textNode('a', [run('x', { lang: 'fr-FR', noProof: true })])
    const en = textNode('b', [run('y', { lang: 'en-US' })])
    expect(readProofing(makeCtx([fr]))).toEqual({ lang: 'fr-FR', noProof: true })
    expect(readProofing(makeCtx([fr, en]))).toEqual({ lang: '', noProof: false })
    expect(readProofing(makeCtx([textNode('c', [run('z')])]))).toEqual({ lang: '', noProof: false })

    applyProofing(makeCtx([fr, en]), 'de-DE', undefined)
    expect(api.setElementFont).toHaveBeenLastCalledWith(
      expect.objectContaining({ slideIndex: 2, sourceIds: ['a', 'b'], lang: 'de-DE' }),
    )
    expect(api.setElementFont).not.toHaveBeenLastCalledWith(
      expect.objectContaining({ noProof: expect.anything() }),
    )
    // only the box changed on text of several languages: each run keeps its own
    applyProofing(makeCtx([fr, en]), undefined, true)
    expect(api.setElementFont).toHaveBeenLastCalledWith(expect.objectContaining({ noProof: true }))
    expect(api.setElementFont).not.toHaveBeenLastCalledWith(
      expect.objectContaining({ lang: expect.anything() }),
    )
    api.setElementFont.mockClear()
    applyProofing(makeCtx([fr, en]), undefined, undefined)
    expect(api.setElementFont).not.toHaveBeenCalled()
    applyProofing(makeCtx([fr]), 'de-DE', false)
    expect(api.setElementFont).toHaveBeenLastCalledWith(
      expect.objectContaining({ lang: 'de-DE', noProof: false }),
    )
  })

  it('Set Proofing Language has three scopes: the selection, the slide, the document', async () => {
    const fr = textNode('a', [run('x', { lang: 'fr-FR', noProof: true })])
    const en = textNode('b', [run('y', { lang: 'en-US' })])
    const group = {
      sourceId: 'g',
      type: 'group',
      children: [textNode('m', [run('z', { lang: 'fr-FR', noProof: true })])],
    }
    const pic = { sourceId: 'p', type: 'picture' }
    const slides = [{ nodes: [en] }, { nodes: [] }, { nodes: [fr, group, pic] }]
    const applySlide = vi.fn()
    const ctx = makeCtx([fr], { slides, slide: slides[2], applySlide })
    expect(readProofingScopes(ctx)).toEqual({
      selected: { lang: 'fr-FR', noProof: true },
      // the slide's shapes and its group members agree; the document's do not
      slide: { lang: 'fr-FR', noProof: true },
      document: { lang: '', noProof: false },
    })
    // nothing picked: there is no selection to mark
    expect(readProofingScopes(makeCtx([], { slides, slide: slides[2] })).selected).toBeNull()

    api.setElementFont.mockClear()
    await applyProofingScope(() => ctx, 'slide', 'de-DE', undefined)
    expect(api.setElementFont).toHaveBeenCalledTimes(1)
    expect(api.setElementFont).toHaveBeenCalledWith({
      slideIndex: 2,
      sourceIds: ['a', 'p'],
      members: [{ sourceId: 'm', groupId: 'g' }],
      lang: 'de-DE',
    })
    expect(applySlide).toHaveBeenCalledWith(2, { page: 1 })
    expect(api.beginHistoryBatch).not.toHaveBeenCalled()

    // the document: every slide that has something to mark, as one undo step
    api.setElementFont.mockClear()
    await applyProofingScope(() => ctx, 'document', undefined, true)
    expect(api.beginHistoryBatch).toHaveBeenCalledTimes(1)
    expect(api.endHistoryBatch).toHaveBeenCalledTimes(1)
    const calls = api.setElementFont.mock.calls as unknown as Array<
      [{ slideIndex: number; sourceIds: string[] }]
    >
    expect(calls.map(([op]) => [op.slideIndex, op.sourceIds])).toEqual([
      [0, ['b']],
      [2, ['a', 'p']],
    ])
    expect(api.setElementFont).toHaveBeenLastCalledWith(expect.objectContaining({ noProof: true }))

    // text being typed is committed before the slide or the document is marked, so it is marked too;
    // the selection scope leaves the edit open
    const typing = makeCtx([fr], {
      slides,
      slide: slides[2],
      applySlide,
      editing: { sourceId: 'a' },
    })
    for (const mock of [
      overlay.restoreEditSelection,
      activeEdit.flushActiveEdit,
      activeEdit.editCommitted,
    ])
      vi.mocked(mock).mockClear()
    api.setElementFont.mockClear()
    await applyProofingScope(() => typing, 'slide', 'it-IT', undefined)
    expect(overlay.restoreEditSelection).toHaveBeenCalledTimes(1)
    expect(activeEdit.flushActiveEdit).toHaveBeenCalledTimes(1)
    expect(activeEdit.editCommitted).toHaveBeenCalledTimes(1)
    const committed = vi.mocked(activeEdit.editCommitted).mock.invocationCallOrder[0]!
    expect(committed).toBeLessThan(api.setElementFont.mock.invocationCallOrder[0]!)
    await applyProofingScope(() => typing, 'document', 'it-IT', undefined)
    expect(activeEdit.editCommitted).toHaveBeenCalledTimes(2)
    await applyProofingScope(() => typing, 'selected', 'it-IT', undefined)
    expect(activeEdit.editCommitted).toHaveBeenCalledTimes(2)

    // the selection goes the way it always did; nothing to change is nothing done
    api.setElementFont.mockClear()
    await applyProofingScope(() => ctx, 'selected', 'ja-JP', undefined)
    expect(api.setElementFont).toHaveBeenLastCalledWith(
      expect.objectContaining({ slideIndex: 2, sourceIds: ['a'], lang: 'ja-JP' }),
    )
    api.setElementFont.mockClear()
    await applyProofingScope(() => ctx, 'document', undefined, undefined)
    expect(api.setElementFont).not.toHaveBeenCalled()
  })

  it('Set Proofing Language marks the editor selection while typing, a caret the whole text', () => {
    const editing = makeCtx([], { editing: { sourceId: 'a' } })
    vi.mocked(overlay.selectionRunMarks).mockReturnValueOnce({
      cap: 'none',
      letterSpacingPt: 0,
      kernPt: -1,
      underlineStyle: 'sng',
      underlineColor: '',
      strikeStyle: 'sngStrike',
      baselinePct: 0,
      eaFont: '',
      lang: 'ja-JP',
      noProof: null,
    })
    expect(readProofing(editing)).toEqual({ lang: 'ja-JP', noProof: false })

    api.setElementFont.mockClear()
    const collapsed = vi.spyOn(window, 'getSelection')
    collapsed.mockReturnValue({ isCollapsed: true } as Selection)
    applyProofing(editing, 'ko-KR', true)
    expect(overlay.selectWholeEdit).toHaveBeenCalledTimes(1)
    expect(overlay.applySelectionRunMarks).toHaveBeenLastCalledWith({
      lang: 'ko-KR',
      noProof: true,
    })
    collapsed.mockReturnValue({ isCollapsed: false } as Selection)
    applyProofing(editing, 'ko-KR', undefined)
    expect(overlay.selectWholeEdit).toHaveBeenCalledTimes(1)
    expect(overlay.applySelectionRunMarks).toHaveBeenLastCalledWith({ lang: 'ko-KR' })
    expect(api.setElementFont).not.toHaveBeenCalled()
    collapsed.mockRestore()
  })

  it('applies to the selected shapes in one operation', () => {
    const ctx = makeCtx([textNode('a', [run('x')]), textNode('b', [run('y')])])
    applyFontPatch(ctx, { cap: 'all', letterSpacingPt: -1 })
    expect(api.setElementFont).toHaveBeenLastCalledWith(
      expect.objectContaining({ cap: 'all', letterSpacingPt: -1 }),
    )
    api.setElementFont.mockClear()
    applyFontPatch(ctx, {})
    expect(api.setElementFont).not.toHaveBeenCalled()
    applyFontPatch(ctx, {
      family: 'Arial',
      sizePt: 24,
      bold: true,
      strike: false,
      color: '#FF0000',
    })
    expect(api.setElementFont).toHaveBeenCalledTimes(1)
    expect(api.setElementFont).toHaveBeenCalledWith({
      slideIndex: 2,
      sourceIds: ['a', 'b'],
      fontFamily: 'Arial',
      fontSizePt: 24,
      bold: true,
      strike: false,
      color: '#FF0000',
    })
    applyFontPatch(ctx, {
      underline: true,
      underlineStyle: 'wavy',
      underlineColor: '',
      strike: true,
      strikeStyle: 'dblStrike',
      baselinePct: -25,
      asianFamily: 'SimSun',
    })
    expect(api.setElementFont).toHaveBeenLastCalledWith({
      slideIndex: 2,
      sourceIds: ['a', 'b'],
      underline: true,
      underlineStyle: 'wavy',
      underlineColor: null,
      strike: true,
      strikeStyle: 'dblStrike',
      baselinePct: -25,
      eaFontFamily: 'SimSun',
    })
  })

  it('applies a theme colour as the ribbon does: linked to the theme', () => {
    const patch = { color: '#ABCDEF', colorScheme: { scheme: 'accent1' } }
    applyFontPatch(makeCtx([textNode('a', [run('x')])]), patch)
    expect(api.setElementFont).toHaveBeenLastCalledWith({
      slideIndex: 2,
      sourceIds: ['a'],
      colorScheme: { scheme: 'accent1' },
    })
    const exec = vi.fn(() => true)
    Object.assign(document, { queryCommandState: () => false, execCommand: exec })
    applyFontPatch(makeCtx([textNode('a', [run('x')])], { editing: { sourceId: 'a' } }), patch)
    expect(exec).toHaveBeenLastCalledWith('foreColor', false, '#ABCDEF')
    expect(overlay.markSelectionColorScheme).toHaveBeenCalledWith('#ABCDEF', { scheme: 'accent1' })
  })

  it('applies to the saved text selection while a text edit is open', () => {
    const state: Record<string, boolean> = { bold: true, italic: false, superscript: false }
    const exec = vi.fn()
    Object.assign(document, {
      queryCommandState: (cmd: string) => !!state[cmd],
      execCommand: exec,
    })
    const ctx = makeCtx([textNode('a', [run('x')])], { editing: { sourceId: 'a' } })
    applyFontPatch(ctx, { family: 'Arial', sizePt: 20, bold: true, italic: true })
    expect(overlay.restoreEditSelection).toHaveBeenCalledTimes(1)
    expect(overlay.applySelectionFontFamily).toHaveBeenCalledWith('Arial')
    expect(overlay.setSelectionFontSizePt).toHaveBeenCalledWith(20)
    // bold is already on: only the states that differ are toggled
    expect(exec.mock.calls.map((c) => c[0])).toEqual(['italic'])
    expect(overlay.applySelectionRunMarks).not.toHaveBeenCalled()
    expect(api.setElementFont).not.toHaveBeenCalled()
  })

  it('hands the selection the marks the editor carries per run, with the edit left open', () => {
    const state: Record<string, boolean> = { underline: true }
    const exec = vi.fn((cmd: string) => {
      state[cmd] = !state[cmd]
      return true
    })
    Object.assign(document, {
      queryCommandState: (cmd: string) => !!state[cmd],
      execCommand: exec,
    })
    const ctx = makeCtx([textNode('a', [run('x')])], { editing: { sourceId: 'a' } })
    applyFontPatch(ctx, {
      cap: 'small',
      letterSpacingPt: 1.5,
      underline: true,
      underlineStyle: 'wavy',
      underlineColor: '#FF0000',
      strike: true,
      strikeStyle: 'dblStrike',
      baselinePct: 30,
      asianFamily: 'SimSun',
    })
    // the lines the selection had come off first: underline was on, strike and script were off
    expect(exec.mock.calls.map((c) => c[0])).toEqual([
      'underline',
      'strikeThrough',
      'strikeThrough',
      'superscript',
      'superscript',
    ])
    expect(overlay.applySelectionRunMarks).toHaveBeenCalledWith({
      cap: 'small',
      letterSpacingPt: 1.5,
      underlineStyle: 'wavy',
      underlineColor: '#FF0000',
      strikeStyle: 'dblStrike',
      baselinePct: 30,
      eaFont: 'SimSun',
    })
    expect(api.setElementFont).not.toHaveBeenCalled()
  })
})

describe('OK with nothing changed while typing', () => {
  beforeEach(() => {
    vi.clearAllMocks()
    ;(window as unknown as { slidesApi: typeof api }).slidesApi = api
  })

  it('still puts the text selection back, and changes nothing', () => {
    const ctx = makeCtx([textNode('a', [run('x')])], { editing: { sourceId: 'a' } })
    applyFontPatch(ctx, {})
    applyParagraphPatch(ctx, {})
    expect(overlay.restoreEditSelection).toHaveBeenCalledTimes(2)
    expect(overlay.applySelectionFontFamily).not.toHaveBeenCalled()
    expect(styleActions.onAlign).not.toHaveBeenCalled()
    expect(styleActions.onParagraphFormat).not.toHaveBeenCalled()
    expect(api.setElementFont).not.toHaveBeenCalled()
    expect(api.setElementParagraphFormat).not.toHaveBeenCalled()
  })
})

describe('Format > Paragraph', () => {
  beforeEach(() => {
    vi.clearAllMocks()
    ;(window as unknown as { slidesApi: typeof api }).slidesApi = api
  })

  it('patches only what was changed, with line spacing as a percentage', () => {
    expect(paragraphDialogPatch(PARA, PARA)).toEqual({})
    expect(
      paragraphDialogPatch(PARA, { ...PARA, align: 'center', before: '6', after: '12' }),
    ).toEqual({ align: 'center', spaceBeforePt: 6, spaceAfterPt: 12 })
    expect(paragraphDialogPatch(PARA, { ...PARA, line: 'onePointFive' })).toEqual({
      lineSpacingPct: 150,
    })
    expect(paragraphDialogPatch(PARA, { ...PARA, line: 'multiple', at: '1.15' })).toEqual({
      lineSpacingPct: 115,
    })
    expect(paragraphDialogPatch(PARA, { ...PARA, line: 'multiple', at: '' })).toEqual({})
    expect(paragraphDialogPatch(PARA, { ...PARA, before: '-3' })).toEqual({})
  })

  it('sets an exact line spacing in points', () => {
    expect(paragraphDialogPatch(PARA, { ...PARA, line: 'exactly', at: '18' })).toEqual({
      lineSpacingPt: 18,
    })
    expect(paragraphDialogPatch(PARA, { ...PARA, line: 'exactly', at: '' })).toEqual({})
    const exact: ParagraphDialogValues = { ...PARA, line: 'exactly', at: '18' }
    expect(paragraphDialogPatch(exact, exact)).toEqual({})
    expect(paragraphDialogPatch(exact, { ...exact, at: '20' })).toEqual({ lineSpacingPt: 20 })
    expect(paragraphDialogPatch(exact, { ...exact, line: 'single' })).toEqual({
      lineSpacingPct: 100,
    })
  })

  it('never carries the At number across Multiple and Exactly, whose units differ', () => {
    const multiple: ParagraphDialogValues = { ...PARA, line: 'multiple', at: '1.15' }
    expect(lineAtFor('exactly', multiple)).toBe('12')
    expect(lineAtFor('multiple', multiple)).toBe('1.15')
    expect(lineAtFor('double', multiple)).toBe('')
    const exact: ParagraphDialogValues = { ...PARA, line: 'exactly', at: '18' }
    expect(lineAtFor('multiple', exact)).toBe('3')
    expect(lineAtFor('exactly', exact)).toBe('18')
    // what the dialog then sends: the new kind with its own number
    expect(
      paragraphDialogPatch(multiple, {
        ...multiple,
        line: 'exactly',
        at: lineAtFor('exactly', multiple),
      }),
    ).toEqual({ lineSpacingPt: 12 })
    expect(
      paragraphDialogPatch(exact, { ...exact, line: 'multiple', at: lineAtFor('multiple', exact) }),
    ).toEqual({ lineSpacingPct: 300 })
  })

  it('an indentation entry that cannot be read is invalid, not skipped', () => {
    const parse = (text: string) => (/^\d+$/.test(text) ? Number(text) : null)
    expect(lengthEntry('100', '100', 100, parse)).toBe(100)
    expect(lengthEntry('250', '100', 100, parse)).toBe(250)
    expect(lengthEntry('abc', '100', 100, parse)).toBeNaN()
    expect(lengthEntry('', '100', 100, parse)).toBeNaN()
    // a mixed field left blank stays "unknown"; garbage typed into it is still invalid
    expect(lengthEntry('', '', null, parse)).toBeNull()
    expect(lengthEntry('abc', '', null, parse)).toBeNaN()
  })

  it('turns the three indentation fields into the left indent and first-line indent', () => {
    expect(indentToFile(457200, 'none', 0)).toEqual({ marLEmu: 457200, indentEmu: 0 })
    expect(indentToFile(457200, 'firstLine', 228600)).toEqual({
      marLEmu: 457200,
      indentEmu: 228600,
    })
    expect(indentToFile(457200, 'hanging', 228600)).toEqual({ marLEmu: 685800, indentEmu: -228600 })
    for (const [marL, indent] of [
      [0, 0],
      [457200, 228600],
      [685800, -228600],
    ] as const) {
      const v = indentFromFile(marL, indent)
      expect(indentToFile(v.beforeTextEmu, v.special, v.byEmu)).toEqual({
        marLEmu: marL,
        indentEmu: indent,
      })
    }
    expect(paragraphDialogPatch(PARA, { ...PARA, special: 'hanging', byEmu: 228600 })).toEqual({
      marLEmu: 228600,
      indentEmu: -228600,
    })
    expect(paragraphDialogPatch(PARA, { ...PARA, beforeTextEmu: 914400 })).toEqual({
      marLEmu: 914400,
      indentEmu: 0,
    })
    // a mixed selection: nothing is written until all three fields are known
    const mixed: ParagraphDialogValues = { ...PARA, beforeTextEmu: null, special: '', byEmu: null }
    expect(paragraphDialogPatch(mixed, { ...mixed, special: 'hanging', byEmu: 228600 })).toEqual({})
    expect(
      paragraphDialogPatch(mixed, { ...mixed, beforeTextEmu: 0, special: 'firstLine', byEmu: 100 }),
    ).toEqual({ marLEmu: 0, indentEmu: 100 })
  })

  it('opens with the values the paragraphs share, and blanks where they differ', () => {
    expect(paragraphValuesOf([], 'left')).toMatchObject({ beforeTextEmu: null, special: '' })
    expect(
      paragraphValuesOf(
        [para({ marLEmu: 685800, indentEmu: -228600, spaceBeforePt: 6, lineExactPt: 18 })].map(
          ({ lineSpacingPct: _pct, ...p }) => p,
        ) as never,
        'center',
      ),
    ).toEqual({
      align: 'center',
      beforeTextEmu: 457200,
      special: 'hanging',
      byEmu: 228600,
      before: '6',
      after: '0',
      line: 'exactly',
      at: '18',
    })
    expect(
      paragraphValuesOf(
        [para({ lineSpacingPct: 115 }), para({ lineSpacingPct: 115, spaceAfterPt: 12 })] as never,
        '',
      ),
    ).toMatchObject({
      special: 'none',
      byEmu: 0,
      before: '0',
      after: '',
      line: 'multiple',
      at: '1.15',
    })
    expect(
      paragraphValuesOf([para({ lineSpacingPct: 150 }), para({ indentEmu: 100 })] as never, ''),
    ).toMatchObject({ special: '', byEmu: null, line: '' })
  })

  it('applies to the selected shapes in one operation', () => {
    const ctx = makeCtx([textNode('a', [run('x')])])
    applyParagraphPatch(ctx, { align: 'right', spaceAfterPt: 12, lineSpacingPct: 200 })
    expect(api.setElementParagraphFormat).toHaveBeenCalledTimes(1)
    expect(api.setElementParagraphFormat).toHaveBeenCalledWith({
      slideIndex: 2,
      sourceIds: ['a'],
      align: 'right',
      spaceAfterPt: 12,
      lineSpacingPct: 200,
    })
  })

  it('applies to the paragraphs of the saved selection while a text edit is open', () => {
    const ctx = makeCtx([textNode('a', [run('x')])], { editing: { sourceId: 'a' } })
    applyParagraphPatch(ctx, { align: 'center', spaceBeforePt: 6 })
    expect(overlay.restoreEditSelection).toHaveBeenCalledTimes(1)
    expect(styleActions.onAlign).toHaveBeenCalledWith(ctx, 'center')
    expect(styleActions.onParagraphFormat).toHaveBeenCalledWith(ctx, { spaceBeforePt: 6 })
    expect(api.setElementParagraphFormat).not.toHaveBeenCalled()
  })
})

describe('Format > Columns', () => {
  beforeEach(() => {
    vi.clearAllMocks()
    ;(window as unknown as { slidesApi: typeof api }).slidesApi = api
  })

  it('acts on the text shapes of the selection, or on the one being typed in', () => {
    const a = textNode('a', [run('x')])
    const pic = { sourceId: 'p', type: 'picture' }
    const ids = (ctx: ActionCtx) => columnTargets(ctx).map((t) => t.sourceId)
    expect(ids(makeCtx([a, pic]))).toEqual(['a'])
    expect(ids(makeCtx([pic]))).toEqual([])
    expect(ids(makeCtx([a, pic], { selectedIds: [], editing: { sourceId: 'a' } }))).toEqual(['a'])
  })

  it('reaches a shape inside a group, naming the group to the operation', async () => {
    const child = textNode('c', [run('x')])
    const inGroup = { findNodeCtx: () => ({ node: child, groupId: 'g1' }) }
    expect(columnTargets(makeCtx([child], inGroup))).toEqual([
      { sourceId: 'c', groupId: 'g1', now: { count: 1, gapEmu: 0 } },
    ])
    applyColumns(() => makeCtx([child], inGroup), { count: 2 })
    await vi.waitFor(() => expect(api.setTextBodyProps).toHaveBeenCalledTimes(1))
    expect(api.setTextBodyProps).toHaveBeenCalledWith({
      slideIndex: 2,
      sourceId: 'c',
      targets: [{ sourceId: 'c', groupId: 'g1' }],
      props: { numCol: 2 },
    })
  })

  it('reaches every text member of a selected group, through the groups inside it, in one call', async () => {
    const deep = textNode('deep', [run('x')])
    const done = textNode('done', [run('y')], { columns: { count: 2, gapEmu: 0 } })
    const group = {
      sourceId: 'g1',
      type: 'group',
      children: [done, { sourceId: 'g2', type: 'group', children: [deep] }],
    }
    applyColumns(() => makeCtx([group]), { count: 2 })
    await vi.waitFor(() => expect(api.setTextBodyProps).toHaveBeenCalledTimes(1))
    expect(api.setTextBodyProps).toHaveBeenCalledWith({
      slideIndex: 2,
      sourceId: 'deep',
      targets: [{ sourceId: 'deep', groupId: 'g1' }],
      props: { numCol: 2 },
    })
  })

  it('does nothing when the columns asked for are the ones the text has', async () => {
    const one = textNode('a', [run('x')])
    const two = textNode('b', [run('y')], { columns: { count: 2, gapEmu: 182880 } })
    applyColumns(() => makeCtx([one]), { count: 1, gapEmu: 0 })
    // a gap means nothing for a single column
    applyColumns(() => makeCtx([one]), { count: 1, gapEmu: 91440 })
    applyColumns(() => makeCtx([two]), { count: 2, gapEmu: 182880 })
    applyColumns(() => makeCtx([two]), { count: 2 })
    expect(activeEdit.flushActiveEdit).not.toHaveBeenCalled()
    expect(api.setTextBodyProps).not.toHaveBeenCalled()

    // only the shape that differs is written
    applyColumns(() => makeCtx([one, two]), { count: 2 })
    await vi.waitFor(() => expect(api.setTextBodyProps).toHaveBeenCalledTimes(1))
    expect(api.setTextBodyProps).toHaveBeenCalledWith({
      slideIndex: 2,
      sourceId: 'a',
      targets: [{ sourceId: 'a' }],
      props: { numCol: 2 },
    })
  })

  it('opens with the columns the text has', () => {
    const two = textNode('a', [run('x')], { columns: { count: 2, gapEmu: 182880 } })
    expect(readColumns(makeCtx([two]))).toEqual({ count: 2, gapEmu: 182880 })
    expect(readColumns(makeCtx([textNode('b', [run('y')])]))).toEqual({ count: 1, gapEmu: 0 })
  })

  it('commits text being typed, then writes the count and the gap to every target at once', async () => {
    const ctx = makeCtx([textNode('a', [run('x')]), textNode('b', [run('y')])])
    applyColumns(() => ctx, { count: 3, gapEmu: 91440 })
    expect(activeEdit.flushActiveEdit).toHaveBeenCalledWith(ctx)
    expect(api.setTextBodyProps).not.toHaveBeenCalled()
    // one call, so one undo step for the whole selection
    await vi.waitFor(() => expect(api.setTextBodyProps).toHaveBeenCalledTimes(1))
    expect(api.setTextBodyProps).toHaveBeenCalledWith({
      slideIndex: 2,
      sourceId: 'a',
      targets: [{ sourceId: 'a' }, { sourceId: 'b' }],
      props: { numCol: 3, spcCol: 91440 },
    })
    expect(ctx.applySlide).toHaveBeenCalledWith(2, { page: 1 })
  })
})

describe('the dialogs on screen', () => {
  let root: Root | null = null
  let host: HTMLElement
  const show = (element: ReactElement) => {
    host = document.createElement('div')
    document.body.appendChild(host)
    root = createRoot(host)
    act(() => root!.render(element))
  }
  afterEach(() => {
    act(() => root?.unmount())
    root = null
    host.remove()
  })
  const named = <T extends HTMLElement>(tag: string, key: StringKey) =>
    [...host.querySelectorAll<T>(tag)].find(
      (el) => el.getAttribute('aria-label') === fieldLabel(t(key)),
    )!
  const button = (key: StringKey) => named<HTMLButtonElement>('button', key)
  const field = (key: StringKey) => named<HTMLInputElement>('input', key)
  const click = (el: HTMLElement) => act(() => el.click())
  const ok = () => click(host.querySelector<HTMLElement>('.modal-actions .primary')!)
  const press = (el: HTMLElement, key: string) =>
    act(() => {
      el.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }))
    })
  const auto = () => host.querySelector<HTMLButtonElement>('.gcp-auto')!

  const openFont = (over: Partial<FontDialogValues> = {}) => {
    const onApply = vi.fn()
    show(createElement(FontDialog, { initial: { ...FONT, ...over }, onApply, onClose: () => {} }))
    return onApply
  }

  it('Font: colours left alone stay as they are, mixed ones blank', () => {
    const onApply = openFont({ color: null, underlineStyle: 'sng', underlineColor: null })
    expect(button('ribbonTdFontColor').textContent).toBe('')
    expect(button('ribbonTdUnderlineColor').textContent).toBe('')
    expect(button('ribbonTdUnderlineColor').dataset.value).toBe('')
    ok()
    expect(onApply).toHaveBeenCalledWith({})
  })

  it('Font: an underline takes its own colour or the automatic one, and none without a line', () => {
    const onApply = openFont({ underlineStyle: 'wavy', underlineColor: '#00aa00' })
    expect(button('ribbonTdUnderlineColor').dataset.value).toBe('00AA00')
    click(button('ribbonTdUnderlineColor'))
    click(auto())
    expect(button('ribbonTdUnderlineColor').textContent).toBe(t('ribbonTdAutomatic'))
    ok()
    expect(onApply).toHaveBeenCalledWith({
      underline: true,
      underlineStyle: 'wavy',
      underlineColor: '',
    })
    act(() => root?.unmount())
    host.remove()

    openFont()
    expect(button('ribbonTdUnderlineColor').disabled).toBe(true)
    click(button('ribbonTdFontColor'))
    // the text colour has no automatic choice
    expect(auto()).toBeNull()
  })

  it('Font: a theme colour keeps its link, a standard one after it has none', () => {
    const onApply = vi.fn()
    const theme = { scheme: 'accent1', lumMod: 75000 }
    show(
      createElement(
        ColorPickerThemeContext.Provider,
        { value: [[{ hex: '#ABCDEF', ...theme }]] },
        createElement(FontDialog, { initial: FONT, onApply, onClose: () => {} }),
      ),
    )
    const swatch = (pos: string) => {
      click(button('ribbonTdFontColor'))
      click(host.querySelector<HTMLElement>(`[data-pos="${pos}"]`)!)
    }
    swatch('0-0')
    ok()
    expect(onApply).toHaveBeenLastCalledWith({ color: '#ABCDEF', colorScheme: theme })
    swatch('1-0')
    ok()
    expect(Object.keys(onApply.mock.lastCall![0])).toEqual(['color'])
  })

  it('Font: the arrows step the typed number, Enter is OK', () => {
    const onApply = openFont({ size: '18.5' })
    press(field('ribbonTdSize'), 'ArrowUp')
    expect(field('ribbonTdSize').value).toBe('19')
    press(field('ribbonTdOffset'), 'ArrowDown')
    expect(field('ribbonTdOffset').value).toBe('-1%')
    press(field('ribbonTdSize'), 'Enter')
    expect(onApply).toHaveBeenCalledWith({ sizePt: 19, baselinePct: -1 })
  })

  it('Paragraph: a list shows blank where the paragraphs differ, a length steps in the unit shown', () => {
    const onApply = vi.fn()
    const initial: ParagraphDialogValues = { ...PARA, align: '', before: '6' }
    show(createElement(ParagraphDialog, { initial, onApply, onClose: () => {} }))
    expect(button('ribbonTdAlignment').textContent).toBe('')
    const opened = field('ribbonTdBeforeText').value
    press(field('ribbonTdBeforeText'), 'ArrowUp')
    expect(parseFloat(field('ribbonTdBeforeText').value)).toBeGreaterThan(parseFloat(opened))
    press(field('ribbonTdBeforeText'), 'ArrowDown')
    expect(field('ribbonTdBeforeText').value).toBe(opened)
    press(field('ribbonTdBefore'), 'ArrowUp')
    ok()
    expect(onApply).toHaveBeenCalledWith({ spaceBeforePt: 12 })
  })

  it('Columns: a gap left alone is not applied, nor rounded to what the field shows', () => {
    const onApply = vi.fn()
    show(
      createElement(ColumnsDialog, {
        initial: { count: 2, gapEmu: 100001 },
        onApply,
        onClose: () => {},
      }),
    )
    ok()
    expect(onApply).toHaveBeenLastCalledWith({ count: 2 })
    press(field('ribbonTdColSpacing'), 'ArrowUp')
    ok()
    expect(onApply.mock.lastCall![0].gapEmu).toBeGreaterThan(100001)
  })

  it('Columns: the arrows count columns and widen the gap', () => {
    const onApply = vi.fn()
    show(
      createElement(ColumnsDialog, {
        initial: { count: 1, gapEmu: 0 },
        onApply,
        onClose: () => {},
      }),
    )
    const count = host.querySelector<HTMLInputElement>('input[type="number"]')!
    press(count, 'ArrowUp')
    expect(count.value).toBe('2')
    press(field('ribbonTdColSpacing'), 'ArrowUp')
    press(count, 'Enter')
    expect(onApply).toHaveBeenCalledTimes(1)
    const cols = onApply.mock.calls[0]![0] as { count: number; gapEmu: number }
    expect(cols.count).toBe(2)
    expect(cols.gapEmu).toBeGreaterThan(0)
  })
})
