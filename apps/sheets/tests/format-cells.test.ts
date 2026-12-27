import { describe, expect, it } from 'vitest'

import { draftFromSelection, formatCellsCommands } from '../src/renderer/format-cells'

import type { SelectionFormat } from '../src/renderer/selection-format'

const SELECTION: SelectionFormat = {
  fontFamily: 'Calibri',
  fontSize: 14,
  bold: true,
  italic: false,
  underline: false,
  doubleUnderline: false,
  strike: false,
  vertAlign: null,
  wrap: false,
  horizontalAlignment: 'left',
  verticalAlignment: 'center',
  textRotation: 45,
  indent: 0,
  fontColor: '#C00000',
  fillColor: '#FFF2CC',
  numberFormat: '0.00%',
  link: null,
}

describe('draftFromSelection', () => {
  it('prefills every echoed setting', () => {
    expect(draftFromSelection(SELECTION)).toEqual({
      pattern: '0.00%',
      family: 'Calibri',
      size: '14',
      bold: 'on',
      italic: 'off',
      underline: 'off',
      strike: 'off',
      fontColor: '#c00000',
      border: '',
      borderColor: '#000000',
      borderStyle: 'thin',
      fill: '#fff2cc',
      noFill: false,
      mixedFill: false,
      hAlign: 'left',
      vAlign: 'middle',
      wrapText: 'off',
      rotation: '45',
      indent: '0',
      locked: '',
      hidden: '',
    })
  })

  it('shows what a cell without a format of its own has', () => {
    const draft = draftFromSelection({
      ...SELECTION,
      horizontalAlignment: null,
      verticalAlignment: null,
      textRotation: null,
      fontColor: null,
      fillColor: null,
      numberFormat: 'General',
      locked: true,
      hidden: false,
    })
    expect(draft).toMatchObject({
      pattern: 'General',
      hAlign: 'general',
      vAlign: 'bottom',
      rotation: '0',
      indent: '0',
      locked: 'on',
      hidden: 'off',
    })
    expect(formatCellsCommands(draft, draft)).toEqual([])
  })

  it('reads a mixed field as unchanged and keeps an angle no preset has', () => {
    const mixed = draftFromSelection({
      ...SELECTION,
      bold: undefined,
      fontFamily: undefined,
      fillColor: undefined,
      doubleUnderline: undefined,
      verticalAlignment: undefined,
      textRotation: 105,
    })
    expect(mixed).toMatchObject({
      bold: '',
      family: '',
      fill: '',
      mixedFill: true,
      underline: '',
      vAlign: '',
      rotation: '-15',
    })
    expect(formatCellsCommands(mixed, mixed)).toEqual([])
    expect(formatCellsCommands(mixed, { ...mixed, noFill: true })).toEqual(['fill:none'])
  })

  it('falls back to unchanged tri-states without a selection', () => {
    const draft = draftFromSelection(null)
    expect(draft.pattern).toBe('')
    expect(draft.bold).toBe('')
    expect(draft.fontColor).toBe('')
    expect(draft.fill).toBe('')
  })
})

describe('formatCellsCommands', () => {
  const initial = draftFromSelection(SELECTION)

  it('emits nothing when the draft is untouched', () => {
    expect(formatCellsCommands(initial, initial)).toEqual([])
  })

  it('emits only the changed settings', () => {
    const edited = { ...initial, pattern: '$#,##0.00', bold: 'off' as const, fill: '#00aa55' }
    expect(formatCellsCommands(initial, edited)).toEqual([
      'format:$#,##0.00',
      'bold:off',
      'fill:#00aa55',
    ])
  })

  it('re-picking the current values emits nothing', () => {
    const edited = { ...initial, family: 'Calibri', fontColor: '#c00000' }
    expect(formatCellsCommands(initial, edited)).toEqual([])
  })

  it('any border preset counts as a change and carries its color and line style', () => {
    const edited = { ...initial, border: 'all', borderColor: '#112233' }
    expect(formatCellsCommands(initial, edited)).toEqual(['border:all:#112233:thin'])
    const doubled = { ...initial, border: 'bottom', borderStyle: 'double' }
    expect(formatCellsCommands(initial, doubled)).toEqual(['border:bottom:#000000:double'])
  })

  it('no-fill clears only when the selection had a fill', () => {
    expect(formatCellsCommands(initial, { ...initial, noFill: true })).toEqual(['fill:none'])
    const unfilled = draftFromSelection({ ...SELECTION, fillColor: null })
    expect(formatCellsCommands(unfilled, { ...unfilled, noFill: true })).toEqual([])
  })

  it('explicit white on an unfilled selection emits a fill command', () => {
    const unfilled = draftFromSelection({ ...SELECTION, fillColor: null })
    expect(unfilled.fill).toBe('')
    expect(formatCellsCommands(unfilled, { ...unfilled, fill: '#ffffff' })).toEqual([
      'fill:#ffffff',
    ])
  })

  it('emits alignment, wrap, rotation, and indent changes', () => {
    const edited = {
      ...initial,
      hAlign: 'distributed',
      vAlign: 'top',
      wrapText: 'on' as const,
      rotation: 'vertical',
      indent: '2',
    }
    expect(formatCellsCommands(initial, edited)).toEqual([
      'align:distributed',
      'valign:top',
      'wrap:on',
      'rotate:vertical',
      'indent:2',
    ])
  })

  it('emits Center Across Selection and General as alignments of their own', () => {
    expect(formatCellsCommands(initial, { ...initial, hAlign: 'centerContinuous' })).toEqual([
      'align:centerContinuous',
    ])
    expect(formatCellsCommands(initial, { ...initial, hAlign: 'general' })).toEqual([
      'align:general',
    ])
  })

  it('opens on the alignment the cell has: center across, or General for none', () => {
    const across = draftFromSelection({ ...SELECTION, horizontalAlignment: 'centerContinuous' })
    expect(across.hAlign).toBe('centerContinuous')
    expect(formatCellsCommands(across, { ...across, hAlign: 'center' })).toEqual(['align:center'])
    const unset = draftFromSelection({ ...SELECTION, horizontalAlignment: null })
    expect(unset.hAlign).toBe('general')
    expect(formatCellsCommands(unset, unset)).toEqual([])
    expect(draftFromSelection(null).hAlign).toBe('')
  })

  it('re-picking the echoed alignment emits nothing', () => {
    const edited = { ...initial, hAlign: 'left', vAlign: 'middle', wrapText: 'off' as const }
    expect(formatCellsCommands(initial, edited)).toEqual([])
  })

  it('echoes an existing indent and clears it with an explicit 0', () => {
    const indented = draftFromSelection({ ...SELECTION, indent: 3 })
    expect(indented.indent).toBe('3')
    expect(formatCellsCommands(indented, indented)).toEqual([])
    expect(formatCellsCommands(indented, { ...indented, indent: '0' })).toEqual(['indent:0'])
  })

  it('combines protection flags into one command', () => {
    expect(formatCellsCommands(initial, { ...initial, locked: 'off' as const })).toEqual([
      'cellprot:locked-off:',
    ])
    expect(
      formatCellsCommands(initial, { ...initial, locked: 'off' as const, hidden: 'on' as const }),
    ).toEqual(['cellprot:locked-off:hidden-on'])
  })
})
