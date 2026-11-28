import { describe, expect, it } from 'vitest'

import { filterNavigation, nameTarget, navigationTree } from '../src/renderer/navigation-tree'

const area = (
  startRow: number,
  startColumn: number,
  endRow = startRow,
  endColumn = startColumn,
) => ({
  startRow,
  startColumn,
  endRow,
  endColumn,
})

describe('nameTarget', () => {
  it('reads a sheet range, quoted or not', () => {
    expect(nameTarget('Sheet1!$A$1:$B$5')).toEqual({ sheetName: 'Sheet1', area: area(0, 0, 4, 1) })
    expect(nameTarget("='Q1 ''Data'''!$C$3")).toEqual({ sheetName: "Q1 'Data'", area: area(2, 2) })
    expect(nameTarget('Kas!B10:A2')).toEqual({ sheetName: 'Kas', area: area(1, 0, 9, 1) })
  })

  it('has nowhere to go for constants, formulas, several areas and whole lines', () => {
    expect(nameTarget('0.11')).toBeNull()
    expect(nameTarget('SUM(Sheet1!A1:A3)')).toBeNull()
    expect(nameTarget('Sheet1!$A$1,Sheet1!$C$1')).toBeNull()
    expect(nameTarget('Sheet1!$A:$A')).toBeNull()
    expect(nameTarget('Sheet1!$1:$1')).toBeNull()
  })
})

describe('navigationTree', () => {
  const tree = navigationTree({
    sheets: [
      { id: 's1', name: 'Kas', hidden: false },
      { id: 's2', name: 'Rekap', hidden: true },
    ],
    tables: [
      { sheetId: 's1', name: 'TabelHonor', range: area(1, 0, 10, 3) },
      { sheetId: 's1', range: area(20, 0) },
    ],
    names: [
      { name: 'Saldo', formula: 'Kas!$D$3:$D$19' },
      { name: '_xlnm.Print_Area', formula: 'Kas!$A$1:$F$40' },
      { name: 'Pajak', formula: '0.11' },
      { name: 'Total', formula: "'rekap'!$B$2" },
    ],
    visuals: [
      { sheetId: 's1', kind: 'chart', chartTitle: 'Saldo per bulan', fromRow: 2, fromColumn: 7 },
      { sheetId: 's1', kind: 'image', fromRow: 0, fromColumn: 9 },
      { sheetId: 's1', kind: 'image', name: 'Logo', fromRow: 0, fromColumn: 10 },
      { sheetId: 's1', kind: 'slicer', name: 'Slicer 1', fromRow: 0, fromColumn: 0 },
    ],
  })

  it('keeps the sheets in workbook order, hidden ones marked', () => {
    expect(tree.map((sheet) => [sheet.name, sheet.hidden])).toEqual([
      ['Kas', false],
      ['Rekap', true],
    ])
  })

  it('lists tables, names, charts and pictures by kind, then name', () => {
    expect(tree[0]!.items.map((item) => `${item.kind}:${item.label || item.ordinal}`)).toEqual([
      'table:TabelHonor',
      'name:Saldo',
      'chart:Saldo per bulan',
      'picture:1',
      'picture:Logo',
    ])
    // a defined name finds its sheet case-blind, as Excel resolves it
    expect(tree[1]!.items).toEqual([{ kind: 'name', label: 'Total', area: area(1, 1) }])
  })

  it('goes to a drawing by the cell it sits on', () => {
    expect(tree[0]!.items.find((item) => item.kind === 'chart')?.area).toEqual(area(2, 7))
  })

  it('filters by sheet or item name', () => {
    expect(filterNavigation(tree, 'rek').map((sheet) => sheet.name)).toEqual(['Rekap'])
    const logo = filterNavigation(tree, 'logo')
    expect(logo.map((sheet) => sheet.items.map((item) => item.label))).toEqual([['Logo']])
    expect(filterNavigation(tree, 'zzz')).toEqual([])
    expect(filterNavigation(tree, '  ')).toHaveLength(2)
  })
})
