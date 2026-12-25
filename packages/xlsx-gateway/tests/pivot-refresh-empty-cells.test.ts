/**
 * Row/column combinations with no numbers behind them, on the refresh path
 * (growPivotDefinition + recomputePivotData). A refresh with no data change
 * must equal the grid baked when the pivot was created (buildPivotLayout).
 */
import { describe, expect, it } from 'vitest'

import {
  applyPivotSlicer,
  growPivotDefinition,
  recomputePivotData,
} from '../src/domain/pivot-engine'
import { buildPivotLayout, type PivotLayoutSpec } from '../src/domain/pivot-layout'
import {
  PIVOT_AGGREGATIONS,
  PIVOT_SHOW_DATA_AS,
  showDataAsNeedsBaseField,
  showDataAsNeedsBaseItem,
  type PivotAggregation,
  type PivotShowDataAs,
} from '../src/domain/pivot-value-modes'
import type { MutablePackage } from '../src/gateway/xlsx-drawing-add'
import { parsePivotDefinition, type PivotDefinition } from '../src/gateway/xlsx-pivot'
import { applyPivotAdditions, type PivotAddition } from '../src/gateway/xlsx-pivot-add'

type Cell = string | number
type Grid = readonly (readonly Cell[])[]

// North has no Q2 rows.
//          Q1    Q2   total
// East    100   -20      80
// North    50     -      50
// West     30    -5      25
// total   180   -25     155
const GRID: Grid = [
  ['Region', 'Quarter', 'Profit'],
  ['East', 'Q1', 100],
  ['East', 'Q2', -20],
  ['North', 'Q1', 50],
  ['West', 'Q1', 30],
  ['West', 'Q2', -5],
]

const WORKBOOK =
  '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
  '<sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>'

/** Creates the pivot, writes it as OOXML, and parses it back as a refresh would. */
async function createdPivot(
  grid: Grid,
  spec: PivotLayoutSpec,
): Promise<{ definition: PivotDefinition; baked: unknown[][] }> {
  const layout = buildPivotLayout(grid, spec)
  const files = new Map<string, string>([
    [
      '[Content_Types].xml',
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>',
    ],
    ['xl/workbook.xml', WORKBOOK],
    [
      'xl/_rels/workbook.xml.rels',
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
    ],
    ['xl/worksheets/sheet1.xml', '<worksheet><sheetData/></worksheet>'],
  ])
  const readText = async (path: string): Promise<string> => {
    const content = files.get(path)
    if (content === undefined) throw new Error(`missing part: ${path}`)
    return content
  }
  const pkg: MutablePackage = {
    paths: async () => [...files.keys()],
    has: async (path) => files.has(path),
    readText,
    write: (path, content) => void files.set(path, content),
    add: (path, content) => void files.set(path, content),
    addBinary: (path, bytes) => void files.set(path, new TextDecoder().decode(bytes)),
    remove: (path) => void files.delete(path),
  }
  const addition = {
    worksheetPath: 'xl/worksheets/sheet2.xml',
    sourceSheetName: 'Data',
    sourceArea: {
      startRow: 0,
      startColumn: 0,
      endRow: grid.length - 1,
      endColumn: grid[0]!.length - 1,
    },
    location: {
      startRow: 0,
      startColumn: 5,
      endRow: layout.height - 1,
      endColumn: 5 + layout.width - 1,
    },
    name: 'Pivot1',
    ...layout.definition,
  } as PivotAddition
  await applyPivotAdditions(pkg, [addition], WORKBOOK, new Set())
  const definition = parsePivotDefinition(
    await readText('xl/pivotTables/pivotTable1.xml'),
    await readText('xl/pivotCache/pivotCacheDefinition1.xml'),
  )
  expect(definition.unsupported).toEqual([])
  // One header row and one row-label column in every pivot of this file.
  return { definition, baked: layout.matrix.slice(1).map((row) => row.slice(1)) }
}

function refresh(definition: PivotDefinition, grid: Grid): (number | null)[][] {
  const grown = growPivotDefinition(definition, grid).definition
  return recomputePivotData(grown, grid).data.map((row) => [...row])
}

const byQuarter = (
  agg: PivotAggregation,
  extra: Partial<PivotLayoutSpec['values'][number]> = {},
): PivotLayoutSpec => ({
  rowFields: ['Region'],
  columnField: 'Quarter',
  values: [{ field: 'Profit', agg, ...extra }],
})

async function refreshed(spec: PivotLayoutSpec, grid: Grid = GRID): Promise<(number | null)[][]> {
  return refresh((await createdPivot(grid, spec)).definition, grid)
}

describe('refreshing a pivot with an empty combination', () => {
  it('leaves the sum blank instead of 0', async () => {
    expect(await refreshed(byQuarter('sum'))).toEqual([
      [100, -20, 80],
      [50, null, 50],
      [30, -5, 25],
      [180, -25, 155],
    ])
  })

  it('does not rank the empty cell', async () => {
    const spec = byQuarter('sum', { showDataAs: 'rankDescending', baseField: 'Region' })
    // Q2 holds two numbers: -5 is first, -20 second.
    expect(await refreshed(spec)).toEqual([
      [1, 2, 1],
      [2, null, 2],
      [3, 1, 3],
      [null, null, null],
    ])
  })

  it('shows no difference for the empty cell', async () => {
    const spec = byQuarter('sum', {
      showDataAs: 'difference',
      baseField: 'Quarter',
      baseItem: 'Q1',
    })
    expect(await refreshed(spec)).toEqual([
      [null, -120, null],
      [null, null, null],
      [null, -35, null],
      [null, -205, null],
    ])
  })

  it('shows no difference when the base cell is the empty one', async () => {
    const spec = byQuarter('sum', {
      showDataAs: 'difference',
      baseField: 'Region',
      baseItem: 'North',
    })
    expect(await refreshed(spec)).toEqual([
      [50, null, 30],
      [null, null, null],
      [-20, null, -25],
      [null, null, null],
    ])
  })

  it('still counts 0, as the first build does', async () => {
    for (const agg of ['count', 'countNums'] as const) {
      expect((await refreshed(byQuarter(agg)))[1]).toEqual([1, 0, 1])
    }
  })

  it('still reads an empty field as 0 inside a calculated field', async () => {
    const spec: PivotLayoutSpec = {
      rowFields: ['Region'],
      columnField: 'Quarter',
      values: [{ field: 'Adjusted', agg: 'sum', formula: 'Profit+10' }],
    }
    expect((await refreshed(spec))[1]).toEqual([60, 10, 60])
  })

  it('keeps a real total of 0', async () => {
    const grid: Grid = [...GRID, ['North', 'Q2', 7], ['North', 'Q2', -7]]
    expect((await refreshed(byQuarter('sum'), grid))[1]).toEqual([50, 0, 50])
  })

  it('leaves the sum blank when the rows hold only text', async () => {
    const grid: Grid = [...GRID, ['North', 'Q2', 'n/a']]
    expect((await refreshed(byQuarter('sum'), grid))[1]).toEqual([50, null, 50])
  })

  it('fills the cell once the source has a number for it', async () => {
    const { definition } = await createdPivot(GRID, byQuarter('sum'))
    const grid: Grid = [...GRID, ['North', 'Q2', 8]]
    expect(refresh(definition, grid)).toEqual([
      [100, -20, 80],
      [50, 8, 58],
      [30, -5, 25],
      [180, -17, 163],
    ])
  })

  it('does not let a region without rows take a Top 2 place', async () => {
    // Q2 only: West -5 and East -20 are the two regions with data.
    const { definition, baked } = await createdPivot(GRID, {
      rowFields: ['Region'],
      pageFields: [{ field: 'Quarter', item: 'Q2' }],
      values: [{ field: 'Profit', agg: 'sum' }],
      filters: [{ kind: 'value', field: 'Region', valueIndex: 0, op: 'top', count: 2 }],
    })
    expect(baked).toEqual([[-20], [-5], [-25]])
    expect(refresh(definition, GRID)).toEqual(baked)
  })

  it('leaves the empty combination blank after a slicer selection', async () => {
    const { definition } = await createdPivot(GRID, byQuarter('sum'))
    const north = definition.fields[0]!.sharedItems.indexOf('North')
    const west = definition.fields[0]!.sharedItems.indexOf('West')
    const sliced = applyPivotSlicer(definition, GRID, 0, [north, west])
    expect(recomputePivotData(sliced, GRID).data).toEqual([
      [50, null, 50],
      [30, -5, 25],
      [80, -5, 75],
    ])
  })
})

describe('a refresh with no data change equals the first build', () => {
  type Mode = { showDataAs?: PivotShowDataAs; baseField?: string; baseItem?: string }
  const modes: Mode[] = PIVOT_SHOW_DATA_AS.flatMap((showDataAs): Mode[] => {
    if (!showDataAsNeedsBaseField(showDataAs)) return [{ showDataAs }]
    if (!showDataAsNeedsBaseItem(showDataAs)) {
      return [
        { showDataAs, baseField: 'Region' },
        { showDataAs, baseField: 'Quarter' },
      ]
    }
    return [
      { showDataAs, baseField: 'Region', baseItem: 'North' },
      { showDataAs, baseField: 'Region', baseItem: 'East' },
      { showDataAs, baseField: 'Quarter', baseItem: 'Q1' },
      { showDataAs, baseField: 'Quarter', baseItem: 'Q2' },
    ]
  })

  for (const agg of PIVOT_AGGREGATIONS) {
    it(`${agg}, plain and in every "show values as" mode`, async () => {
      for (const mode of [{}, ...modes]) {
        const { definition, baked } = await createdPivot(GRID, byQuarter(agg, mode))
        expect(refresh(definition, GRID), JSON.stringify(mode)).toEqual(baked)
      }
    })
  }
})
