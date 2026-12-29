/**
 * "Show values as" on row/column combinations with no numbers behind them.
 * Difference, % difference, % of and the running totals read such a cell as 0,
 * as LibreOffice's pivot tables do; a result that cannot be calculated stays
 * blank. Every case runs on both paths: the first build (buildPivotLayout) and
 * a refresh of the written pivot (growPivotDefinition + recomputePivotData).
 * Expected values are worked out by hand.
 */
import { describe, expect, it } from 'vitest'

import { growPivotDefinition, recomputePivotData } from '../src/domain/pivot-engine'
import { buildPivotLayout, type PivotLayoutSpec } from '../src/domain/pivot-layout'
import {
  showDataAsNeedsBaseField,
  type PivotAggregation,
  type PivotShowDataAs,
} from '../src/domain/pivot-value-modes'
import type { MutablePackage } from '../src/gateway/xlsx-drawing-add'
import { parsePivotDefinition } from '../src/gateway/xlsx-pivot'
import { applyPivotAdditions, type PivotAddition } from '../src/gateway/xlsx-pivot-add'

type Grid = readonly (readonly (string | number)[])[]
type Data = (number | null)[][]

// Revenue    2025    2026    total
// Acme      50000       -    50000
// Birch     20000   30000    50000
// Cedar         -    8000     8000
// total     70000   38000   108000
const CUSTOMERS: Grid = [
  ['Customer', 'Year', 'Revenue'],
  ['Acme', 'Y2025', 50000],
  ['Birch', 'Y2025', 20000],
  ['Birch', 'Y2026', 30000],
  ['Cedar', 'Y2026', 8000],
]

// Sales      Jan   Feb   Mar   total
// North      100     -    40     140
// South       10    20    30      60
// total      110    20    70     200
const MONTHS: Grid = [
  ['Region', 'Month', 'Sales'],
  ['North', 'Jan', 100],
  ['South', 'Jan', 10],
  ['South', 'Feb', 20],
  ['North', 'Mar', 40],
  ['South', 'Mar', 30],
]

const WORKBOOK =
  '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
  '<sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>'

/** Builds the pivot, writes it as OOXML, reads it back and refreshes it. */
async function bothPaths(
  grid: Grid,
  spec: PivotLayoutSpec,
): Promise<{ created: Data; refreshed: Data }> {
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
  const grown = growPivotDefinition(definition, grid).definition
  return {
    // One header row, and one label column per row field.
    created: layout.matrix.slice(1).map((row) => row.slice([spec.rowFields].flat().length)) as Data,
    refreshed: recomputePivotData(grown, grid).data.map((row) => [...row]),
  }
}

async function expectBoth(grid: Grid, spec: PivotLayoutSpec, expected: Data): Promise<void> {
  const { created, refreshed } = await bothPaths(grid, spec)
  expect(created, 'created').toEqual(expected)
  expect(refreshed, 'refreshed').toEqual(expected)
}

const byYear = (
  showDataAs: PivotShowDataAs,
  extra: Partial<PivotLayoutSpec['values'][number]> = {},
): PivotLayoutSpec => ({
  rowFields: ['Customer'],
  columnField: 'Year',
  values: [
    {
      field: 'Revenue',
      agg: 'sum',
      showDataAs,
      baseField: 'Year',
      baseItem: 'Y2025',
      ...extra,
    },
  ],
})

const byMonth = (showDataAs: PivotShowDataAs): PivotLayoutSpec => ({
  rowFields: ['Region'],
  columnField: 'Month',
  values: [
    {
      field: 'Sales',
      agg: 'sum',
      showDataAs,
      ...(showDataAsNeedsBaseField(showDataAs) ? { baseField: 'Month' } : {}),
    },
  ],
})

describe('compared with a base item', () => {
  it('difference: a lost customer is down by last year, a new one up by this year', async () => {
    await expectBoth(CUSTOMERS, byYear('difference'), [
      [null, -50000, null],
      [null, 10000, null],
      [null, 8000, null],
      [null, -32000, null],
    ])
  })

  it('% difference: -100% for a lost customer, blank for a new one', async () => {
    await expectBoth(CUSTOMERS, byYear('percentDiff'), [
      [null, -1, null],
      [null, 0.5, null],
      [null, null, null],
      [null, -32000 / 70000, null],
    ])
  })

  it('% of: 0% for a lost customer, blank for a new one', async () => {
    await expectBoth(CUSTOMERS, byYear('percentOf'), [
      [1, 0, null],
      [1, 1.5, null],
      [null, null, null],
      [1, 38000 / 70000, null],
    ])
  })

  it('works with the base field on the rows', async () => {
    const spec: PivotLayoutSpec = {
      ...byYear('difference'),
      rowFields: ['Year'],
      columnField: 'Customer',
    }
    // Columns: Acme, Birch, Cedar, total.
    await expectBoth(CUSTOMERS, spec, [
      [null, null, null, null],
      [-50000, 10000, 8000, -32000],
      [null, null, null, null],
    ])
  })

  it('shows 0 when neither year has a number', async () => {
    const grid: Grid = [...CUSTOMERS, ['Dune', 'Y2024', 500]]
    // Columns: 2025, 2026, 2024, total.
    await expectBoth(grid, byYear('difference'), [
      [null, -50000, -50000, null],
      [null, 10000, -20000, null],
      [null, 8000, 0, null],
      [null, 0, 500, null],
      [null, -32000, -69500, null],
    ])
  })

  it('treats cells that hold only text as empty', async () => {
    const grid: Grid = [...CUSTOMERS, ['Acme', 'Y2026', 'n/a']]
    const { created, refreshed } = await bothPaths(grid, byYear('difference'))
    expect([created[0], refreshed[0]]).toEqual([
      [null, -50000, null],
      [null, -50000, null],
    ])
  })

  it.each(['average', 'max', 'min', 'product'] satisfies PivotAggregation[])(
    '%s reads an empty cell as 0 too',
    async (agg) => {
      const { created, refreshed } = await bothPaths(CUSTOMERS, byYear('difference', { agg }))
      for (const data of [created, refreshed]) {
        expect(data.slice(0, 3)).toEqual([
          [null, -50000, null],
          [null, 10000, null],
          [null, 8000, null],
        ])
      }
    },
  )
})

describe('running totals', () => {
  it('carries the total across an empty month', async () => {
    await expectBoth(MONTHS, byMonth('runTotal'), [
      [100, 100, 140, null],
      [10, 30, 60, null],
      [110, 130, 200, null],
    ])
  })

  it('carries the % running total too', async () => {
    await expectBoth(MONTHS, byMonth('percentOfRunningTotal'), [
      [100 / 140, 100 / 140, 1, null],
      [10 / 60, 0.5, 1, null],
      [110 / 200, 130 / 200, 1, null],
    ])
  })

  it('starts at 0 when the first cell is empty', async () => {
    const { created, refreshed } = await bothPaths(CUSTOMERS, byYear('runTotal'))
    expect([created[2], refreshed[2]]).toEqual([
      [0, 8000, null],
      [0, 8000, null],
    ])
  })
})

describe('still blank', () => {
  it.each(['rankAscending', 'rankDescending'] satisfies PivotShowDataAs[])(
    '%s of an empty cell',
    async (mode) => {
      const { created, refreshed } = await bothPaths(MONTHS, byMonth(mode))
      const expected = mode === 'rankAscending' ? [2, null, 1, null] : [1, null, 2, null]
      expect([created[0], refreshed[0]]).toEqual([expected, expected])
    },
  )

  it.each([
    'percentOfTotal',
    'percentOfRow',
    'percentOfCol',
    'percentOfParentRow',
    'percentOfParentCol',
    'percentOfParent',
    'index',
  ] satisfies PivotShowDataAs[])('%s of an empty cell', async (mode) => {
    const { created, refreshed } = await bothPaths(MONTHS, byMonth(mode))
    expect([created[0]![1], refreshed[0]![1]]).toEqual([null, null])
  })

  it('a sample deviation of one value, which is not an empty cell', async () => {
    const grid: Grid = [
      ['Customer', 'Year', 'Revenue'],
      ['Acme', 'Y2025', 1],
      ['Acme', 'Y2025', 3],
      ['Acme', 'Y2026', 7],
      ['Birch', 'Y2025', 1],
      ['Birch', 'Y2025', 3],
      ['Cedar', 'Y2025', 5],
      ['Cedar', 'Y2026', 1],
      ['Cedar', 'Y2026', 3],
    ]
    // Sample variance of 1 and 3 is 2. Acme 2026 and Cedar 2025 hold one value
    // each (cannot be calculated); Birch 2026 holds none (0).
    const { created, refreshed } = await bothPaths(grid, byYear('difference', { agg: 'var' }))
    for (const data of [created, refreshed]) {
      expect(data.slice(0, 3)).toEqual([
        [null, null, null],
        [null, -2, null],
        [null, null, null],
      ])
    }
    const run = await bothPaths(grid, byYear('runTotal', { agg: 'var' }))
    for (const data of [run.created, run.refreshed]) {
      expect(data.slice(0, 3)).toEqual([
        [2, null, null],
        [2, 2, null],
        [null, 2, null],
      ])
    }
  })

  it('a calculated field that divides by 0', async () => {
    const grid: Grid = [
      ['Customer', 'Year', 'Revenue', 'Orders'],
      ['Acme', 'Y2025', 50, 5],
      ['Birch', 'Y2025', 20, 2],
      ['Birch', 'Y2026', 60, 3],
    ]
    const spec = byYear('difference', { field: 'PerOrder', formula: 'Revenue/Orders' })
    const { created, refreshed } = await bothPaths(grid, spec)
    // Birch: 60/3 - 20/2 = 10. Acme 2026 is 0/0.
    for (const data of [created, refreshed]) {
      expect(data.slice(0, 2)).toEqual([
        [null, null, null],
        [null, 10, null],
      ])
    }
  })

  it('every difference when a filter hides the base item', async () => {
    const spec: PivotLayoutSpec = {
      ...byYear('difference', { baseField: 'Customer', baseItem: 'Acme' }),
      // keeps Birch and Cedar
      filters: [{ kind: 'label', field: 'Customer', op: 'contains', value: 'r' }],
    }
    const { created, refreshed } = await bothPaths(CUSTOMERS, spec)
    for (const data of [created, refreshed]) {
      expect(data.flat().every((value) => value === null)).toBe(true)
    }
  })

  it('a comparison with a base item that has no row under the same outer item', async () => {
    const spec: PivotLayoutSpec = {
      rowFields: ['Customer', 'Year'],
      values: byYear('difference').values,
    }
    // Acme 2025, subtotal, Birch 2025, 2026, subtotal, Cedar 2026, subtotal, total.
    await expectBoth(CUSTOMERS, spec, [
      [null],
      [null],
      [null],
      [10000],
      [null],
      [null],
      [null],
      [null],
    ])
  })

  it('an empty cell of the plain sum', async () => {
    const spec: PivotLayoutSpec = {
      ...byYear('difference'),
      values: [{ field: 'Revenue', agg: 'sum' }],
    }
    await expectBoth(CUSTOMERS, spec, [
      [50000, null, 50000],
      [20000, 30000, 50000],
      [null, 8000, 8000],
      [70000, 38000, 108000],
    ])
  })
})
