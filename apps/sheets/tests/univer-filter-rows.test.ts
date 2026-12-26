import { readFileSync } from 'node:fs'
import { createRequire } from 'node:module'
import { dirname, join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { sortFilteredRowsOnDemand } from '../src/build/univer-filter-rows'

const REMOVE = 'sheet.mutation.remove-rows'
const INSERT = 'sheet.mutation.insert-row'
const SET_VALUES = 'sheet.mutation.set-range-values'

class CountedRows extends Set<number> {
  walks = 0;
  override [Symbol.iterator](): SetIterator<number> {
    this.walks += 1
    return super[Symbol.iterator]()
  }
}

interface Model {
  filteredOutRows: Set<number>
}
type Listener = (command: { id: string; params?: unknown }, options?: unknown) => void

function upstreamSource(): string {
  const require = createRequire(import.meta.url)
  return readFileSync(
    join(dirname(require.resolve('@univerjs/sheets-filter')), '..', 'es', 'index.js'),
    'utf8',
  )
}

/** The controller's own command listener, lifted out of the package source. */
function listenerOf(source: string, model: Model): Listener {
  const start = source.indexOf('_commandExecutedListener() {')
  const end = source.indexOf('_getExtendRegion(unitId, subUnitId) {', start)
  expect(start).toBeGreaterThan(0)
  expect(end).toBeGreaterThan(start)
  let listener: Listener | undefined
  const controller = new Function(
    'RemoveRowMutation',
    'InsertRowMutation',
    'SetRangeValuesMutation',
    `return { ${source.slice(start, end)} }`,
  )({ id: REMOVE }, { id: INSERT }, { id: SET_VALUES }) as Record<string, unknown>
  Object.assign(controller, {
    disposeWithMe: (value: unknown) => value,
    _commandService: { onCommandExecuted: (callback: Listener) => (listener = callback) },
    _sheetsFilterService: { getFilterModel: () => model },
    _getExtendRegion: () => null,
  })
  ;(controller._commandExecutedListener as () => void)()
  return listener!
}

const target = { unitId: 'book', subUnitId: 'sheet' }
const rowRange = (startRow: number, endRow: number) => ({
  ...target,
  range: { startRow, endRow, startColumn: 0, endColumn: 9 },
})

function patched(): string {
  const next = sortFilteredRowsOnDemand(upstreamSource())
  expect(next).not.toBeNull()
  return next!
}

describe('Univer filter listener', () => {
  it('leaves the filtered rows alone after a command that moves no rows', () => {
    const rows = new CountedRows([9, 3, 5])
    const listener = listenerOf(patched(), { filteredOutRows: rows })
    listener({ id: SET_VALUES, params: { ...target, cellValue: {} } })
    listener({ id: 'sheet.operation.set-selections', params: target })
    expect(rows.walks).toBe(0)

    const upstreamRows = new CountedRows([9, 3, 5])
    listenerOf(upstreamSource(), { filteredOutRows: upstreamRows })({
      id: SET_VALUES,
      params: { ...target, cellValue: {} },
    })
    expect(upstreamRows.walks).toBe(1)
  })

  it.each([
    ['inserted rows', INSERT, rowRange(4, 5), [3, 7, 11, 14]],
    ['removed rows', REMOVE, rowRange(4, 6), [3, 4, 7, 10]],
    ['rows removed below the filtered ones', REMOVE, rowRange(20, 22), [9, 3, 5, 12]],
  ])('shifts the filtered rows after %s as upstream does', (_name, id, params, expected) => {
    const before = [9, 3, 5, 12]
    const upstream: Model = { filteredOutRows: new Set(before) }
    const ours: Model = { filteredOutRows: new Set(before) }
    listenerOf(upstreamSource(), upstream)({ id, params })
    listenerOf(patched(), ours)({ id, params })
    expect([...ours.filteredOutRows]).toEqual(expected)
    expect([...upstream.filteredOutRows]).toEqual(expected)
  })

  it('reports a listener it does not recognise', () => {
    expect(
      sortFilteredRowsOnDemand('const filteredOutRows = [...filterModel.filteredOutRows];'),
    ).toBeNull()
  })
})
