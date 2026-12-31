import { readFileSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { beforeAll, describe, expect, it } from 'vitest'
import { run, tempDir } from './helpers'
import { book } from './xlsx-helpers'

const PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==',
  'base64',
)

const parts = async (path: string): Promise<Map<string, string>> => {
  const zip = await JSZip.loadAsync(readFileSync(path))
  const files = Object.values(zip.files).filter((file) => !file.dir)
  return new Map(
    await Promise.all(files.map(async (f) => [f.name, await f.async('string')] as const)),
  )
}

/** Which picture (its `vm`) each cell of the first sheet holds, and any placeholder without one. */
const pictures = (sheet: string): Record<string, string> =>
  Object.fromEntries(
    [...sheet.matchAll(/<c r="([A-Z]+\d+)"([^>]*?)(?:\/>|>(.*?)<\/c>)/gs)]
      .filter(([, , , body]) => body?.includes('#VALUE!'))
      .map(([, address, attributes]) => [
        address!,
        / t="e" vm="(\d+)"/.exec(attributes!)?.[1] ?? 'lost',
      ]),
  )

describe('pictures in cells under genoffice sheet apply', () => {
  let list = ''
  let before: Map<string, string>

  beforeAll(async () => {
    const dir = tempDir()
    list = await book(dir, [
      ['Name', 'Photo', 'Price'],
      ['Lamp', '', 30],
      ['Chair', '', 20],
      ['Desk', '', 10],
    ])
    const png = join(dir, 'photo.png')
    writeFileSync(png, PNG)
    const withPictures = join(dir, 'list.xlsx')
    await apply(
      ['B2', 'B3', 'B4'].map((anchorCell) => ({
        op: 'add_image',
        path: png,
        anchorCell,
        placement: 'inCell',
      })),
      withPictures,
    )
    list = withPictures
    before = await parts(list)
    expect(pictures(before.get('xl/worksheets/sheet1.xml')!)).toEqual({ B2: '1', B3: '2', B4: '3' })
  })

  async function apply(ops: object[], out = join(tempDir(), 'out.xlsx')) {
    const file = join(tempDir(), 'ops.json')
    writeFileSync(file, JSON.stringify(ops))
    const result = await run(['sheet', 'apply', list, '--ops', file, '--out', out, '--json'])
    expect(result.code, result.stderr).toBe(0)
    return { files: await parts(out), output: JSON.stringify(result.json()) }
  }
  const after = async (...ops: object[]) =>
    pictures((await apply(ops)).files.get('xl/worksheets/sheet1.xml')!)

  it('sorts the pictures with their rows and touches nothing but the sheet', async () => {
    const { files } = await apply([
      { op: 'sort_range', range: 'A1:C4', byColumn: 'C', order: 'asc', hasHeader: true },
    ])
    const sheet = files.get('xl/worksheets/sheet1.xml')!
    expect(sheet.indexOf('Desk')).toBeLessThan(sheet.indexOf('Lamp'))
    expect(pictures(sheet)).toEqual({ B2: '3', B3: '2', B4: '1' })
    expect([...files].filter(([name, text]) => before.get(name) !== text).map(([n]) => n)).toEqual([
      'xl/worksheets/sheet1.xml',
    ])
  })

  it('moves, copies and fills a picture like any other content', async () => {
    expect(await after({ op: 'move_range', source: 'A2:C2', target: 'A8' })).toEqual({
      B3: '2',
      B4: '3',
      B8: '1',
    })
    expect(await after({ op: 'copy_range', source: 'B2:B2', target: 'E8' })).toEqual({
      B2: '1',
      B3: '2',
      B4: '3',
      E8: '1',
    })
    expect(await after({ op: 'fill_range', source: 'B4:B4', target: 'B5:B6' })).toEqual({
      B2: '1',
      B3: '2',
      B4: '3',
      B5: '3',
      B6: '3',
    })
  })

  it('keeps pictures out of find and replace, and still replaces and clears them', async () => {
    const all = { B2: '1', B3: '2', B4: '3' }
    for (const find of ['VALUE', '#VALUE!', '1']) {
      expect(await after({ op: 'find_replace', range: 'B1:B4', find, replace: 'x' })).toEqual(all)
    }
    expect(
      await after(
        { op: 'set_cell', address: 'B2', value: 'none', expectedValue: '#VALUE!' },
        { op: 'clear_range', range: 'B3:B3' },
      ),
    ).toEqual({ B4: '3' })
  })

  it('filters and orders by the placeholder a photo column shows', async () => {
    const copy = { op: 'copy_range', source: 'A2:C4', target: 'E2' }
    expect(await after({ ...copy, filterColumn: 'B', filterValues: ['#VALUE!'] })).toEqual({
      B2: '1',
      B3: '2',
      B4: '3',
      F2: '1',
      F3: '2',
      F4: '3',
    })
    const { files } = await apply([
      { op: 'sort_range', range: 'A1:C4', byColumn: 'B', order: 'desc', hasHeader: true },
    ])
    expect(files.get('xl/worksheets/sheet1.xml')).toBe(before.get('xl/worksheets/sheet1.xml'))
  })

  it('never takes text for a picture, icon fonts included', async () => {
    const icons = '\uf8e0\uf8e5\uf8e9'
    const { files } = await apply([{ op: 'set_cell', address: 'A2', value: icons }])
    expect(files.get('xl/worksheets/sheet1.xml')).toContain(`>${icons}</t>`)
  })

  it('shows the placeholder where a chart, a pivot or a table reads the cells', async () => {
    for (const op of [
      { op: 'add_chart', chartType: 'column', dataRange: 'B1:C4' },
      {
        op: 'add_pivot',
        sourceRange: 'A1:C4',
        targetCell: 'H2',
        rowFields: ['Photo'],
        values: [{ field: 'Price', agg: 'sum' }],
      },
      { op: 'add_table', range: 'A2:C4' },
    ]) {
      const { files, output } = await apply([op])
      expect([...files.values(), output].join('')).not.toMatch(/[\udc00-\udc0a]/)
    }
  })
})
