import { describe, expect, it } from 'vitest'
import { DEFAULT_VSDX_LIMITS, readVsdx, VsdxError } from '../src/index'
import { box, buildParts, buildVsdx, shape, zipParts } from './fixture'

async function codeOf(read: Promise<unknown>): Promise<string> {
  try {
    await read
  } catch (error) {
    if (error instanceof VsdxError) return error.code
    throw error
  }
  return 'resolved'
}

describe('pages', () => {
  it('lists foreground pages in order and exposes background pages', async () => {
    const doc = await readVsdx(
      await buildVsdx({
        pages: [
          { id: 0, name: 'Overview', backPage: 4, shapes: [box(1, 2, 9)] },
          { id: 4, name: 'Frame', background: true, shapes: [box(1, 4, 5, 8, 10)] },
          { id: 5, name: 'Detail', backPage: 77, cells: { PageWidth: 11, PageHeight: 8.5 } },
        ],
      }),
    )
    expect(doc.pages.map((p) => [p.id, p.name, p.width, p.height, p.backgroundPageId])).toEqual([
      ['0', 'Overview', 816, 1056, '4'],
      ['5', 'Detail', 1056, 816, null],
    ])
    expect(doc.backgrounds.map((p) => [p.id, p.name, p.shapes.length])).toEqual([['4', 'Frame', 1]])
  })

  it('finds parts through relationships, whatever they are called', async () => {
    const parts = buildParts({ pages: [{ shapes: [box(1, 2, 9)] }] })
    const move = (from: string, to: string): void => {
      parts[to] = parts[from]
      delete parts[from]
    }
    move('visio/pages/page1.xml', 'visio/pages/sheet-a.xml')
    move('visio/pages/_rels/page1.xml.rels', 'visio/pages/_rels/sheet-a.xml.rels')
    parts['visio/pages/_rels/pages.xml.rels'] = String(
      parts['visio/pages/_rels/pages.xml.rels'],
    ).replace('page1.xml', '/VISIO/pages/sheet-a.xml')
    const doc = await readVsdx(await zipParts(parts))
    expect(doc.pages[0].shapes).toHaveLength(1)
  })

  it('leaves out a page it cannot read and says so', async () => {
    const doc = await readVsdx(
      await buildVsdx({
        pages: [
          { name: 'Good', shapes: [box(1, 2, 9)] },
          {
            name: 'Bad',
            contents: '<!DOCTYPE x [<!ENTITY e "boom">]><PageContents>&e;</PageContents>',
          },
          { name: 'Gone' },
        ],
        omit: ['visio/pages/page3.xml'],
      }),
    )
    expect(doc.pages.map((p) => p.name)).toEqual(['Good'])
    expect(doc.warnings.map((w) => [w.code, w.page])).toEqual([
      ['page-unreadable', 'Bad'],
      ['page-unreadable', 'Gone'],
    ])
  })

  it('keeps reading when a master part is missing or broken', async () => {
    const doc = await readVsdx(
      await buildVsdx({
        masters: [{ id: 2, nameU: 'Process', shapes: [] }],
        pages: [{ shapes: [shape({ id: 1, attrs: { Master: 2 }, cells: { PinX: 1, PinY: 1 } })] }],
        replace: { 'visio/masters/master1.xml': '<MasterContents><Shapes><Shape' },
      }),
    )
    expect(doc.pages[0].shapes[0]).toMatchObject({ masterName: null, kind: 'unknown' })
    expect(doc.warnings.map((w) => w.code)).toEqual(['master-unreadable'])
  })
})

describe('rejections', () => {
  it('rejects bytes that are not a zip', async () => {
    expect(await codeOf(readVsdx(new Uint8Array()))).toBe('not-a-zip')
    expect(await codeOf(readVsdx(new TextEncoder().encode('<svg/> not a drawing')))).toBe(
      'not-a-zip',
    )
    const truncated = (await buildVsdx()).slice(0, 200)
    expect(await codeOf(readVsdx(truncated))).toBe('not-a-zip')
  })

  it('names the legacy binary format', async () => {
    const vsd = new Uint8Array(512)
    vsd.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])
    const read = readVsdx(vsd)
    await expect(read).rejects.toBeInstanceOf(VsdxError)
    await expect(read).rejects.toMatchObject({ code: 'legacy-binary', message: /\.vsd/ })
  })

  it('rejects other OOXML packages', async () => {
    const docx = await zipParts({
      '[Content_Types].xml': '<Types/>',
      '_rels/.rels':
        '<Relationships><Relationship Id="rId1" Target="word/document.xml" ' +
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"/></Relationships>',
      'word/document.xml': '<document/>',
    })
    expect(await codeOf(readVsdx(docx))).toBe('not-vsdx')
    expect(await codeOf(readVsdx(await zipParts({ 'readme.txt': 'hello' })))).toBe('not-vsdx')
  })

  it('reports missing document and pages parts', async () => {
    expect(await codeOf(readVsdx(await buildVsdx({ omit: ['visio/document.xml'] })))).toBe(
      'missing-part',
    )
    expect(await codeOf(readVsdx(await buildVsdx({ omit: ['visio/pages/pages.xml'] })))).toBe(
      'missing-part',
    )
    expect(
      await codeOf(readVsdx(await buildVsdx({ omit: ['visio/_rels/document.xml.rels'] }))),
    ).toBe('missing-part')
  })

  it('refuses a DOCTYPE in the document part', async () => {
    const hostile = await buildVsdx({
      replace: {
        'visio/document.xml':
          '<!DOCTYPE d [<!ENTITY a "aaaa"><!ENTITY b "&a;&a;&a;&a;">]><VisioDocument>&b;</VisioDocument>',
      },
    })
    expect(await codeOf(readVsdx(hostile))).toBe('invalid-xml')
  })

  it('stops a part that inflates past its declared size', async () => {
    const parts = buildParts({ pages: [{ shapes: [box(1, 2, 9)] }] })
    parts['visio/media/pad.bin'] = new Uint8Array(512 * 1024)
    const bomb = await zipParts(parts)
    const name = new TextEncoder().encode('visio/media/pad.bin')
    let central = -1
    for (let i = bomb.length - name.length; i >= 0 && central < 0; i--) {
      if (name.every((byte, k) => bomb[i + k] === byte)) central = i
    }
    new DataView(bomb.buffer, bomb.byteOffset).setUint32(central - 46 + 24, 300, true)
    const read = readVsdx(bomb)
    await expect(read).rejects.toMatchObject({ code: 'zip-rejected', message: /inflates past/ })
  })

  it('enforces the archive size limits', async () => {
    const drawing = await buildVsdx()
    expect(await codeOf(readVsdx(drawing, { limits: { maxZipTotalBytes: 100 } }))).toBe(
      'zip-rejected',
    )
    expect(await codeOf(readVsdx(drawing, { limits: { maxZipParts: 2 } }))).toBe('zip-rejected')
    expect(await codeOf(readVsdx(drawing, { limits: { maxXmlBytes: 50 } }))).toBe('zip-rejected')
  })
})

describe('caps', () => {
  it('keeps the board-sized shape limit by default', () => {
    expect(DEFAULT_VSDX_LIMITS.maxShapesPerPage).toBe(5000)
  })

  it('truncates pages, shapes, depth and text with warnings instead of throwing', async () => {
    const nest = (depth: number): string =>
      shape({
        id: depth,
        type: 'Group',
        cells: { PinX: 1, PinY: 1, Width: 2, Height: 2 },
        children: depth < 6 ? [nest(depth + 1)] : [],
      })
    const doc = await readVsdx(
      await buildVsdx({
        pages: [
          { name: 'Many', shapes: Array.from({ length: 8 }, (_, i) => box(i + 1, 1, 1)) },
          { name: 'Deep', shapes: [nest(1)] },
          { name: 'Wordy', shapes: [box(1, 1, 1, 1, 1, { text: 'x'.repeat(50) })] },
          { name: 'Dropped' },
        ],
      }),
      { limits: { maxPages: 3, maxShapesPerPage: 5, maxDepth: 2, maxTextLength: 10 } },
    )
    expect(doc.pages.map((p) => [p.name, p.shapes.length])).toEqual([
      ['Many', 5],
      ['Deep', 3],
      ['Wordy', 1],
    ])
    expect(doc.pages[2].shapes[0].text).toBe('x'.repeat(10))
    expect(doc.warnings.map((w) => [w.code, w.page])).toEqual([
      ['pages-truncated', undefined],
      ['shapes-truncated', 'Many'],
      ['depth-truncated', 'Deep'],
      ['text-truncated', 'Wordy'],
    ])
  })

  it('counts nested shapes against the page limit and renames duplicate ids', async () => {
    const group = shape({
      id: 1,
      type: 'Group',
      cells: { PinX: 1, PinY: 1, Width: 2, Height: 2 },
      children: [box(2, 1, 1), box(2, 1, 1), box(4, 1, 1)],
    })
    const doc = await readVsdx(await buildVsdx({ pages: [{ shapes: [group, box(5, 1, 1)] }] }), {
      limits: { maxShapesPerPage: 3 },
    })
    expect(doc.pages[0].shapes.map((s) => s.id)).toEqual(['1', '2', '2~2'])
    expect(doc.warnings.map((w) => w.code)).toEqual(['duplicate-shape-id', 'shapes-truncated'])
  })

  it('ignores nonsense limit overrides', async () => {
    const doc = await readVsdx(await buildVsdx({ pages: [{ shapes: [box(1, 2, 9)] }] }), {
      limits: { maxShapesPerPage: Number.NaN, maxPages: -1 },
    })
    expect(doc.pages[0].shapes).toHaveLength(1)
  })
})
