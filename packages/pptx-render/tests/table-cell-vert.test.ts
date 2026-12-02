import { describe, it, expect } from 'vitest'
import {
  addTable,
  createBlankPptx,
  editTableCellText,
  openPptx,
  setTableCellVert,
  type TableCellVert,
} from '@genoffice/pptx-engine'
import { buildRenderSlide } from '../src/index'
import type { TableRenderNode } from '../src/render-tree'

async function drawn(vert: TableCellVert | null, text = 'Quarter', align?: 'center' | 'right') {
  const opened = await openPptx(await createBlankPptx())
  const r = addTable(opened, 0, {
    rows: 1,
    cols: 2,
    offset: { x: 0, y: 0, cx: 1200000, cy: 400000 },
  })!
  for (const col of [0, 1])
    editTableCellText(r.slide, r.elementId, 0, col, [
      { runs: [{ text, fontSize: 14 }], ...(align ? { align } : {}) },
    ])
  if (vert) setTableCellVert(r.slide, r.elementId, [{ row: 0, col: 0 }], vert)
  const rs = buildRenderSlide(r.slide, opened.deck.size, { fitWidthPx: 1280 })
  return rs.nodes.find((n) => n.type === 'table') as TableRenderNode
}

describe('cell text direction in the drawn table', () => {
  it('turns every glyph of a rotated cell and leaves its neighbour alone', async () => {
    for (const [vert, flag] of [
      ['vert', 'rotate90'],
      ['vert270', 'rotate270'],
    ] as const) {
      const [turned, plain] = (await drawn(vert)).cells
      expect(turned!.text!.vert).toBe(vert)
      const runs = turned!.text!.lines.flatMap((l) => l.runs)
      expect(runs.length).toBeGreaterThan(0)
      expect(runs.every((run) => run[flag])).toBe(true)
      expect(plain!.text!.vert).toBeUndefined()
      expect(plain!.text!.lines.flatMap((l) => l.runs).some((run) => run.rotate90)).toBe(false)
    }
  })

  it('stacks the letters of a Stacked cell one under another', async () => {
    const [stacked] = (await drawn('wordArtVert', 'ABC')).cells
    const runs = stacked!.text!.lines.flatMap((l) => l.runs).filter((run) => run.text.trim())
    expect(runs.map((run) => run.text).join('')).toBe('ABC')
    expect(runs[1]!.baselineY).toBeGreaterThan(runs[0]!.baselineY)
    expect(runs[2]!.baselineY).toBeGreaterThan(runs[1]!.baselineY)
    expect(runs.some((run) => run.rotate90 || run.rotate270)).toBe(false)
  })

  it('grows the row to hold the turned or stacked text without wrapping it', async () => {
    const text = 'a longer heading'
    const flat = await drawn(null, text)
    for (const vert of ['vert', 'vert270', 'wordArtVert'] as const) {
      const cell = (await drawn(vert, text)).cells[0]!
      expect(cell.h).toBeGreaterThan(flat.cells[0]!.h)
      expect(cell.text!.lines).toHaveLength(1)
      const { contentHeight, insets } = cell.text!
      expect(contentHeight + insets.t + insets.b).toBeLessThanOrEqual(cell.h + 0.5)
    }
  })

  it('gives a centred or right-aligned vertical cell the same row as a left-aligned one', async () => {
    for (const vert of ['vert', 'vert270', 'wordArtVert'] as const) {
      const left = (await drawn(vert, 'Heading')).cells[0]!.h
      expect((await drawn(vert, 'Heading', 'center')).cells[0]!.h).toBeCloseTo(left, 3)
      expect((await drawn(vert, 'Heading', 'right')).cells[0]!.h).toBeCloseTo(left, 3)
    }
  })
})
