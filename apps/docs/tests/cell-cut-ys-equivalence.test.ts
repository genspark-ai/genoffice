/**
 * cellCutYs runs once per table row on every pagination pass; its filters are
 * binary searches now. The cuts must be exactly those of the plain scans they
 * replaced (kept here as the reference), whatever the bands.
 */
import { describe, expect, it } from 'vitest'
import { cellCutYs } from '../src/renderer/pagination-lines'

function cluster(bands: Array<[number, number]>): Array<[number, number]> {
  const sorted = [...bands].sort((a, b) => a[0] - b[0])
  const lines: Array<[number, number]> = []
  for (const [top, bottom] of sorted) {
    const last = lines[lines.length - 1]
    const overlap = last ? last[1] - top : 0
    const minH = last ? Math.min(last[1] - last[0], bottom - top) : 0
    if (last && overlap > 1 && overlap > 0.4 * minH) last[1] = Math.max(last[1], bottom)
    else lines.push([top, bottom])
  }
  return lines
}

/** the scans cellCutYs used before (no forced cuts, no hyphens) */
function reference(
  cellBands: Array<Array<[number, number]>>,
  rowHeight: number,
  paraBands: Array<Array<[number, number]>>,
): number[] {
  const cellLines = cellBands.map(cluster)
  const paraLines = paraBands.map(cluster)
  const candidates: number[] = []
  for (const lines of cellLines)
    for (let i = 0; i + 1 < lines.length; i++) candidates.push((lines[i][1] + lines[i + 1][0]) / 2)
  candidates.sort((a, b) => a - b)
  const cuts: number[] = []
  for (const y of candidates) {
    if (y <= 2 || y >= rowHeight - 2) continue
    if (cellLines.some((lines) => lines.some(([t, b]) => y > t + 2 && y < b - 2))) continue
    if (
      paraLines.some((lines) => {
        const above = lines.filter(([, b]) => b <= y + 2).length
        const below = lines.filter(([t]) => t >= y - 2).length
        return above > 0 && below > 0 && (above < 2 || below < 2)
      })
    )
      continue
    if (cuts.length > 0 && y - cuts[cuts.length - 1] < 1) continue
    cuts.push(y)
  }
  return cuts.sort((a, b) => a - b).filter((y, i, all) => i === 0 || y - all[i - 1] >= 1)
}

/** deterministic pseudo-random numbers */
function rng(seed: number) {
  let s = seed
  return () => {
    s = (s * 1103515245 + 12345) % 2147483648
    return s / 2147483648
  }
}

describe('cellCutYs keeps the cuts of its former scans', () => {
  it('on 2000 random rows', () => {
    const r = rng(7)
    for (let n = 0; n < 2000; n++) {
      const cells = 1 + Math.floor(r() * 6)
      const cellBands: Array<Array<[number, number]>> = []
      const paraBands: Array<Array<[number, number]>> = []
      let rowHeight = 0
      for (let c = 0; c < cells; c++) {
        const bands: Array<[number, number]> = []
        let y = r() * 4
        const paras = 1 + Math.floor(r() * 4)
        for (let p = 0; p < paras; p++) {
          const para: Array<[number, number]> = []
          const lines = 1 + Math.floor(r() * 6)
          for (let l = 0; l < lines; l++) {
            const h = 8 + Math.round(r() * 16)
            // lines sit edge to edge, overlap a little or leave a gap
            const top = Math.round((y + (r() - 0.3) * 3) * 2) / 2
            bands.push([top, top + h])
            para.push([top, top + h])
            y = top + h
          }
          paraBands.push(para)
          y += Math.round(r() * 10)
        }
        cellBands.push(bands)
        rowHeight = Math.max(rowHeight, y + 2)
      }
      expect(cellCutYs(cellBands, rowHeight, paraBands)).toEqual(
        reference(cellBands, rowHeight, paraBands),
      )
    }
  })
})
