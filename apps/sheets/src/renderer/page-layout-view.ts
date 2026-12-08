/// View ▸ Page Layout: the sheet as the pages it prints on, laid out on the
/// screen the way Excel shows them. The pages are the print pipeline's own
/// (print-html), so what the view shows is what prints; this module holds the
/// plain arithmetic the view needs on top: where each page sits and what the
/// rulers along it read.

import type { MeasurementUnit } from '@genoffice/ui/measurement'

import type { PrintPage } from './print-paginate'

export interface PageCell {
  /// 1-based grid track of the page on screen
  readonly row: number
  readonly column: number
}

/**
 * Where each page sits on screen. Excel lays a sheet's pages out as the grid
 * they cut it into: pages of the same columns stack in a column, pages of the
 * same rows sit side by side. Several print areas follow one another
 * downwards.
 */
export function pageGrid(pages: readonly PrintPage[]): PageCell[] {
  const areas = [...new Set(pages.map((page) => page.area))].sort((a, b) => a - b)
  const rowOffset = new Map<number, number>()
  const rowStarts = new Map<number, number[]>()
  const columnStarts = new Map<number, number[]>()
  let offset = 0
  for (const area of areas) {
    const inArea = pages.filter((page) => page.area === area)
    const rows = [...new Set(inArea.map((page) => page.rowStart))].sort((a, b) => a - b)
    const columns = [...new Set(inArea.map((page) => page.colStart))].sort((a, b) => a - b)
    rowOffset.set(area, offset)
    rowStarts.set(area, rows)
    columnStarts.set(area, columns)
    offset += rows.length
  }
  return pages.map((page) => ({
    row:
      (rowOffset.get(page.area) ?? 0) + (rowStarts.get(page.area) ?? []).indexOf(page.rowStart) + 1,
    column: (columnStarts.get(page.area) ?? []).indexOf(page.colStart) + 1,
  }))
}

export interface RulerTick {
  /// distance from the page edge, in inches
  readonly atIn: number
  readonly major: boolean
  /// the number a major tick shows, counted from the margin
  readonly label?: string
}

/// Each unit's numbered step and the minor ticks between, in that unit.
const RULER_STEPS: Record<MeasurementUnit, { major: number; minor: number; perInch: number }> = {
  in: { major: 1, minor: 0.25, perInch: 1 },
  cm: { major: 1, minor: 0.5, perInch: 2.54 },
  mm: { major: 10, minor: 5, perInch: 25.4 },
  pt: { major: 72, minor: 18, perInch: 72 },
  pi: { major: 6, minor: 1.5, perInch: 6 },
}

/**
 * The ticks of a ruler along a page `lengthIn` long whose margin starts
 * `marginIn` in. As on Excel's ruler, the numbers count from the margin, in
 * both directions, so the printable area starts at 0.
 */
export function rulerTicks(unit: MeasurementUnit, lengthIn: number, marginIn: number): RulerTick[] {
  const step = RULER_STEPS[unit]
  const ticks: RulerTick[] = []
  const minorIn = step.minor / step.perInch
  const first = Math.ceil(-marginIn / minorIn - 1e-9)
  const last = Math.floor((lengthIn - marginIn) / minorIn + 1e-9)
  const perMajor = Math.round(step.major / step.minor)
  for (let index = first; index <= last; index++) {
    const atIn = marginIn + index * minorIn
    const major = index % perMajor === 0
    const value = Math.abs(index / perMajor) * step.major
    ticks.push(
      major && index !== 0
        ? { atIn, major, label: String(Number(value.toFixed(2))) }
        : { atIn, major },
    )
  }
  return ticks
}

/** the row and column a page cell element stands for (`data-rc="12:3"`) */
export function parseCellRef(
  value: string | null | undefined,
): { row: number; column: number } | null {
  const match = /^(\d+):(\d+)$/.exec(value ?? '')
  return match ? { row: Number(match[1]), column: Number(match[2]) } : null
}
