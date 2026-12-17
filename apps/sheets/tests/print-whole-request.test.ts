import { describe, expect, it, vi } from 'vitest'

vi.mock('../src/shared/ipc-channels', async (original) => ({
  ...(await original<typeof import('../src/shared/ipc-channels')>()),
  MAX_PRINT_HTML_CHARS: 300_000,
}))

import type { EffectivePageSetup } from '../src/renderer/print-settings'
import {
  layoutSheetPrint,
  PrintError,
  wholePrintRequest,
  type PrintWorksheet,
} from '../src/renderer/print-html'

function worksheet(rows: number): PrintWorksheet {
  const block = (row: number, column: number, numRows = 1, numColumns = 1) =>
    Array.from({ length: numRows }, (_, i) =>
      Array.from({ length: numColumns }, (_, j) => `R${row + i}C${column + j}`),
    )
  return {
    getLastRow: () => rows - 1,
    getLastColumn: () => 5,
    getRowHeight: () => 20,
    getColumnWidth: () => 80,
    getMergedRanges: () => [],
    getRange: ((row: number, column: number, numRows?: number, numColumns?: number) => ({
      getDisplayValues: () => block(row, column, numRows, numColumns),
      getValues: () => block(row, column, numRows, numColumns),
      getCellStyleData: () => null,
    })) as PrintWorksheet['getRange'],
  }
}

const setup = {
  orientation: 'portrait',
  paperSize: 9,
  scale: 100,
  fitToWidth: 0,
  fitToHeight: 0,
  fitToPage: false,
  margins: { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 },
  printGridlines: false,
  printHeadings: false,
  printAreas: [],
  printTitles: null,
  printTitleColumns: null,
  header: null,
  footer: null,
  firstPage: null,
  evenPages: null,
  headerFooterScaleWithDoc: true,
  headerFooterPictures: [],
} as never as EffectivePageSetup

const layout = (rows: number) =>
  layoutSheetPrint(
    worksheet(rows),
    setup,
    'Book',
    'S1',
    new Map(),
    { visuals: [], css: '' },
    {
      now: new Date(2026, 0, 2),
    },
  )

describe('the one request the system print takes', () => {
  it('carries a job under the request cap whole', () => {
    const request = wholePrintRequest([layout(20)], 'Book.pdf')
    expect(request.html).toContain('>R19C0<')
  })

  it('refuses a job over the cap as too large, where an export would go in parts', () => {
    expect(() => wholePrintRequest([layout(2000)], 'Book.pdf')).toThrow(PrintError)
  })

  it('takes the page range into account: a few pages of a large job still print', () => {
    const request = wholePrintRequest([layout(2000)], 'Book.pdf', (page) => page <= 2)
    expect(request.html).toContain('>R0C0<')
  })
})
