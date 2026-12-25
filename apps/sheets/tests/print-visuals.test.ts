// @vitest-environment jsdom
import { describe, expect, it } from 'vitest'

import {
  collectPrintCss,
  settleVisualNodes,
  snapshotPrintVisuals,
} from '../src/renderer/print-visuals'
import {
  EMU_PER_PIXEL,
  installWorkbookVisuals,
  installedVisualFrames,
  type InstalledVisualFrame,
} from '../src/renderer/WorkbookVisuals'
import type { WorkbookVisualObject } from '../src/shared/desktop-api'

function mount(css: string, body: string): void {
  document.head.innerHTML = `<style>${css}</style>`
  document.body.innerHTML = body
}

const frame = (id: string): InstalledVisualFrame => ({
  visual: { id, sheetId: 's1', kind: 'chart' } as unknown as WorkbookVisualObject,
  fromRow: 1,
  fromColumn: 3,
  toRow: 12,
  toColumn: 8,
  marginX: 6,
  marginY: 2,
  width: 480,
  height: 288,
})

describe('settleVisualNodes', () => {
  const laidOut = (): (() => void) => {
    const original = Element.prototype.getBoundingClientRect
    Element.prototype.getBoundingClientRect = () => ({ width: 10 }) as DOMRect
    return () => {
      Element.prototype.getBoundingClientRect = original
    }
  }

  it('waits for a chart that is still reading its points from the cells', async () => {
    const restore = laidOut()
    mount(
      '',
      '<div data-print-visual="v1"><figure class="xlsx-chart" data-chart-hydrating="true"></figure></div>',
    )
    const figure = document.querySelector('figure') as HTMLElement
    setTimeout(() => {
      figure.innerHTML = '<svg></svg>'
      figure.removeAttribute('data-chart-hydrating')
    }, 150)
    await settleVisualNodes(document, [frame('v1')], 3000)
    expect(figure.querySelector('svg')).not.toBeNull()
    restore()
  })

  it('gives up on a chart that never finishes reading', async () => {
    const restore = laidOut()
    mount(
      '',
      '<div data-print-visual="v1"><figure class="xlsx-chart" data-chart-hydrating="true"></figure></div>',
    )
    const started = Date.now()
    await settleVisualNodes(document, [frame('v1')], 200)
    expect(Date.now() - started).toBeGreaterThanOrEqual(190)
    restore()
  })
})

describe('collectPrintCss', () => {
  it('keeps the rules that reach the visuals, resolves :root variables, drops hover and strangers', () => {
    mount(
      `:root { --label: #555; --dim: #888; }
       .xlsx-chart { border: 1px solid var(--edge, #ccc); }
       .chart-svg text { fill: var(--label); }
       .chart-svg .axis-label { fill: var(--dim); }
       .xlsx-chart:hover { outline: 1px solid red; }
       .ribbon-button { color: blue; }
       @media (min-width: 10px) { .xlsx-chart figcaption { font-size: 9px; } .elsewhere { color: red; } }`,
      `<div data-print-visual="v1"><figure class="xlsx-chart"><svg class="chart-svg"><text>1</text></svg><figcaption>t</figcaption></figure></div>`,
    )
    const root = document.querySelector('[data-print-visual="v1"]')!
    const css = collectPrintCss(document, [root])
    expect(css).toContain('.xlsx-chart {')
    expect(css).toContain('border: 1px solid #ccc')
    expect(css).toContain('fill: #555')
    expect(css).not.toContain('.axis-label')
    expect(css).not.toContain('hover')
    expect(css).not.toContain('ribbon-button')
    expect(css).toMatch(/@media \(min-width: 10px\) \{\s*\.xlsx-chart figcaption/)
    expect(css).not.toContain('.elsewhere')
    expect(css).not.toContain('var(')
  })
})

describe('snapshotPrintVisuals', () => {
  it('clones each installed frame without its controls and carries the anchor geometry', () => {
    mount(
      `.xlsx-chart { color: black; }`,
      `<div data-print-visual="v1" class="xlsx-print-visual"><figure class="xlsx-chart" tabindex="0"><svg></svg><button>x</button><div contenteditable="true">label</div></figure></div>
       <div data-print-visual="gone"></div>`,
    )
    const snap = snapshotPrintVisuals(document, [frame('v1'), frame('missing'), frame('gone')])
    expect(snap.visuals).toHaveLength(1)
    const [v] = snap.visuals
    expect(v).toMatchObject({
      id: 'v1',
      fromRow: 1,
      fromColumn: 3,
      toRow: 12,
      toColumn: 8,
      offsetXPx: 6,
      offsetYPx: 2,
      widthPx: 480,
      heightPx: 288,
    })
    expect(v!.html).toContain('data-print-visual="v1"')
    expect(v!.html).not.toContain('<button')
    expect(v!.html).not.toContain('contenteditable')
    expect(v!.html).not.toContain('tabindex')
    expect(snap.css).toContain('.xlsx-chart')
  })

  const extentSheet = (): {
    runtime: Parameters<typeof installWorkbookVisuals>[0]
    size: () => { rows: number; columns: number }
  } => {
    let rows = 8
    let columns = 4
    const worksheet = {
      getMaxRows: () => rows,
      getMaxColumns: () => columns,
      setRowCount: (count: number) => {
        rows = count
      },
      setColumnCount: (count: number) => {
        columns = count
      },
      getRowHeight: () => 20,
      getColumnWidth: () => 100,
      getRange: () => ({}),
      getSheet: () => ({
        getConfig: () => ({}),
        getRowVisible: () => true,
        getColVisible: () => true,
      }),
      addFloatDomToRange: () => null,
    }
    const runtime = {
      univerAPI: {
        getActiveWorkbook: () => ({ getId: () => 'book', getSheetBySheetId: () => worksheet }),
        registerComponent: () => ({ dispose() {} }),
      },
    } as unknown as Parameters<typeof installWorkbookVisuals>[0]
    return { runtime, size: () => ({ rows, columns }) }
  }

  it('carries a one-cell chart extent past the anchor row and column', () => {
    const { runtime, size } = extentSheet()
    const visual: WorkbookVisualObject = {
      id: 'chart',
      sheetId: 'extent-sheet',
      kind: 'chart',
      anchor: {
        fromRow: 7,
        fromColumn: 0,
        toRow: 7,
        toColumn: 0,
        fromRowOffset: 0,
        fromColumnOffset: 0,
        toRowOffset: 280 * EMU_PER_PIXEL,
        toColumnOffset: 560 * EMU_PER_PIXEL,
      },
    }
    installWorkbookVisuals(runtime, { sessionId: 'session', visuals: [visual] }, visual.sheetId)
    mount('', '<div data-print-visual="chart"><figure>Chart</figure></div>')
    const snapshots = snapshotPrintVisuals(document, installedVisualFrames(visual.sheetId))
    expect(snapshots.visuals[0]).toMatchObject({
      fromRow: 7,
      toRow: 20,
      toColumn: 5,
      heightPx: 280,
    })
    expect(size()).toEqual({ rows: 21, columns: 6 })
  })

  it('leaves out the cell a two-cell chart only touches at its leading edge', () => {
    const { runtime } = extentSheet()
    const visual: WorkbookVisualObject = {
      id: 'chart',
      sheetId: 'edge-sheet',
      kind: 'chart',
      anchor: {
        fromRow: 7,
        fromColumn: 0,
        toRow: 22,
        toColumn: 7,
        fromRowOffset: 0,
        fromColumnOffset: 0,
        toRowOffset: 0,
        toColumnOffset: 5 * EMU_PER_PIXEL,
        explicitTo: true,
      },
    }
    installWorkbookVisuals(runtime, { sessionId: 'session', visuals: [visual] }, visual.sheetId)
    mount('', '<div data-print-visual="chart"><figure>Chart</figure></div>')
    const snapshots = snapshotPrintVisuals(document, installedVisualFrames(visual.sheetId))
    expect(snapshots.visuals[0]).toMatchObject({ toRow: 21, toColumn: 7, heightPx: 300 })
  })

  it('returns nothing (and no css) when no visual is in the document', () => {
    mount('.xlsx-chart { color: black; }', '<p>no floats</p>')
    expect(snapshotPrintVisuals(document, [frame('v1')])).toEqual({ visuals: [], css: '' })
  })
})
