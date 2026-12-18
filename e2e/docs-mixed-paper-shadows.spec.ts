import { expect, test } from '@playwright/test'
import { resolve } from 'node:path'
import { PNG } from 'pngjs'

const pageWidth = 420
const narrowWidth = 240
const cellGap = 'page-gap page-gap-inline page-gap-cell page-gap-split-row page-gap-paper'
const cases = [
  {
    kind: 'block opening wider',
    previous: narrowWidth,
    next: pageWidth,
    widget: '<div class="page-gap page-gap-paper"></div>',
  },
  {
    kind: 'block opening narrower',
    previous: pageWidth,
    next: narrowWidth,
    widget: '<div class="page-gap page-gap-paper"></div>',
  },
  {
    kind: 'paragraph',
    previous: narrowWidth,
    next: narrowWidth,
    widget: '<p><span class="page-gap page-gap-inline page-gap-paper"></span></p>',
  },
  {
    kind: 'split cell',
    previous: narrowWidth,
    next: narrowWidth,
    widget: `<table class="doc-table"><tbody><tr class="page-split-row"><td><span class="${cellGap}"></span></td></tr></tbody></table>`,
  },
  {
    kind: 'table row',
    previous: narrowWidth,
    next: narrowWidth,
    widget:
      '<table class="doc-table"><tbody><tr class="page-gap page-gap-inline page-gap-table"><td><div class="page-gap-table-fill page-gap-paper" style="width:100%"></div></td></tr></tbody></table>',
  },
]

for (const { kind, previous, next, widget } of cases) {
  test(`physical paper shadows survive the ${kind} page gap`, async ({ page }) => {
    const sheet = (width: number, top: number) =>
      `<div class="page-sheet" style="width:${width}px;left:${(pageWidth - width) / 2}px;top:${top}px;height:100px"></div>`
    const gapWidth = previous === next ? previous : pageWidth
    await page.setContent(`<body style="margin:0;background:var(--canvas)">
      <div class="editor-scroll" style="display:contents"><div class="page-wrap paper-mixed" style="margin:32px;width:${pageWidth}px;--page-w:${pageWidth}px;--page-h:228px;--page-pad:0">
        <div class="ProseMirror doc-page">
          <div style="position:absolute;left:200px;top:95px;width:20px;height:38px;background:magenta"></div>
          <div style="position:absolute;top:90px;left:${(pageWidth - gapWidth) / 2}px;width:${gapWidth}px">${widget}</div>
        </div>
        <div class="page-sheets">${sheet(previous, 0)}${sheet(next, 128)}</div>
      </div></div></body>`)
    await page.addStyleTag({ path: resolve('packages/ui/src/tokens.css') })
    await page.addStyleTag({ path: resolve('apps/docs/src/renderer/styles.css') })
    await page.addStyleTag({
      content:
        '.page-gap {height:48px;--gap-mb:10px;--gap-mt:10px;width:100%} .doc-table {width:100%} .page-gap-split-row {top:0;left:0}',
    })
    const { width, data } = PNG.sync.read(await page.screenshot({ scale: 'css' }))
    const pixel = (x: number, y: number) => [
      ...data.subarray((y * width + x) * 4, (y * width + x) * 4 + 3),
    ]
    const center = 32 + pageWidth / 2
    const canvas = pixel(5, 145)
    // A drawing behind the gap stays masked while both edges cast their shadow into the gutter.
    const middle = pixel(center, 145)
    expect(Math.max(...middle.map((value, i) => Math.abs(value - canvas[i])))).toBeLessThan(10)
    for (const y of [133, 158]) {
      const [r, g, b] = pixel(center, y)
      expect(Math.max(r, g, b) - Math.min(r, g, b)).toBeLessThan(3)
      expect(r).toBeLessThan(canvas[0] - 4)
    }
    // Between the two paper widths only the wider physical sheet can cast a shadow.
    for (const [sheetWidth, y] of [
      [previous, 133],
      [next, 158],
    ]) {
      const side = pixel(64, y)
      if (sheetWidth === narrowWidth) expect(side).toEqual(canvas)
      else expect(side[0]).toBeLessThan(canvas[0] - 4)
    }
  })
}
