// @vitest-environment node
import {
  PDFDocument,
  appendBezierCurve,
  closePath,
  concatTransformationMatrix,
  fill,
  lineTo,
  moveTo,
  popGraphicsState,
  pushGraphicsState,
  rectangle,
  setLineWidth,
  stroke,
} from 'pdf-lib'
import type { PDFOperator } from 'pdf-lib'
import { describe, expect, it } from 'vitest'
import { extractPageRules } from '../src/renderer/page-rules'
import type { PageRule } from '../src/renderer/page-rules'

/** Rules of page 1 of a one-page PDF whose content is exactly `ops` */
async function rulesOf(ops: PDFOperator[], extend?: (doc: PDFDocument) => Promise<void>) {
  const doc = await PDFDocument.create()
  const page = doc.addPage([400, 400])
  page.pushOperators(...ops)
  await extend?.(doc)
  const bytes = await doc.save({ useObjectStreams: false })
  const { getDocument } = await import('pdfjs-dist/legacy/build/pdf.mjs')
  const pdf = await getDocument({ data: bytes.slice() }).promise
  try {
    return await extractPageRules(await pdf.getPage(1))
  } finally {
    await pdf.loadingTask.destroy()
  }
}

function expectRules(actual: PageRule[], expected: PageRule[]): void {
  const sort = (rs: readonly PageRule[]) =>
    [...rs].sort((a, b) => a[1] - b[1] || a[0] - b[0] || a[3] - b[3] || a[2] - b[2])
  const got = sort(actual)
  const want = sort(expected)
  expect(got.length, JSON.stringify(got)).toBe(want.length)
  got.forEach((r, i) => {
    r.forEach((v, j) =>
      expect(Math.abs(v - want[i]![j]!), JSON.stringify(got)).toBeLessThanOrEqual(0.5),
    )
  })
}

describe('extractPageRules', () => {
  it('reports a stroked horizontal line', async () => {
    const rules = await rulesOf([moveTo(50, 300), lineTo(250, 300), stroke()])
    expectRules(rules, [[50, 300, 250, 300]])
  })

  it('reports a filled 0.75 pt rectangle as its centre line', async () => {
    const rules = await rulesOf([rectangle(40, 200, 300, 0.75), fill()])
    expectRules(rules, [[40, 200.375, 340, 200.375]])
  })

  it('reports a vertical line, and a nearly vertical one within 0.5 pt', async () => {
    const rules = await rulesOf([
      moveTo(120, 50),
      lineTo(120, 350),
      stroke(),
      moveTo(200, 100),
      lineTo(200.4, 180),
      stroke(),
    ])
    expectRules(rules, [
      [120, 50, 120, 350],
      [200.2, 100, 200.2, 180],
    ])
  })

  it('maps lines through cm inside q/Q and restores the matrix after Q', async () => {
    const rules = await rulesOf([
      pushGraphicsState(),
      concatTransformationMatrix(1, 0, 0, 1, 30, 40),
      moveTo(50, 300),
      lineTo(250, 300),
      stroke(),
      popGraphicsState(),
      // Not folded by the pdf.js optimizer: a scale and a line width inside the group
      pushGraphicsState(),
      concatTransformationMatrix(2, 0, 0, 2, 10, 0),
      setLineWidth(0.5),
      moveTo(10, 50),
      lineTo(100, 50),
      stroke(),
      popGraphicsState(),
      // Back in the page's own space
      moveTo(60, 20),
      lineTo(160, 20),
      stroke(),
    ])
    expectRules(rules, [
      [80, 340, 280, 340],
      [30, 100, 210, 100],
      [60, 20, 160, 20],
    ])
  })

  it('reports the edges of a stroked rectangle', async () => {
    const rules = await rulesOf([rectangle(100, 100, 50, 20), stroke()])
    expectRules(rules, [
      [100, 100, 150, 100],
      [100, 120, 150, 120],
      [100, 100, 100, 120],
      [150, 100, 150, 120],
    ])
  })

  it('ignores curves, thick filled boxes, short and slanted lines and wide strokes', async () => {
    const rules = await rulesOf([
      moveTo(50, 50),
      appendBezierCurve(100, 50, 150, 50, 200, 50.2),
      stroke(),
      rectangle(50, 100, 200, 20),
      fill(),
      moveTo(50, 200),
      lineTo(54, 200),
      stroke(),
      moveTo(50, 250),
      lineTo(250, 260),
      stroke(),
      pushGraphicsState(),
      setLineWidth(12),
      moveTo(50, 300),
      lineTo(250, 300),
      stroke(),
      popGraphicsState(),
      // A thin triangle is not a rectangle
      moveTo(50, 350),
      lineTo(250, 350),
      lineTo(250, 351),
      closePath(),
      fill(),
    ])
    expectRules(rules, [])
  })

  it('maps a rule drawn inside a form XObject through its placement', async () => {
    const rules = await rulesOf([], async (doc) => {
      const src = await PDFDocument.create()
      const srcPage = src.addPage([200, 100])
      srcPage.pushOperators(moveTo(10, 10), lineTo(110, 10), stroke())
      const [embedded] = await doc.embedPdf(await src.save())
      doc.getPage(0).drawPage(embedded!, { x: 100, y: 200 })
    })
    expectRules(rules, [[110, 210, 210, 210]])
  })
})
