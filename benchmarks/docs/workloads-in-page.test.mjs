import assert from 'node:assert/strict'
import test from 'node:test'
import { modelPaperFor, tableShape } from './workloads-in-page.mjs'

test('the model renderer distinguishes paper roots, not identical clip offsets', () => {
  const n = (parentElement = null, top = '') => ({ parentElement, style: { top } })
  const viewport = n()
  const canvas = n(viewport)
  const cell = (top) => {
    const paper = n(canvas, top)
    const clip = n(paper, '0px')
    const surface = n(clip)
    const editor = n(surface)
    return {
      paper,
      clip,
      el: { closest: (query) => (query === '.ProseMirror' ? editor : viewport) },
    }
  }
  const first = cell('1150.53px')
  const last = cell('5752.67px')
  assert.equal(first.clip.style.top, last.clip.style.top)
  assert.equal(modelPaperFor(first.el), first.paper)
  assert.equal(modelPaperFor(last.el), last.paper)
  assert.notEqual(modelPaperFor(first.el).style.top, modelPaperFor(last.el).style.top)
  assert.equal(modelPaperFor({ closest: () => null }), null)
})

test('resize allows only grid differences and preserves text, marks and merged spans', () => {
  const fake = (name, attrs, children, text, mark) => ({
    type: { name },
    attrs,
    isText: name === 'text',
    text,
    marks: mark ? [{ toJSON: () => ({ type: mark }) }] : [],
    forEach: (fn) => children.forEach(fn),
  })
  const make = (width, edited, text = 'fictitious data', span = 2, mark = 'bold') => {
    const glyphs = fake('text', {}, [], text, mark)
    const paragraph = fake('docParagraph', { widthPx: 50 }, [glyphs])
    const cell = fake('docTableCell', { colwidth: [width, 50], colspan: span }, [paragraph])
    return fake('docTable', { widthPx: width + 50, tblAutoFitEdited: edited }, [cell])
  }
  const original = tableShape(make(50, false), true)
  assert.deepEqual(tableShape(make(80, true), true), original)
  assert.notDeepEqual(tableShape(make(80, true, 'other content'), true), original)
  assert.notDeepEqual(tableShape(make(80, true, undefined, 1), true), original)
  assert.notDeepEqual(tableShape(make(80, true, undefined, 2, 'italic'), true), original)
})
