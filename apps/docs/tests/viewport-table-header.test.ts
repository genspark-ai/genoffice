import { expect, it } from 'vitest'
import { copyViewportTableHeader } from '../src/renderer/editor/viewport-table-header'

const canvas = { left: 50, top: 100, width: 680, height: 900 }
const box = { left: 90, top: 135, width: 460, height: 600 }

it('copies an inert header from the rendered body without changing column or cell geometry', () => {
  const root = document.createElement('div')
  root.className = 'tiptap doc-page ProseMirror ProseMirror-focused'
  root.contentEditable = 'true'
  root.tabIndex = 0
  root.innerHTML =
    '<p>Other content</p><table style="position:absolute!important;width:460px!important;height:600px!important;top:-270px!important"><colgroup><col style="width:30%"><col style="width:70%"></colgroup><tbody><tr><td colspan="2"><p>A</p></td></tr><tr><td><p>B</p></td><td><p>C</p></td></tr></tbody></table>'
  const original = root.querySelector('table')!
  const replica = copyViewportTableHeader(root, original, canvas, box)!
  const layer = replica.element
  expect(layer.style.width).toBe('680px')
  const copy = layer.firstElementChild!
  expect(copy.classList.contains('ProseMirror-focused')).toBe(false)
  expect(copy.getAttribute('contenteditable')).toBe('false')
  expect(copy.getAttribute('tabindex')).toBeNull()
  expect(copy.childElementCount).toBe(1)
  const table = copy.querySelector('table')!
  expect(table.tBodies[0].outerHTML).toBe(original.tBodies[0].outerHTML)
  expect(table.querySelector('colgroup')!.outerHTML).toBe(
    original.querySelector('colgroup')!.outerHTML,
  )
  expect(table.style.top).toBe('35px')
  expect(table.style.left).toBe('40px')
  expect(table.style.height).toBe('600px')
  expect(original.style.top).toBe('-270px')
  replica.destroy()
})

it.each([
  '<img src="symbol.png">',
  '<canvas></canvas>',
  '<span class="ProseMirror-widget"></span>',
])('keeps the live-header fallback for a custom element that cannot be copied (%s)', (markup) => {
  const view = document.createElement('div')
  view.innerHTML = `<table style="position:absolute"><tbody><tr><td>${markup}</td></tr></tbody></table>`
  expect(copyViewportTableHeader(view, view.querySelector('table')!, canvas, box)).toBeUndefined()
})

it('reconciles a table edit without replacing unchanged rows or their layout context', () => {
  const view = document.createElement('div')
  view.innerHTML =
    '<table style="position:absolute"><colgroup><col></colgroup><tbody>' +
    '<tr><td><p>Header</p></td></tr><tr><td><p>Body</p></td></tr></tbody></table>'
  const table = view.querySelector('table')!
  const copy = copyViewportTableHeader(view, table, canvas, box)!
  const replica = copy.element.querySelector('table')!
  const header = replica.rows[0]
  const grid = replica.querySelector('colgroup')
  try {
    table.rows[1].querySelector('p')!.firstChild!.textContent = 'Edited body'
    expect(copy.update(view, table)).toBe(true)
    expect(replica.rows[0]).toBe(header)
    expect(replica.querySelector('colgroup')).toBe(grid)
    expect(replica.rows[1].textContent).toBe('Edited body')

    table.rows[0].querySelector('p')!.textContent = 'Edited header'
    expect(copy.update(view, table)).toBe(true)
    expect(replica.rows[0].textContent).toBe('Edited header')

    table.rows[1].cells[0].append(view.ownerDocument.createElement('img'))
    expect(copy.update(view, table)).toBe(false)
    expect(replica.querySelector('img')).toBeNull()
    table.insertRow()
    expect(copy.update(view, table)).toBe(false)
  } finally {
    copy.destroy()
  }
})
