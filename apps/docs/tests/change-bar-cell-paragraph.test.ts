/**
 * A paragraph in a table cell whose formatting change is tracked gets a change
 * bar in the page margin. It is found by the attribute the paragraph renders
 * with, not by the body paragraph's class, which would indent the cell's text.
 */
import { describe, expect, it } from 'vitest'
import { REV_SELECTOR } from '../src/renderer/editor/margin-annotations'

describe('what a change bar is drawn beside', () => {
  it('finds a cell paragraph with a tracked formatting change, at any depth of the cell', () => {
    const root = document.createElement('div')
    root.innerHTML =
      '<p id="body-plain" data-ppr-change="true">body</p>' +
      '<p id="body-marked" class="has-ppr-change" data-ppr-change="true">body</p>' +
      '<table><tbody><tr>' +
      '<td><p id="cell-changed" data-ppr-change="true">Price</p><p id="cell-plain">Item</p></td>' +
      '<th><div><p id="head-changed" data-ppr-change="true">Head</p></div></th>' +
      '</tr></tbody></table>'
    const found = [...root.querySelectorAll(REV_SELECTOR)].map((el) => el.id)
    expect(found).toEqual(['body-marked', 'cell-changed', 'head-changed'])
  })
})
