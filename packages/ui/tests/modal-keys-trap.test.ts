/** @vitest-environment jsdom */
import { describe, expect, it } from 'vitest'
import { trapTab } from '../src/modal-keys'

const tab = (shiftKey: boolean) => ({ key: 'Tab', shiftKey, preventDefault: () => {} })

/** A modal backdrop that can hold focus itself, like the ImageViewer mask. */
function modal(): HTMLElement {
  document.body.innerHTML = ''
  const backdrop = document.createElement('div')
  backdrop.tabIndex = -1
  for (const name of ['First', 'Last']) {
    const button = document.createElement('button')
    button.textContent = name
    backdrop.append(button)
  }
  document.body.append(backdrop)
  return backdrop
}

describe('shared trapTab', () => {
  it('wraps backwards from the backdrop itself to the last control', () => {
    const container = modal()
    container.focus()
    expect(document.activeElement).toBe(container)
    const e = tab(true)
    trapTab(container, e)
    expect(container.contains(document.activeElement)).toBe(true)
    expect(document.activeElement!.textContent).toBe('Last')
  })

  it('wraps forwards from the backdrop itself to the first control', () => {
    const container = modal()
    container.focus()
    const e = tab(false)
    trapTab(container, e)
    expect(document.activeElement!.textContent).toBe('First')
  })

  it('keeps Tab from escaping through an in-modal link', () => {
    const container = modal()
    const link = document.createElement('a')
    link.href = 'https://example.com'
    link.textContent = 'Link'
    container.append(link)
    const first = container.querySelector('button')!
    link.focus()
    trapTab(container, tab(false))
    expect(document.activeElement).toBe(first)
  })

  // [what stands first and last in the dialog, why Tab cannot land on it]
  it.each([
    ['<input type="file">', 'a file input'],
    ['<input type="hidden">', 'a hidden input'],
    ['<input style="display: none">', 'display: none'],
    ['<div style="display: none"><input></div>', 'a parent that is not rendered'],
    ['<button style="visibility: hidden">x</button>', 'an invisible button'],
    ['<div inert><button>x</button></div>', 'inert'],
    ['<button disabled>x</button>', 'a disabled button'],
    ['<fieldset disabled><input></fieldset>', 'a disabled fieldset'],
    ['<button tabindex="-1">x</button>', 'tabindex -1'],
  ])('passes over %s', (html) => {
    const container = modal()
    const [first, last] = container.querySelectorAll('button')
    container.insertAdjacentHTML('afterbegin', html)
    container.insertAdjacentHTML('beforeend', html)
    last!.focus()
    trapTab(container, tab(false))
    expect(document.activeElement).toBe(first)
    trapTab(container, tab(true))
    expect(document.activeElement).toBe(last)
  })

  it('counts the summary of a details element as a stop', () => {
    const container = modal()
    container.insertAdjacentHTML('beforeend', '<details open><summary>More</summary></details>')
    const summary = container.querySelector('summary')!
    container.querySelector('button')!.focus()
    trapTab(container, tab(true))
    expect(document.activeElement).toBe(summary)
    trapTab(container, tab(false))
    expect(document.activeElement!.textContent).toBe('First')
  })

  it('asks the browser what is shown, where it can tell', () => {
    const container = modal()
    const [first, last] = container.querySelectorAll('button')
    first!.checkVisibility = () => false
    last!.checkVisibility = () => true
    container.focus()
    trapTab(container, tab(false))
    expect(document.activeElement).toBe(last)
  })
})
