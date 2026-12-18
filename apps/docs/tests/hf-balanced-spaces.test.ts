import { createElement } from 'react'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { renderToStaticMarkup } from 'react-dom/server'
import { afterEach, expect, it } from 'vitest'
import { PAGE_MARK, type Run } from '@genoffice/docx-engine'
import { HfContent } from '../src/renderer/components/HeaderFooterArea'
import { makeGapHfEl } from '../src/renderer/editor/hf-dom'
import { setBalancedSpaceWidening } from '../src/renderer/line-metrics'

afterEach(() => setBalancedSpaceWidening(false))

function renderHeader(runs: Run[]) {
  const paras = [{ runs }]
  const header = { text: runs.map((run) => run.text).join(''), paras }
  const gap = makeGapHfEl({ kind: 'header', value: header, pageNo: 28, pageTotal: 51 })
  const react = document.createElement('div')
  react.innerHTML = renderToStaticMarkup(
    createElement(HfContent, {
      kind: 'header',
      paras,
      display: (text) => text.replaceAll(PAGE_MARK, '28'),
    }),
  )
  return [gap, react]
}

it.each([true, false])('paints balanced spaces across header runs with compatibility %s', (on) => {
  setBalancedSpaceWidening(on)
  const runs = [{ text: '报告' }, { text: '' }, { text: ' Report of  ' }, { text: PAGE_MARK }]
  for (const strip of renderHeader(runs)) {
    expect(strip.textContent).toBe('报告 Report of  28')
    expect(
      Array.from(strip.querySelectorAll('.doc-balanced-space'), (el) => el.textContent),
    ).toEqual(on ? [' ', '  '] : [])
  }
  expect(runs.at(-1)?.text).toBe(PAGE_MARK)
})

it('preserves all balanced spaces after a tab', () => {
  setBalancedSpaceWidening(true)
  const css = readFileSync(join(__dirname, '../src/renderer/styles.css'), 'utf8')
  const style = document.createElement('style')
  style.textContent = css.match(/\.page-hf-tabbed \.doc-balanced-space\s*\{[^}]+\}/)?.[0] ?? ''
  document.head.append(style)
  try {
    for (const strip of renderHeader([{ text: `Report\tPage  ${PAGE_MARK}` }])) {
      document.body.append(strip)
      try {
        const spaces = strip.querySelector('.page-hf-tabseg .doc-balanced-space')!
        expect(spaces.textContent).toBe('  ')
        expect(getComputedStyle(spaces).whiteSpace).toBe('pre')
      } finally {
        strip.remove()
      }
    }
  } finally {
    style.remove()
  }
})

it('overrides both inherited caps properties only for runs with an authored caps setting', () => {
  const runs: Run[] = [
    { text: 'small', caps: 'small' },
    { text: 'all', caps: 'all' },
    { text: 'plain', caps: 'none' },
    { text: 'default' },
  ]
  for (const strip of renderHeader(runs)) {
    const spans = strip.querySelectorAll<HTMLElement>('.page-hf-para > span')
    expect(Array.from(spans, (el) => [el.style.textTransform, el.style.fontVariantCaps])).toEqual([
      ['none', 'small-caps'],
      ['uppercase', 'normal'],
      ['none', 'normal'],
      ['', ''],
    ])
  }
})
