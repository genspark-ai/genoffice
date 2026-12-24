/** @vitest-environment jsdom */
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { Markdown } from '../src/Markdown'

let host: HTMLDivElement
let root: ReturnType<typeof createRoot>

beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
})

afterEach(() => {
  act(() => root.unmount())
  host.remove()
  vi.unstubAllGlobals()
})

const render = (text: string): void => {
  act(() => {
    root.render(createElement(Markdown, { text }))
  })
}

const dirs = (selector: string): Array<string | null> =>
  Array.from(host.querySelectorAll(selector)).map((el) => el.getAttribute('dir'))

describe('each block of a reply takes its direction from its own text (genoffice#13)', () => {
  it('paragraphs and headings resolve their own direction', () => {
    render('# عنوان\n\nمرحبا بالعالم\n\nHello world')
    expect(dirs('.ai-md > p')).toEqual(['auto', 'auto', 'auto'])
  })

  it('a list resolves once, so its markers stay on one side', () => {
    render('- أول\n- second\n\n1. one\n2. اثنان')
    expect(dirs('ul, ol')).toEqual(['auto', 'auto'])
    expect(dirs('li')).toEqual([null, null, null, null])
  })

  it('code is always left-to-right, inline and fenced', () => {
    render('شغّل `npm run build` الآن\n\n```\nconst x = 1\n```')
    expect(dirs('p > code')).toEqual(['ltr'])
    expect(dirs('pre')).toEqual(['ltr'])
    // the inline code is isolated, so the paragraph still reads its Arabic text
    expect(dirs('.ai-md > p')).toEqual(['auto'])
  })

  it('math is left-to-right', () => {
    render('المعادلة $x^2$ هنا')
    expect(dirs('.ai-md-math')).toEqual(['ltr'])
  })

  it('a table orders its columns by its header and each cell reads its own text', () => {
    render('| الاسم | Value |\n| --- | --- |\n| أحمد | 12 |')
    expect(dirs('table')).toEqual(['rtl'])
    expect(dirs('th, td')).toEqual(['auto', 'auto', 'auto', 'auto'])

    render('| Name | القيمة |\n| --- | --- |\n| Ahmed | ١٢ |')
    expect(dirs('table')).toEqual(['ltr'])
  })

  it('code in a header does not decide the column order', () => {
    render('| `id` الاسم | b |\n| --- | --- |\n| 1 | 2 |')
    expect(dirs('table')).toEqual(['rtl'])
  })
})
