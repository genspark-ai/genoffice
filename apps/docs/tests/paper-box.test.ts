import { afterEach, describe, expect, it, vi } from 'vitest'

afterEach(() => {
  vi.unstubAllGlobals()
  vi.resetModules()
  Reflect.deleteProperty(document, 'adoptedStyleSheets')
})

async function load() {
  return (await import('../src/renderer/editor/paper-box')).setPaperBox
}

describe('setPaperBox', () => {
  it('sizes the root through a rule and leaves its style attribute alone', async () => {
    const texts: string[] = []
    class Sheet {
      replaceSync(text: string) {
        texts.push(text)
      }
    }
    vi.stubGlobal('CSSStyleSheet', Sheet)
    Object.defineProperty(document, 'adoptedStyleSheets', {
      value: [],
      writable: true,
      configurable: true,
    })
    const setPaperBox = await load()
    const pm = document.createElement('div')
    setPaperBox(pm, 1200)
    setPaperBox(pm, 1200)
    setPaperBox(pm, 1300, true)
    setPaperBox(pm, null)
    expect(pm.getAttribute('style')).toBeNull()
    expect(pm.hasAttribute('data-paper-box')).toBe(true)
    expect(document.adoptedStyleSheets.length).toBe(1)
    expect(texts).toEqual([
      '.editor-scroll .ProseMirror.doc-page[data-paper-box]{min-height:1200px;}',
      '.editor-scroll .ProseMirror.doc-page[data-paper-box]{min-height:1300px;height:1300px;}',
      '',
    ])
  })

  it('falls back to the inline style where sheets cannot be adopted', async () => {
    vi.stubGlobal('CSSStyleSheet', undefined)
    const setPaperBox = await load()
    const pm = document.createElement('div')
    setPaperBox(pm, 900, true)
    expect(pm.style.minHeight).toBe('900px')
    expect(pm.style.height).toBe('900px')
    setPaperBox(pm, 950)
    expect(pm.style.minHeight).toBe('950px')
    expect(pm.style.height).toBe('')
    setPaperBox(pm, null)
    expect(pm.getAttribute('style') ?? '').toBe('')
  })
})
