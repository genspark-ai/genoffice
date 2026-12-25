import { describe, expect, it, vi } from 'vitest'
import { Editor, type JSONContent } from '@tiptap/core'
import type { Run, StyleInfo } from '@genoffice/docx-engine'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { paragraphReflection, staticRunReflections } from '../src/renderer/editor/text-reflection'

const REFLECTION = { startAlpha: 0.5, endPos: 0.55, blurPt: 0.5, distPt: 0 }
const OTHER = { ...REFLECTION, endPos: 0.9 }
const ATTR = '0.5 0.55 0'

const table = (defaultReflects = false) =>
  new Map<string, StyleInfo>(
    (
      [
        {
          styleId: 'Normal',
          type: 'paragraph',
          isDefault: true,
          display: defaultReflects ? { textReflection: REFLECTION } : {},
        },
        { styleId: 'Title', type: 'paragraph', display: { textReflection: REFLECTION } },
        { styleId: 'Flat', type: 'character', display: { textReflection: null } },
        { styleId: 'Strong', type: 'character', display: { bold: true } },
      ] as unknown as StyleInfo[]
    ).map((info) => [info.styleId, { ...info, name: info.styleId }]),
  )

const run = (text: string, attrs?: Record<string, unknown>): JSONContent => ({
  type: 'text',
  text,
  ...(attrs ? { marks: [{ type: 'docTextStyle', attrs }] } : {}),
})

type Para = { styleId?: string; content: JSONContent[] }

function render(paras: Para[], styles: Map<string, StyleInfo> | null = table()) {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: paras.map((p, i) => ({
        type: 'docParagraph',
        attrs: { docxIndex: i, styleId: p.styleId ?? null },
        content: p.content,
      })),
    },
  })
  if (styles) {
    ;(editor.storage as { listNumbering: { styles: unknown } }).listNumbering.styles = styles
    editor.view.dispatch(editor.state.tr.insertText(' ', editor.state.doc.content.size - 1))
  }
  const ps = [...editor.view.dom.querySelectorAll<HTMLElement>('p')]
  const out = {
    marked: ps.map((p) => p.getAttribute('data-refl')),
    html: ps.map((p) => p.innerHTML),
  }
  editor.destroy()
  return out
}

const OWN = { textReflection: JSON.stringify(REFLECTION) }

describe('a reflection in the text being edited', () => {
  it('marks a paragraph whose style mirrors it, and no other', () => {
    const { marked } = render([
      { styleId: 'Title', content: [run('Annual '), run('report', { styleId: 'Strong' })] },
      { content: [run('body')] },
      { content: [run('tail')] },
    ])
    expect(marked).toEqual([ATTR, null, null])
  })

  it('marks every paragraph without a style when the default style mirrors', () => {
    const { marked } = render([{ content: [run('a')] }, { content: [run('b')] }], table(true))
    expect(marked).toEqual([ATTR, ATTR])
  })

  it.each([
    ['a character style that says none', { styleId: 'Flat' }],
    ['the effect switched off in the dialog', { fxOwn: '{"reflection":null}' }],
    [
      'an all-zero reflection of its own',
      { rawRPr: '<w:rPr><w14:reflection w14:stA="0"/></w:rPr>' },
    ],
    ['a different reflection of its own', { textReflection: JSON.stringify(OTHER) }],
  ])('leaves the paragraph undrawn when one run has %s', (_name, attrs) => {
    const { marked } = render([
      { styleId: 'Title', content: [run('kept '), run('differs', attrs)] },
      { content: [run('tail')] },
    ])
    expect(marked[0]).toBeNull()
  })

  it('marks a paragraph every run of which carries the same direct reflection', () => {
    const { marked } = render(
      [
        { content: [run('all ', OWN), run('mirrored', { ...OWN, bold: true })] },
        { content: [run('plain '), run('mirrored', OWN), run(' plain')] },
        { content: [run('tail')] },
      ],
      null,
    )
    expect(marked).toEqual([ATTR, null, null])
  })

  it('adds nothing to the text: the same elements with and without the effect', () => {
    const content = [
      run('Lead '),
      run('a long mirrored run of words', { bold: true }),
      run(' tail'),
    ]
    const plain = render([{ content }, { content: [run('tail')] }])
    const mirrored = render([{ styleId: 'Title', content }, { content: [run('tail')] }])
    expect(mirrored.marked[0]).toBe(ATTR)
    expect(mirrored.html[0]).toBe(plain.html[0])
    expect(mirrored.html[0]).not.toContain('inline-block')
  })
})

describe('a reflection in a statically drawn paragraph', () => {
  const runs = (...list: Partial<Run>[]) => list.map((r) => ({ text: 'x', ...r })) as Run[]
  const resolve = (list: Run[], styleId: string | null, styles = table()) => {
    const attr = staticRunReflections(list)
    const el = document.createElement('div')
    if (attr) el.setAttribute('data-refl-runs', attr)
    return { attr, el, styles, styleId }
  }

  it('says nothing for runs that all inherit, and names the ones that do not', () => {
    expect(resolve(runs({}, {}), 'Title').attr).toBeUndefined()
    expect(staticRunReflections(runs({}, { styleId: 'Flat' }))).toBe('["i","c:Flat"]')
    expect(staticRunReflections(runs({ textReflection: REFLECTION }))).toBe(`["o:${ATTR}"]`)
    expect(
      staticRunReflections(runs({}, { rawRPr: '<w:rPr><w14:reflection w14:stA="0"/></w:rPr>' })),
    ).toBe('["i","x"]')
    expect(staticRunReflections(runs({}, { text: '\t' }))).toBe('["i","x"]')
    expect(
      staticRunReflections(runs({}, { text: '', image: { dataUrl: 'data:,' } as Run['image'] })),
    ).toBe('["i","x"]')
  })

  it('resolves as the editor does', () => {
    const styles = table()
    expect(paragraphReflection(['inherit', { style: 'Strong' }], 'Title', styles)).toEqual(
      REFLECTION,
    )
    expect(paragraphReflection(['inherit', { style: 'Flat' }], 'Title', styles)).toBeUndefined()
    expect(paragraphReflection(['inherit', 'off'], 'Title', styles)).toBeUndefined()
    expect(paragraphReflection(['inherit'], null, styles)).toBeUndefined()
    expect(paragraphReflection(['inherit'], null, table(true))).toEqual(REFLECTION)
    expect(paragraphReflection([{ own: REFLECTION }, 'inherit'], null, styles)).toBeUndefined()
    expect(paragraphReflection([], 'Title', styles)).toBeUndefined()
  })

  it('finds static text mirrored only through a character style, in a session that saw no other', async () => {
    vi.resetModules()
    const fresh = await import('../src/renderer/editor/text-reflection')
    const styles = new Map<string, StyleInfo>(
      (
        [
          { styleId: 'Normal', type: 'paragraph', isDefault: true, display: {} },
          { styleId: 'Mirror', type: 'character', display: { textReflection: REFLECTION } },
        ] as unknown as StyleInfo[]
      ).map((info) => [info.styleId, { ...info, name: info.styleId }]),
    )
    const root = document.createElement('div')
    const host = document.createElement('div')
    host.setAttribute('contenteditable', 'false')
    root.appendChild(host)
    const para = (cls: string, list: Run[]) => {
      const el = document.createElement('div')
      el.className = cls
      const attr = fresh.staticRunReflections(list)
      if (attr) el.setAttribute('data-refl-runs', attr)
      host.appendChild(el)
      return el
    }
    const all = ['doc-textbox-para', 'doc-cell-para', 'doc-textbox-stray'].map((cls) =>
      para(cls, runs({ styleId: 'Mirror' }, { styleId: 'Mirror' })),
    )
    const mixed = para('doc-cell-para', runs({ styleId: 'Mirror' }, {}))
    const plain = para('doc-cell-para', runs({}))
    const found = fresh.reflectedParagraphs(root, styles)
    for (const el of all) expect(found.get(el)).toEqual(expect.objectContaining({ endPos: 0.55 }))
    expect(found.has(mixed)).toBe(false)
    expect(found.has(plain)).toBe(false)
  })
})
