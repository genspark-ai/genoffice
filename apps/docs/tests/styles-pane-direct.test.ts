import { afterEach, describe, expect, it } from 'vitest'
import { Editor, type JSONContent } from '@tiptap/core'
import type { StyleInfo } from '@genoffice/docx-engine'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { directFormatting } from '../src/renderer/editor/direct-format'
import { cutByGaps, layGuides, styleGuideNumbers } from '../src/renderer/components/StyleGuides'
import { setModuleLang, t } from '../src/renderer/i18n/locale'

const style = (styleId: string, display: StyleInfo['display'], more: Partial<StyleInfo> = {}) =>
  [
    styleId,
    { styleId, name: styleId, type: 'paragraph', qFormat: true, display, ...more } as StyleInfo,
  ] as const
const STYLES = new Map([
  style('Normal', {}, { isDefault: true }),
  style('Heading1', { sizeHalfPoints: 32, bold: true, align: 'center' }, { headingLevel: 1 }),
  style('Quote', { italic: true, spaceBeforeTwips: 200 }),
  style('Strong', { bold: true }, { type: 'character' }),
])
const DEFAULTS = { sizeHalfPoints: 22, asciiFont: 'Aptos', eastAsiaFont: 'DengXian' }

setModuleLang('en')
const editors: Editor[] = []
afterEach(() => editors.splice(0).forEach((e) => e.destroy()))

function open(content: JSONContent[]): Editor {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: { type: 'doc', content },
  })
  editors.push(editor)
  return editor
}
const para = (
  attrs: Record<string, unknown>,
  ...runs: [string, Record<string, unknown>?, ...string[]][]
): JSONContent => ({
  type: 'docParagraph',
  attrs,
  content: runs.map(([text, run, ...marks]) => ({
    type: 'text',
    text,
    marks: [
      ...marks.map((type) => ({ type })),
      ...(run ? [{ type: 'docTextStyle', attrs: run }] : []),
    ],
  })),
})
const read = (editor: Editor) => directFormatting(editor.state, STYLES, DEFAULTS, t)
const at = (content: JSONContent, pos = 2) => {
  const editor = open([content])
  editor.commands.setTextSelection(pos)
  return read(editor)
}

describe('direct formatting in the Styles pane', () => {
  it('names nothing for text as its style has it', () => {
    expect(at(para({}, ['plain']))).toEqual([])
    expect(
      at(para({}, ['same', { sizeHalfPoints: 22, fontAscii: 'Aptos', font: 'DengXian' }])),
    ).toEqual([])
    expect(at(para({ styleId: 'Heading1', align: 'center' }, ['head', {}, 'bold']))).toEqual([])
    expect(at(para({}, ['strong', { styleId: 'Strong' }, 'bold']))).toEqual([])
  })

  it('names the font set by hand', () => {
    expect(at(para({}, ['\u4e2d\u6587', { font: 'SimSun' }]))).toEqual(['SimSun'])
    expect(at(para({}, ['both', { font: 'SimSun', fontAscii: 'Arial' }]))).toEqual([
      'Arial',
      'SimSun',
    ])
  })

  it('names size, weight and the paragraph settings', () => {
    expect(
      at(para({ align: 'right', spaceBefore: 120 }, ['x y', { sizeHalfPoints: 28 }, 'bold'])),
    ).toEqual(['14 pt', 'Bold', 'Right', 'Space before 6 pt'])
  })

  it('names what is switched off against the style', () => {
    expect(at(para({ styleId: 'Heading1' }, ['thin', { boldOff: true }]))).toEqual(['Not Bold'])
    expect(at(para({ styleId: 'Quote' }, ['up', { italicOff: true }]))).toEqual(['Not Italic'])
    expect(at(para({}, ['thin', { boldOff: true }]))).toEqual([])
  })

  it('names what a whole selection shares', () => {
    const editor = open([
      para({ align: 'center' }, ['one', {}, 'bold', 'italic']),
      para({ align: 'center' }, ['two', {}, 'bold']),
    ])
    editor.commands.selectAll()
    expect(read(editor)).toEqual(['Bold', 'Centered'])
  })

  it('follows a format switched on before typing', () => {
    const editor = open([para({}, ['x'])])
    editor.commands.setTextSelection(2)
    editor.commands.toggleMark('bold')
    expect(read(editor)).toEqual(['Bold'])
  })
})

describe('styles guides', () => {
  it('numbers the paragraph styles in use down the list', () => {
    const editor = open([
      para({ styleId: 'Quote' }, ['q', { styleId: 'Strong' }]),
      para({}, ['n']),
      para({ styleId: 'Lost' }, ['?']),
    ])
    const numbers = styleGuideNumbers(editor.state.doc, STYLES)
    expect([...numbers]).toEqual([
      ['Normal', 1],
      ['Quote', 2],
      ['Lost', 3],
    ])
  })

  it('leaves the gap between two pages free', () => {
    expect(cutByGaps(0, 300, [{ top: 100, bottom: 180 }])).toEqual([
      { top: 0, bottom: 100 },
      { top: 180, bottom: 300 },
    ])
    expect(cutByGaps(0, 100, [{ top: 200, bottom: 280 }])).toEqual([{ top: 0, bottom: 100 }])
    expect(cutByGaps(0, 100, [{ top: 0, bottom: 40 }])).toEqual([{ top: 40, bottom: 100 }])
  })

  it('sets cells side by side beside each other, and one style once', () => {
    const cell = (n: number, bottom: number) => ({ n, x: 50, top: 0, bottom, first: true })
    expect(layGuides([cell(1, 20), cell(2, 20), cell(1, 40)])).toEqual([
      { ...cell(1, 40), lane: 0 },
      { ...cell(2, 20), lane: 1 },
    ])
  })
})
