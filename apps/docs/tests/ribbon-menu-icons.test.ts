/** Home > Underline and Home > Borders, in the order and with the glyphs their rows show */
import { describe, expect, it } from 'vitest'
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import { parseDocx } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { Ribbon } from '../src/renderer/components/Ribbon'
import { computeFormatState } from '../src/renderer/components/ribbon-format-state'
import { blocksToPmDoc } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { SHAPE_DASHES } from '../src/renderer/editor/shape-style'
import { insertShapeAt } from '../src/renderer/components/ribbon-tabs'
import { t } from '../src/renderer/i18n/locale'
import { ribbonProps } from './helpers/ribbon-props'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

const PARAGRAPH = '<w:p><w:r><w:t>Body text</w:t></w:r></w:p>'
const TABLE =
  '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>' +
  `<w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${PARAGRAPH}</w:tc></w:tr></w:tbl>`

const PICTURE =
  '<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
  '<wp:extent cx="952500" cy="476250"/><wp:docPr id="1" name="Picture 1"/>' +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="Picture 1"/><pic:cNvPicPr/></pic:nvPicPr>' +
  '<pic:blipFill><a:blip r:embed="rId10"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="476250"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
  '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'

async function mount(bodyXml: string) {
  const parsed = await parseDocx(await buildDocx({ bodyXml, withImage: true }))
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  let text = 0
  editor.state.doc.descendants((node, at) => {
    if (node.isText && !text) text = at
  })
  editor.commands.setTextSelection(text + 1)
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root = createRoot(container)
  const commands: string[] = []
  const render = () =>
    act(() =>
      root.render(
        createElement(Ribbon, {
          ...ribbonProps(editor, computeFormatState(editor)),
          onCommand: (id: string) => commands.push(id),
        } as never),
      ),
    )
  render()
  const tab = (label: string) =>
    act(() =>
      [...container.querySelectorAll<HTMLButtonElement>('button')]
        .find((button) => button.textContent?.trim() === label)!
        .click(),
    )
  const open = (label: string): HTMLButtonElement[] => {
    const buttons = [
      ...container.querySelectorAll<HTMLButtonElement>(
        `.ribbon-body [aria-label="${label}"], .ribbon-body .rb-big[data-tip="${label}"]`,
      ),
    ]
    act(() => buttons.at(-1)!.click())
    return [...container.querySelectorAll<HTMLButtonElement>('[data-rb-panel] button')]
  }
  const close = () => {
    act(() => root.unmount())
    container.remove()
    editor.destroy()
  }
  return { editor, open, tab, render, commands, close }
}

describe('the menus that show what they do', () => {
  it('Underline draws its eight lines, then words only', async () => {
    const { open, close } = await mount(PARAGRAPH)
    const rows = open(t('appUnderline'))
    expect(rows.map((row) => row.dataset.line)).toEqual([
      'single',
      'double',
      'thick',
      'dotted',
      'dash',
      'dotDash',
      'dotDotDash',
      'wave',
      undefined,
    ])
    for (const row of rows) {
      expect(row.querySelector('svg')).not.toBeNull()
      expect(row.getAttribute('aria-label') ?? row.textContent).toBeTruthy()
    }
    close()
  })

  it('Borders greys what only cells have while the caret is in a paragraph', async () => {
    const { editor, open, close } = await mount(PARAGRAPH)
    const rows = open(t('ribbonParagraphBorders'))
    expect(rows).toHaveLength(15)
    for (const row of rows) expect(row.querySelector('svg')).not.toBeNull()
    expect(rows.filter((row) => row.disabled).map((row) => row.dataset.border)).toEqual([
      'inner',
      'insideH',
      'insideV',
      'tl2br',
      'tr2bl',
    ])
    act(() => rows.find((row) => row.dataset.border === 'outer')!.click())
    expect(editor.getAttributes('docParagraph').borders).toBe('tblr')
    close()
  })

  it('Drop Cap marks the one in use and ends with its options', async () => {
    const { editor, open, tab, render, commands, close } = await mount(PARAGRAPH)
    tab(t('ribbonTabInsert'))
    let rows = open(t('ribbonDropCap'))
    expect(rows).toHaveLength(4)
    for (const row of rows) expect(row.querySelector('svg')).not.toBeNull()
    expect(rows.map((row) => row.className === 'active')).toEqual([true, false, false, false])
    act(() => rows[3].click())
    expect(commands).toEqual(['format-drop-cap'])
    editor.commands.updateAttributes('docParagraph', {
      dropCap: JSON.stringify({ type: 'margin', lines: 3 }),
    })
    render()
    rows = open(t('ribbonDropCap'))
    expect(rows.map((row) => row.className === 'active')).toEqual([false, false, true, false])
    close()
  })

  it('Borders offers every line inside a table', async () => {
    const { open, close } = await mount(TABLE + PARAGRAPH)
    const rows = open(t('ribbonParagraphBorders'))
    expect(rows.filter((row) => row.dataset.border && row.disabled)).toEqual([])
    close()
  })

  it('Position shows the nine places as pages and ends with the layout options', async () => {
    const { editor, open, tab, render, commands, close } = await mount(PICTURE + PARAGRAPH)
    let picture = -1
    editor.state.doc.descendants((node, at) => {
      if (picture < 0 && (node.type.name === 'docInlineImage' || node.attrs.blockType === 'image'))
        picture = at
    })
    editor.view.dispatch(
      editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, picture)),
    )
    render()
    tab(t('ribbonTabLayout'))
    const rows = open(t('ribbonPosition'))
    expect(rows).toHaveLength(11)
    expect(rows[0].className).toContain('active')
    const drawn = rows.slice(1, 10).map((row) => {
      const spot = row.querySelector('.pos-picture')!
      return [Number(spot.getAttribute('x')), Number(spot.getAttribute('y'))]
    })
    // across within a row, down from row to row
    for (let i = 0; i < 9; i++) {
      if (i % 3) expect(drawn[i][0]).toBeGreaterThan(drawn[i - 1][0])
      if (i > 2) expect(drawn[i][1]).toBeGreaterThan(drawn[i - 3][1])
    }
    expect(new Set(rows.map((row) => row.getAttribute('aria-label') ?? row.textContent)).size).toBe(
      11,
    )
    expect(rows[10].disabled).toBe(false)
    act(() => rows[10].click())
    expect(commands).toEqual(['picture-size-position'])
    close()
  })

  it('Wrap Text and Rotate end with the options of the selected picture', async () => {
    const { editor, open, tab, render, commands, close } = await mount(PICTURE + PARAGRAPH)
    let picture = -1
    editor.state.doc.descendants((node, at) => {
      if (picture < 0 && (node.type.name === 'docInlineImage' || node.attrs.blockType === 'image'))
        picture = at
    })
    editor.view.dispatch(
      editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, picture)),
    )
    render()
    tab(t('ribbonTabLayout'))
    for (const [menu, last] of [
      ['ribbonWrapText', 'ribbonMoreLayoutOptions'],
      ['ribbonArrangeRotate', 'ribbonMoreRotationOptions'],
    ] as const) {
      const row = open(t(menu)).at(-1)!
      expect(row.textContent).toBe(t(last))
      expect(row.disabled).toBe(false)
      act(() => row.click())
    }
    expect(commands).toEqual(['picture-size-position', 'picture-size-position'])
    close()
  })

  it('the symbols end with the way to all of them', async () => {
    const { open, tab, commands, close } = await mount(PARAGRAPH)
    tab(t('ribbonTabInsert'))
    const row = open(t('ribbonSymbolTip')).at(-1)!
    expect(row.textContent).toBe(t('ribbonMoreSymbols'))
    act(() => row.click())
    expect(commands).toEqual(['insert-advanced-symbol'])
    close()
  })

  it('Page Number opens the places of the page, then the caret', async () => {
    const { open, tab, commands, close } = await mount(PARAGRAPH)
    tab(t('ribbonTabInsert'))
    const rows = open(t('ribbonPageNumber'))
    const places = [...document.querySelectorAll<HTMLElement>('.page-number-menu [data-place]')]
    expect(places.map((place) => place.querySelector('.chart-menu-label')!.textContent)).toEqual([
      t('ribbonPnMenuTop'),
      t('ribbonPnMenuBottom'),
    ])
    expect(places.map((place) => place.querySelectorAll('button').length)).toEqual([3, 3])
    expect(rows.slice(6).map((row) => row.textContent)).toEqual([
      t('ribbonHfPnCurrent'),
      t('ribbonPnFormat'),
      t('ribbonPnRemove'),
    ])
    act(() => rows[4].click())
    const again = open(t('ribbonPageNumber'))
    act(() => again[6].click())
    expect(commands).toEqual(['page-number', 'insert-field'])
    close()
  })

  it('Shape Outline and Shape Fill open their choices under the colours', async () => {
    for (const [prst, hasEnds] of [
      ['ellipse', false],
      ['line', true],
    ] as const) {
      const { editor, open, tab, render, commands, close } = await mount(PARAGRAPH)
      insertShapeAt(editor, prst)
      editor.state.doc.descendants((node, at) => {
        if (node.attrs.textboxes)
          editor.view.dispatch(
            editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, at)),
          )
      })
      render()
      tab(t('ribbonTabShapeFormat'))
      let rows = open(t('ribbonShapeOutlineTip'))
      const dashes = rows.filter((row) => row.dataset.dash)
      expect(dashes.map((row) => row.dataset.dash)).toEqual([...SHAPE_DASHES])
      expect(dashes.map((row) => row.className === 'active').indexOf(true)).toBe(0)
      expect(rows.filter((row) => row.dataset.arrows)).toHaveLength(hasEnds ? 4 : 0)
      act(() => dashes[3].click())
      expect(commands).toEqual(['shape-outline-dash'])
      if (!hasEnds) {
        rows = open(t('ribbonShapeFillTip'))
        const gradients = rows.filter((row) => row.dataset.gradient)
        expect(gradients).toHaveLength(30)
        act(() => gradients[0].click())
        expect(commands.at(-1)).toBe('shape-fill-gradient')
      }
      close()
    }
  })
})
