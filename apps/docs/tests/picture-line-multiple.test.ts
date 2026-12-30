/**
 * A picture-only paragraph under an auto line multiple is the picture extent
 * plus (m - 1) x the paragraph mark's single line below it (Word probe: Calibri
 * 11 mark, line=259 -> 1.2pt, line=360 -> 6.72pt, independent of the picture
 * height; Verdana 10 line=360 -> 6.1pt). A leading tab the picture cannot share
 * the line with keeps a full text line of its own.
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { Editor } from '@tiptap/core'
import { parseDocx } from '@genoffice/docx-engine'
import { describe, expect, it } from 'vitest'
import {
  buildDocx,
  IMAGE_PARAGRAPH_XML,
} from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { lineHeightFactor } from '../src/renderer/text-layout/font-rules'

;(globalThis as { CSS?: unknown }).CSS ??= { escape: (s: string) => s }

async function open(bodyXml: string) {
  const parsed = await parseDocx(await buildDocx({ bodyXml, withImage: true }))
  return new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
}

const withPPr = (pPr: string, runs = '') =>
  IMAGE_PARAGRAPH_XML.replace('<w:p>', `<w:p>${pPr}${runs}`)

/** the paragraph a picture is alone in */
const pictureLine = (editor: Editor): HTMLElement => {
  expect(editor.view.dom.querySelector('.doc-protected')).toBeNull()
  const line = editor.view.dom.querySelector<HTMLElement>('p.doc-p-pic-one')!
  expect(line.classList.contains('doc-p-pic')).toBe(true)
  expect(line.querySelectorAll('img.doc-inline-img')).toHaveLength(1)
  return line
}

describe('picture paragraph line multiple', () => {
  it('carries the direct auto multiple and the mark font metrics on the paragraph', async () => {
    const editor = await open(
      withPPr(
        '<w:pPr><w:spacing w:line="360" w:lineRule="auto"/>' +
          '<w:rPr><w:rFonts w:ascii="Verdana"/><w:sz w:val="20"/></w:rPr></w:pPr>',
      ),
    )
    const line = pictureLine(editor)
    expect(line.style.getPropertyValue('--doc-line-mult')).toBe('1.5')
    // a direct rule beats a style-level exact/atLeast pin
    expect(line.style.getPropertyValue('--doc-line-fixed')).toBe('0')
    expect(Number(line.style.getPropertyValue('--doc-line-factor'))).toBe(
      lineHeightFactor('Verdana'),
    )
    expect(line.style.fontSize).toBe('10pt')
    editor.destroy()
  })

  it('the face and size of the picture run size the extra before the mark does', async () => {
    const editor = await open(
      withPPr(
        '<w:pPr><w:spacing w:line="360" w:lineRule="auto"/>' +
          '<w:rPr><w:rFonts w:ascii="Verdana"/><w:sz w:val="20"/></w:rPr></w:pPr>',
      ).replace(
        '<w:r><w:drawing>',
        '<w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="28"/></w:rPr><w:drawing>',
      ),
    )
    const line = pictureLine(editor)
    expect(Number(line.style.getPropertyValue('--doc-line-factor'))).toBe(
      lineHeightFactor('Calibri'),
    )
    expect(line.style.fontSize).toBe('14pt')
    editor.destroy()
  })

  it('an explicit single pins the multiple to 1; a direct fixed rule takes the line-fixed class, which gets no extra', async () => {
    const single = await open(withPPr('<w:pPr><w:spacing w:line="240" w:lineRule="auto"/></w:pPr>'))
    expect(pictureLine(single).style.getPropertyValue('--doc-line-mult')).toBe('1')
    single.destroy()

    const exact = await open(withPPr('<w:pPr><w:spacing w:line="300" w:lineRule="exact"/></w:pPr>'))
    const line = pictureLine(exact)
    expect(line.classList.contains('doc-lh-fixed')).toBe(true)
    expect(line.style.getPropertyValue('--doc-line-mult')).toBe('')
    expect(line.style.lineHeight).toBe('15pt')
    exact.destroy()
  })

  it('the mark follows its Latin face; an East Asian face counts only when it is the sole one', async () => {
    const cases: [string, number][] = [
      ['w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="SimSun"', lineHeightFactor('Calibri')],
      ['w:eastAsia="SimSun"', lineHeightFactor('SimSun')],
    ]
    for (const [fonts, expected] of cases) {
      const editor = await open(withPPr(`<w:pPr><w:rPr><w:rFonts ${fonts}/></w:rPr></w:pPr>`))
      expect(Number(pictureLine(editor).style.getPropertyValue('--doc-line-factor'))).toBe(expected)
      editor.destroy()
    }
  })

  it('a style-level exact/atLeast rule (--doc-line-fixed) pins the multiple to 1 in CSS', () => {
    const css = readFileSync(join(__dirname, '../src/renderer/styles.css'), 'utf8')
    const one = /\.doc-page \.doc-p-pic-one:not\(\.doc-lh-fixed\) \{([^}]*)\}/.exec(css)![1]
    expect(one).toMatch(
      /--doc-pic-mult: calc\(1 \+ \(var\(--doc-line-mult, 1\) - 1\) \* \(1 - var\(--doc-line-fixed, 0\)\)\)/,
    )
    expect(one).toMatch(/--doc-pic-extra: calc\(\(var\(--doc-pic-mult\) - 1\)/)
    expect(one).toMatch(/--doc-pic-room-t: var\(--doc-pic-effect-t, 0px\)/)
    expect(one).toMatch(
      /--doc-pic-room-b: calc\(var\(--doc-pic-effect-b, 0px\) \+ var\(--doc-pic-extra\)\)/,
    )
    // the room is the padding of the line, and a line-fixed paragraph gets none
    const room = /\.doc-page \.doc-p-pic:not\(\.doc-lh-fixed\) \{([^}]*)\}/.exec(css)![1]
    expect(room).toMatch(/padding-top: var\(--doc-pic-room-t\)/)
    expect(room).toMatch(/padding-bottom: var\(--doc-pic-room-b\)/)
    // the floating picture block keeps the same rule
    const block = /\.doc-protected\[data-doc-protected='image'\]\.doc-img-para \{([^}]*)\}/.exec(
      css,
    )![1]
    expect(block).toMatch(
      /--doc-pic-mult: calc\(1 \+ \(var\(--doc-line-mult, 1\) - 1\) \* \(1 - var\(--doc-line-fixed, 0\)\)\)/,
    )
    expect(block).toMatch(/--doc-pic-extra: calc\(\(var\(--doc-pic-mult\) - 1\)/)
    const span = /\.doc-image-leading-space \{([^}]*)\}/.exec(css)![1]
    expect(span).toMatch(/var\(--doc-pic-mult, var\(--doc-line-mult, 1\)\)/)
  })

  it('leaves an undeclared paragraph to the document multiple', async () => {
    const editor = await open(IMAGE_PARAGRAPH_XML)
    const line = pictureLine(editor)
    expect(line.style.getPropertyValue('--doc-line-mult')).toBe('')
    expect(line.style.getPropertyValue('--doc-line-fixed')).toBe('')
    editor.destroy()
  })

  it('adds the effectExtent on top of the multiple extra', async () => {
    const editor = await open(
      IMAGE_PARAGRAPH_XML.replace(
        '<wp:extent cx="914400" cy="914400"/>',
        '<wp:extent cx="914400" cy="914400"/><wp:effectExtent l="0" t="0" r="0" b="6985"/>',
      ),
    )
    const line = pictureLine(editor)
    expect(line.style.getPropertyValue('--doc-pic-effect-b')).toBe('0.73px')
    expect(line.style.getPropertyValue('--doc-pic-effect-t')).toBe('')
    // no inline padding: the typed-grid whole-cell padding rule must stay on top
    expect(line.style.paddingBottom).toBe('')
    expect(line.style.paddingTop).toBe('')
    editor.destroy()
  })

  it('a leading tab the picture cannot share the line with makes it a line of text', async () => {
    for (const tab of ['<w:tab/>', '<w:tab></w:tab>']) {
      const editor = await open(withPPr('', `<w:r>${tab}</w:r>`))
      const line = editor.view.dom.querySelector<HTMLElement>('p')!
      expect(editor.state.doc.child(0).textContent).toBe('\t')
      expect(editor.state.doc.child(0).lastChild?.type.name).toBe('docInlineImage')
      expect(line.classList.contains('doc-p-pic')).toBe(false)
      expect(line.classList.contains('doc-p-pic-one')).toBe(false)
      editor.destroy()
    }
  })
})
