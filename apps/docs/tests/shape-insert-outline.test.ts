import { Editor } from '@tiptap/core'
import { describe, expect, it } from 'vitest'
import { parseDocx, type TextboxDisplay } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { insertShapeAt } from '../src/renderer/components/ribbon-tabs'
import { blocksToPmDoc } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'

// a 2007-style theme: the line style a gallery shape's a:lnRef idx 2 names is 2pt wide
const WIDE_THEME =
  '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements>' +
  '<a:clrScheme name="t"><a:dk1><a:srgbClr val="000000"/></a:dk1></a:clrScheme>' +
  '<a:fmtScheme><a:lnStyleLst><a:ln w="9525"/><a:ln w="25400"/><a:ln w="38100"/>' +
  '</a:lnStyleLst></a:fmtScheme></a:themeElements></a:theme>'

describe('outline of a shape inserted from the gallery', () => {
  it('is drawn at the width the saved shape reopens with, whatever the theme', async () => {
    const parsed = await parseDocx(await buildDocx({ bodyXml: '<w:p/>' }))
    const element = document.createElement('div')
    document.body.appendChild(element)
    const editor = new Editor({
      element,
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    insertShapeAt(editor, 'ellipse')
    let attrs: Record<string, unknown> | null = null
    editor.state.doc.descendants((node) => {
      if (node.type.name === 'docProtected' && node.attrs.textboxes) attrs = node.attrs
      return true
    })
    const inserted = (attrs!.textboxes as TextboxDisplay[])[0]
    expect(inserted.borderWidthPx).toBe(1.33)

    const reopen = async (themeXml?: string) => {
      const extraParts = themeXml
        ? [
            {
              path: 'word/theme/theme1.xml',
              xml: themeXml,
              contentType: 'application/vnd.openxmlformats-officedocument.theme+xml',
            },
          ]
        : undefined
      const doc = await parseDocx(await buildDocx({ bodyXml: String(attrs!.genXml), extraParts }))
      return doc.blocks[0].textboxes![0]
    }
    expect((await reopen()).borderWidthPx).toBe(inserted.borderWidthPx)
    expect((await reopen(WIDE_THEME)).borderWidthPx).toBe(inserted.borderWidthPx)
    expect((await reopen()).borderColor).toBe(inserted.borderColor)
    editor.destroy()
    element.remove()
  })
})
