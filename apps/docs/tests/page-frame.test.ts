import { Editor } from '@tiptap/core'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import { describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { frameGroups } from '../src/renderer/editor/frame-group'

const frame = (text: string, attrs = 'w:x="1500" w:y="2100"', indent = 0) =>
  `<w:p><w:pPr><w:framePr w:w="3000" ${attrs}/><w:ind w:left="${indent}"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`

const picture = (top: number) =>
  `<w:pict><v:shape style="position:absolute;margin-left:30pt;margin-top:${top}pt;z-index:-1;` +
  'width:120pt;height:21pt;mso-position-horizontal:absolute;mso-position-horizontal-relative:page;' +
  'mso-position-vertical:absolute;mso-position-vertical-relative:page"><v:imagedata r:id="rId10"/></v:shape></w:pict>'

describe('page-positioned paragraphs and their VML grid', () => {
  it('keeps one editable paragraph per member and one protected node per grid across edits', async () => {
    const grid = `<w:p><w:r>${picture(20)}${picture(40)}<w:br w:type="page"/></w:r></w:p>`
    const source = await buildDocx({
      bodyXml: frame('First') + frame('Second', undefined, 300) + grid + frame('Next'),
      withImage: true,
    })
    const parsed = await parseDocx(source)
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    try {
      const root = editor.view.dom
      const frames = root.querySelectorAll<HTMLElement>('.doc-frame-anchor > .doc-para-frame')
      expect(frames).toHaveLength(3)
      expect(frames[0].dataset.pageRelFrom).toBe('page')
      expect(frames[1].parentElement!.style.getPropertyValue('--frame-width')).toBe('135.00pt')
      expect(frameGroups(editor.state.doc).map((g) => g.members.length)).toEqual([2])
      expect(root.querySelectorAll('.doc-img-float')).toHaveLength(1)
      expect(root.querySelectorAll('.doc-img-wrap[data-page-rel-v="1"]')).toHaveLength(2)
      expect(root.querySelectorAll('.doc-field-pagebreak')).toHaveLength(1)
      const save = () =>
        saveDocx(parsed, pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks).saveBlocks)
      expect(await save()).toEqual(source)
      editor.commands.insertContentAt(1, 'Edited ')
      const reopened = await parseDocx(await save())
      expect(reopened.blocks[0].runs?.map((r) => r.text).join('')).toBe('Edited First')
      expect(reopened.blocks[0].format?.frame).toMatchObject({
        pagePositioned: true,
        xTwips: 1500,
        yTwips: 2100,
      })
      const grids = reopened.blocks.filter((b) => b.type === 'image')
      expect(grids).toHaveLength(1)
      expect(grids[0].originalXml).toBe(parsed.blocks[2].originalXml)
      expect(grids[0].vmlExtraPictures).toHaveLength(1)
      expect(grids[0].fieldDisplay?.kind).toBe('pageBreak')
    } finally {
      editor.destroy()
    }
  })

  it('distinguishes zero coordinates from missing offsets and leaves flowing frames alone', async () => {
    const attrs = [
      'w:x="0" w:y="0"',
      'w:x="0" w:y="0" w:vAnchor="page" w:wrap="none"',
      '',
      'w:x="200"',
      'w:x="200" w:y="300" w:wrap="around"',
      'w:x="200" w:y="300" w:vAnchor="text"',
      'w:x="200" w:y="300" w:xAlign="center"',
      'w:x="200" w:y="300" w:h="500" w:hRule="exact"',
      'w:x="200" w:y="300" w:dropCap="drop" w:lines="3"',
      'w:x="200" w:y="300" w:hAnchor="margin"',
    ]
    const doc = await parseDocx(
      await buildDocx({ bodyXml: attrs.map((a) => frame('X', a)).join('') }),
    )
    expect(
      doc.blocks
        .filter((b) => b.type === 'paragraph')
        .map((b) => !!b.format?.frame?.pagePositioned),
    ).toEqual([true, true, false, false, false, false, false, false, false, false])
  })
})
