import { describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { parseDocx, saveDocx, type TextboxDisplay } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { textboxEditorsIn } from '../src/renderer/editor/active-editor'
import { insertTextboxAt } from '../src/renderer/components/ribbon-tabs'
import { editorExtensions } from '../src/renderer/editor/extensions'

const TXBX_CONTENT =
  '<w:txbxContent>' +
  '<w:p><w:pPr><w:spacing w:line="312" w:lineRule="auto" w:before="211"/>' +
  '<w:ind w:left="180" w:right="90"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Courier New"/><w:color w:val="415461"/></w:rPr>' +
  '<w:t>**Current date:** {Month}</w:t></w:r></w:p>' +
  '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>CRITICAL</w:t></w:r></w:p>' +
  '</w:txbxContent>'

const TEXTBOX_PARAGRAPH =
  '<w:p><w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
  '<mc:Choice Requires="wps"><w:drawing>' +
  '<wp:anchor behindDoc="1" simplePos="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/><wp:extent cx="6038850" cy="1704975"/>' +
  '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="6038850" cy="1704975"/></a:xfrm>' +
  '<a:solidFill><a:srgbClr val="F5F5F5"/></a:solidFill></wps:spPr>' +
  '<wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/>' +
  `<wps:txbx>${TXBX_CONTENT}</wps:txbx></wps:wsp>` +
  '</a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice>' +
  '<mc:Fallback><w:pict>' +
  '<v:rect xmlns:v="urn:schemas-microsoft-com:vml" id="box1" style="position:absolute">' +
  `<v:textbox>${TXBX_CONTENT}</v:textbox></v:rect>` +
  '</w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>'

async function openTextboxDoc() {
  const parsed = await parseDocx(
    await buildDocx({
      bodyXml: `<w:p><w:r><w:t>Leading text</w:t></w:r></w:p>${TEXTBOX_PARAGRAPH}`,
    }),
  )
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
  })
  editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
  return { editor, parsed }
}

/** locate the protected textbox node in the outer document */
function textboxNodePos(editor: Editor): number {
  let pos = -1
  editor.state.doc.descendants((node, p) => {
    if (pos !== -1) return false
    if (node.type.name === 'docProtected' && node.attrs.textboxes) pos = p
    return pos === -1
  })
  expect(pos).toBeGreaterThanOrEqual(0)
  return pos
}

/** simulate a rich sub-editor commit: rewrite one paragraph's runs in node attrs */
function editTextboxPara(
  editor: Editor,
  paraIndex: number,
  runs: TextboxDisplay['paras'][number]['runs'],
) {
  const pos = textboxNodePos(editor)
  const node = editor.state.doc.nodeAt(pos)!
  const boxes = node.attrs.textboxes as TextboxDisplay[]
  const next = boxes.map((box) => ({
    ...box,
    paras: box.paras.map((para, i) => (i === paraIndex ? { ...para, runs } : para)),
  }))
  editor.view.dispatch(
    editor.state.tr.setNodeMarkup(pos, undefined, { ...node.attrs, textboxes: next }),
  )
}

describe('text box rich-text edit and save', () => {
  it('mounts a rich sub-editor inside each rendered box', async () => {
    const { editor } = await openTextboxDoc()
    const subDom = editor.view.dom.querySelector('.doc-textbox .doc-textbox-editor')
    expect(subDom).not.toBeNull()
    expect(subDom?.getAttribute('contenteditable')).toBe('false')
    subDom
      ?.closest('.doc-textbox')
      ?.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, button: 0 }))
    expect(subDom?.getAttribute('contenteditable')).toBe('true')
    expect(subDom?.textContent).toContain('**Current date:** {Month}')
    expect(subDom?.textContent).toContain('CRITICAL')
    const box = subDom?.closest('.doc-textbox') as HTMLElement
    const firstPara = box.querySelector('.doc-textbox-para') as HTMLElement
    expect(box.getAttribute('style')).toContain('padding:0px 0px 0px 0px')
    // 1.3 multiple now rides the shared grid/factor machinery (typed-grid
    // docs snap it; elsewhere it resolves to factor x 1.3)
    expect(firstPara.style.lineHeight).toBe(
      'var(--doc-line-max, calc(var(--doc-line-factor,1.2) * 1.3))',
    )
    expect(firstPara.style.marginTop).toBe('10.55pt')
    expect(firstPara.style.getPropertyValue('margin-inline-start')).toBe('9pt')
    expect(firstPara.style.getPropertyValue('margin-inline-end')).toBe('4.5pt')
    editor.destroy()
  })

  it('untouched textbox saves as original (byte-stable)', async () => {
    const { editor, parsed } = await openTextboxDoc()
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    expect(plan.changedCount).toBe(0)
    expect(plan.saveBlocks.every((b) => b.kind === 'original')).toBe(true)
    editor.destroy()
  })

  it('persists an auto-grown textbox height without changing its width', async () => {
    const { editor, parsed } = await openTextboxDoc()
    const pos = textboxNodePos(editor)
    const node = editor.state.doc.nodeAt(pos)!
    const boxes = node.attrs.textboxes as TextboxDisplay[]
    const originalHeight = boxes[0].heightPx!
    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(pos, undefined, {
        ...node.attrs,
        textboxes: boxes.map((box, index) =>
          index === 0 ? { ...box, heightPx: originalHeight + 80 } : box,
        ),
      }),
    )

    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    expect(plan.changedCount).toBe(1)
    const reparsed = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
    const resized = reparsed.blocks.find((block) => block.textboxes)?.textboxes?.[0]
    expect(resized?.heightPx).toBe(originalHeight + 80)
    expect(resized?.widthPx).toBe(boxes[0].widthPx)
    editor.destroy()
  })

  it('persists a resize of an auto-fit textbox as a fixed height', async () => {
    const autoFitXml = TEXTBOX_PARAGRAPH.replace(
      '<wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/>',
      '<wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"><a:spAutoFit/></wps:bodyPr>',
    )
    const parsed = await parseDocx(
      await buildDocx({ bodyXml: `<w:p><w:r><w:t>Leading text</w:t></w:r></w:p>${autoFitXml}` }),
    )
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
    })
    editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
    const pos = textboxNodePos(editor)
    const node = editor.state.doc.nodeAt(pos)!
    const boxes = node.attrs.textboxes as TextboxDisplay[]
    expect(boxes[0].heightPx).toBeUndefined() // autofit carries no fixed height
    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(pos, undefined, {
        ...node.attrs,
        textboxes: [{ ...boxes[0], heightPx: 240, minHeightPx: 240 }],
      }),
    )

    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    expect(plan.changedCount).toBe(1)
    const reparsed = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
    const resized = reparsed.blocks.find((block) => block.textboxes)?.textboxes?.[0]
    expect(resized?.heightPx).toBe(240)
    expect(resized?.widthPx).toBe(boxes[0].widthPx)
    editor.destroy()
  })

  it('edited textbox paragraph saves as a patched XML block and re-parses with the new text', async () => {
    const { editor, parsed } = await openTextboxDoc()
    editTextboxPara(editor, 0, [
      { text: '**Current date:** July 21, 2026', font: 'Courier New', color: '415461' },
    ])

    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    expect(plan.changedCount).toBe(1)
    expect(plan.saveBlocks.find((b) => b.kind === 'xml')).toBeDefined()

    const saved = await saveDocx(parsed, plan.saveBlocks)
    const reparsed = await parseDocx(saved)
    const box = reparsed.blocks.find((b) => b.textboxes)?.textboxes?.[0]
    expect(box?.paras.map((p) => p.runs.map((r) => r.text).join(''))).toEqual([
      '**Current date:** July 21, 2026',
      'CRITICAL',
    ])
    // styling survives the patch
    expect(box?.fill).toBe('F5F5F5')
    expect(box?.paras[0].runs[0]).toMatchObject({ font: 'Courier New', color: '415461' })
    expect(box?.paras[1].runs[0]).toMatchObject({ bold: true })
    editor.destroy()
  })

  it('rich formatting changes (color, bold, size) round-trip through the save patch', async () => {
    const { editor, parsed } = await openTextboxDoc()
    editTextboxPara(editor, 1, [
      { text: 'CRIT', bold: true, color: 'FF0000', sizeHalfPoints: 28 },
      { text: 'ICAL', italic: true },
    ])

    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    expect(plan.changedCount).toBe(1)

    const saved = await saveDocx(parsed, plan.saveBlocks)
    const reparsed = await parseDocx(saved)
    const box = reparsed.blocks.find((b) => b.textboxes)?.textboxes?.[0]
    // untouched first paragraph keeps its original styling
    expect(box?.paras[0].runs[0]).toMatchObject({
      text: '**Current date:** {Month}',
      font: 'Courier New',
      color: '415461',
    })
    expect(box?.paras[1].runs).toEqual([
      expect.objectContaining({ text: 'CRIT', bold: true, color: 'FF0000', sizeHalfPoints: 28 }),
      expect.objectContaining({ text: 'ICAL', italic: true }),
    ])
    // centered alignment survives (align is re-applied from the display model)
    expect(box?.paras[1].align).toBe('center')
    editor.destroy()
  })

  it('sub-editor edits commit into the model on the pre-save broadcast', async () => {
    const { editor, parsed } = await openTextboxDoc()
    const subDom = editor.view.dom.querySelector('.doc-textbox .doc-textbox-editor')
    // tiptap exposes the Editor instance on its root DOM element
    const sub = (subDom as (HTMLElement & { editor?: Editor }) | null)?.editor
    expect(sub).toBeDefined()

    // apply a rich edit exactly like the ribbon would (color the whole box)
    sub!.chain().selectAll().setMark('docTextStyle', { color: 'FF0000' }).run()
    window.dispatchEvent(new Event('ai-docs-commit-tables'))

    const pos = textboxNodePos(editor)
    const boxes = editor.state.doc.nodeAt(pos)!.attrs.textboxes as TextboxDisplay[]
    expect(boxes[0].paras[0].runs[0]).toMatchObject({ color: 'FF0000' })
    expect(boxes[0].paras[1].runs[0]).toMatchObject({ color: 'FF0000', bold: true })

    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    expect(plan.changedCount).toBe(1)
    const saved = await saveDocx(parsed, plan.saveBlocks)
    const reparsed = await parseDocx(saved)
    const box = reparsed.blocks.find((b) => b.textboxes)?.textboxes?.[0]
    expect(box?.paras[0].runs[0]).toMatchObject({ color: 'FF0000', font: 'Courier New' })
    expect(box?.paras[1].runs[0]).toMatchObject({ color: 'FF0000', bold: true })
    editor.destroy()
  })
})

const TEXTLESS_SHAPE_PARAGRAPH =
  '<w:p><w:r><w:drawing>' +
  '<wp:anchor behindDoc="0" simplePos="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/><wp:extent cx="1800000" cy="1080000"/>' +
  '<wp:wrapSquare wrapText="bothSides"/>' +
  '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  '<wps:cNvPr id="42" name="Star 42"/><wps:cNvSpPr/>' +
  '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1800000" cy="1080000"/></a:xfrm>' +
  '<a:prstGeom prst="star5"><a:avLst/></a:prstGeom>' +
  '<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></wps:spPr>' +
  '<wps:bodyPr rot="0"/></wps:wsp>' +
  '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>'

describe('text mode of a text box', () => {
  it('stays on through a press on a dialog or a menu, and ends with a press on the page', async () => {
    const { editor } = await openTextboxDoc()
    document.body.append(editor.view.dom)
    const [box] = textboxEditorsIn(editor.view.dom)
    expect(box.editor.isEditable).toBe(false)
    const press = (className: string) => {
      const el = document.createElement('div')
      el.className = className
      const button = el.appendChild(document.createElement('button'))
      document.body.append(el)
      button.dispatchEvent(new MouseEvent('mousedown', { bubbles: true }))
      el.remove()
    }
    for (const outside of ['modal-backdrop', 'modal', 'ctx-menu']) {
      box.setEditing(true)
      press(outside)
      expect(box.editor.isEditable).toBe(true)
      // what the dialog's Change does next
      const size = box.editor.state.doc.content.size
      box.editor.view.dispatch(box.editor.state.tr.insertText('x', 1))
      expect(box.editor.state.doc.content.size).toBe(size + 1)
    }
    press('page-canvas')
    expect(box.editor.isEditable).toBe(false)
    editor.destroy()
    document.body.replaceChildren()
  })
})

describe('first text on a textless shape', () => {
  it('typing into an imported textless shape injects a centered text body on save', async () => {
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml: `<w:p><w:r><w:t>Lead</w:t></w:r></w:p>${TEXTLESS_SHAPE_PARAGRAPH}`,
      }),
    )
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
    })
    editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)

    const pos = textboxNodePos(editor)
    const node = editor.state.doc.nodeAt(pos)!
    const boxes = node.attrs.textboxes as TextboxDisplay[]
    expect(boxes[0].readOnly).toBeUndefined()
    expect(boxes[0].shapeId).toBe('42')
    expect(boxes[0].txbxIndex).toBeUndefined()
    // an editable sub-editor mounts on the shape despite the missing txbx
    expect(editor.view.dom.querySelector('.doc-textbox .doc-textbox-editor')).not.toBeNull()
    // untouched shape still saves byte-stable
    expect(pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks).changedCount).toBe(0)

    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(pos, undefined, {
        ...node.attrs,
        textboxes: [
          {
            ...boxes[0],
            paras: [{ runs: [{ text: 'Star label', bold: true }], align: 'center' }],
          },
        ],
      }),
    )
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    expect(plan.changedCount).toBe(1)

    const reparsed = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
    const box = reparsed.blocks.find((b) => b.textboxes)?.textboxes?.[0]
    expect(box?.paras[0].runs[0]).toMatchObject({ text: 'Star label', bold: true })
    expect(box?.paras[0].align).toBe('center')
    expect(box?.vAlign).toBe('center')
    // the injected body is a normal patch target from now on
    expect(box?.txbxIndex).toBe(0)
    expect(box?.fill).toBe('4472C4')
    editor.destroy()
  })

  it('opening an empty ink box and committing changes nothing', async () => {
    const emptyBoxXml = TEXTLESS_SHAPE_PARAGRAPH.replace(
      '<wps:bodyPr rot="0"/>',
      '<wps:txbx><w:txbxContent><w:p/></w:txbxContent></wps:txbx><wps:bodyPr rot="0"/>',
    )
    const parsed = await parseDocx(
      await buildDocx({ bodyXml: `<w:p><w:r><w:t>Lead</w:t></w:r></w:p>${emptyBoxXml}` }),
    )
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
    })
    editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
    const pos = textboxNodePos(editor)
    const before = editor.state.doc.nodeAt(pos)!.attrs.textboxes as TextboxDisplay[]
    expect(before[0].paras).toEqual([])
    expect(before[0].txbxIndex).toBe(0)
    expect(before[0].readOnly).toBeUndefined()

    // the seeded empty sub-editor paragraph is not content: no dirty, no patch
    window.dispatchEvent(new Event('ai-docs-commit-tables'))
    const after = editor.state.doc.nodeAt(pos)!.attrs.textboxes as TextboxDisplay[]
    expect(after[0].paras).toEqual([])
    expect(pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks).changedCount).toBe(0)
    editor.destroy()
  })
})

describe('a new text box before anything is typed', () => {
  it('is not an edit: leaving it keeps its empty run, which the text controls of the ribbon go by', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
    })
    editor.commands.setContent({ type: 'doc', content: [{ type: 'docParagraph' }] })
    insertTextboxAt(editor)
    const pos = textboxNodePos(editor)
    const doc = editor.state.doc
    const dom = editor.view.nodeDOM(pos) as HTMLElement
    for (const entry of textboxEditorsIn(dom)) entry.commit()
    expect(editor.state.doc).toBe(doc)
    const [box] = doc.nodeAt(pos)!.attrs.textboxes as TextboxDisplay[]
    expect(box.paras[0].runs).toHaveLength(1)
    editor.destroy()
  })

  /** a text box holding `runs` in its first line, and the call that leaves it */
  function boxWith(runs: TextboxDisplay['paras'][number]['runs']) {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
    })
    editor.commands.setContent({ type: 'doc', content: [{ type: 'docParagraph' }] })
    insertTextboxAt(editor)
    const pos = textboxNodePos(editor)
    const node = editor.state.doc.nodeAt(pos)!
    const [box] = node.attrs.textboxes as TextboxDisplay[]
    const paras = [{ runs }, { runs: [{ text: 'tail' }] }]
    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(pos, undefined, {
        ...node.attrs,
        textboxes: [{ ...box, paras }],
      }),
    )
    const [entry] = textboxEditorsIn(editor.view.nodeDOM(pos) as HTMLElement)
    const stored = () =>
      (editor.state.doc.nodeAt(pos)!.attrs.textboxes as TextboxDisplay[])[0].paras[0].runs
    return { editor, entry, stored }
  }

  it.each([
    ['a plain empty run', [{ text: '' }]],
    ['a bold empty run', [{ text: '', bold: true }]],
    ['an empty run with a size', [{ text: '', sizeHalfPoints: 28 }]],
    ['an empty run kept as raw properties', [{ text: '', rawRPr: '<w:rPr><w:b/></w:rPr>' }]],
    ['text and a bold empty run', [{ text: 'Hi' }, { text: '', bold: true }]],
    ['formatted text', [{ text: 'Hi', bold: true, color: 'C00000', sizeHalfPoints: 28 }]],
    ['no run', []],
  ])('leaves a line as the file has it when nothing was changed: %s', (_, runs) => {
    const { editor, entry, stored } = boxWith(runs)
    const doc = editor.state.doc
    entry.commit()
    expect(editor.state.doc).toBe(doc)
    expect(stored()).toEqual(runs)
    editor.destroy()
  })

  it('writes what was typed beside a formatted empty run, and what was deleted', () => {
    const { editor, entry, stored } = boxWith([{ text: 'Hi' }, { text: '', bold: true }])
    const text = () =>
      stored()
        .map((r) => r.text)
        .join('')
    entry.editor.commands.insertContentAt(3, ' there')
    entry.commit()
    expect(text()).toBe('Hi there')
    entry.editor.commands.deleteRange({ from: 1, to: 9 })
    entry.commit()
    expect(text()).toBe('')
    editor.destroy()
  })
})
