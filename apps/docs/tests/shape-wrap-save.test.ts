/**
 * Shape Format wrap and stacking persist through save: a loaded shape has its
 * original drawing bytes patched in place (position preserved), an inserted
 * shape has its generated anchor rewritten.
 */
import { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import {
  buildShapeParagraphXml,
  parseDocx,
  saveDocx,
  type TextboxDisplay,
} from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { insertShapeAt } from '../src/renderer/components/ribbon-tabs'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { bringToFront, setFloatingWrap, shapeWrapOf } from '../src/renderer/editor/floating-z-order'
import { alignableCount, moveOwnBox } from '../src/renderer/editor/object-align'
import { selectBoxAt } from '../src/renderer/editor/selected-box'

/**
 * The gallery shape buildShapeParagraphXml writes is centered; an explicit
 * posOffset mirrors a dragged shape and keeps the parsed offsets stable across
 * wrap modes (a margin-aligned X re-resolves per mode in the parser).
 */
const SHAPE_XML = buildShapeParagraphXml({ prst: 'rect', withTextbox: true, id: 42 }).replace(
  '<wp:positionH relativeFrom="column"><wp:align>center</wp:align></wp:positionH>',
  '<wp:positionH relativeFrom="column"><wp:posOffset>500000</wp:posOffset></wp:positionH>',
)

type ParsedDoc = Awaited<ReturnType<typeof parseDocx>>

async function openShapeDoc(bodyXml = SHAPE_XML) {
  const source = await buildDocx({ bodyXml })
  const parsed = await parseDocx(source)
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  return { editor, parsed, source }
}

function selectShape(editor: Editor): void {
  let pos = -1
  editor.state.doc.descendants((node, at) => {
    if (pos === -1 && node.type.name === 'docProtected' && node.attrs.textboxes) pos = at
    return true
  })
  editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos)))
}

async function saveShape(editor: Editor, parsed: ParsedDoc): Promise<Uint8Array> {
  return saveDocx(parsed, pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks).saveBlocks)
}

function firstBox(parsed: ParsedDoc): TextboxDisplay {
  const block = parsed.blocks.find((b) => b.textboxes?.length)
  return block!.textboxes![0]
}

async function documentXml(bytes: Uint8Array): Promise<string> {
  return (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string')
}

describe('shape wrap and stacking survive save', () => {
  it('leaves an untouched loaded shape byte-identical', async () => {
    const { editor, parsed, source } = await openShapeDoc()
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    expect(plan.changedCount).toBe(0)
    expect(await saveDocx(parsed, plan.saveBlocks)).toEqual(source)
    editor.destroy()
  })

  it('persists behind wrap on a loaded shape, keeping its position', async () => {
    const { editor, parsed } = await openShapeDoc()
    const original = firstBox(parsed)
    selectShape(editor)
    setFloatingWrap(editor, 'behind')
    const reparsed = await parseDocx(await saveShape(editor, parsed))
    const box = firstBox(reparsed)
    expect(shapeWrapOf(box)).toBe('behind')
    expect(box.behind).toBe(true)
    expect(box.offsetXEmu).toBe(original.offsetXEmu)
    expect(box.offsetYEmu).toBe(original.offsetYEmu)
    editor.destroy()
  })

  it('persists a stacking rank on a loaded shape', async () => {
    const { editor, parsed } = await openShapeDoc()
    selectShape(editor)
    bringToFront(editor)
    const reparsed = await parseDocx(await saveShape(editor, parsed))
    expect(firstBox(reparsed).z).toBe(1)
    editor.destroy()
  })

  it('persists square -> front on a loaded shape, keeping its position', async () => {
    const { editor, parsed } = await openShapeDoc()
    const original = firstBox(parsed)
    selectShape(editor)
    setFloatingWrap(editor, 'front')
    const reparsed = await parseDocx(await saveShape(editor, parsed))
    const box = firstBox(reparsed)
    expect(box.floating).toBe(true)
    expect(box.behind).toBeFalsy()
    expect(box.offsetXEmu).toBe(original.offsetXEmu)
    expect(box.offsetYEmu).toBe(original.offsetYEmu)
    editor.destroy()
  })

  it('converts a loaded shape back to inline', async () => {
    const { editor, parsed } = await openShapeDoc()
    selectShape(editor)
    setFloatingWrap(editor, null)
    const saved = await saveShape(editor, parsed)
    const box = firstBox(await parseDocx(saved))
    expect(box.floating).toBeFalsy()
    expect(shapeWrapOf(box)).toBeNull()
    expect(await documentXml(saved)).not.toContain('<wp:anchor')
    editor.destroy()
  })

  it('persists behind wrap and rank on an inserted shape', async () => {
    const { editor, parsed } = await openShapeDoc('<w:p><w:r><w:t>Body text</w:t></w:r></w:p>')
    insertShapeAt(editor, 'rect')
    selectShape(editor)
    setFloatingWrap(editor, 'behind')
    bringToFront(editor)
    const reparsed = await parseDocx(await saveShape(editor, parsed))
    const box = firstBox(reparsed)
    expect(box.behind).toBe(true)
    expect(box.z).toBe(1)
    editor.destroy()
  })

  it('converts an inserted shape to inline', async () => {
    const { editor, parsed } = await openShapeDoc('<w:p><w:r><w:t>Body text</w:t></w:r></w:p>')
    insertShapeAt(editor, 'rect')
    selectShape(editor)
    setFloatingWrap(editor, null)
    const saved = await saveShape(editor, parsed)
    expect(await documentXml(saved)).toContain('<wp:inline')
    expect(await documentXml(saved)).not.toContain('<wp:anchor')
    editor.destroy()
  })

  it('keeps a moved loaded shape inline', async () => {
    const { editor, parsed } = await openShapeDoc()
    selectShape(editor)
    editor.commands.updateAttributes('docProtected', {
      imageOffsetXEmu: 600000,
      imageOffsetYEmu: 100000,
    })
    setFloatingWrap(editor, null)
    const saved = await saveShape(editor, parsed)
    expect(await documentXml(saved)).toContain('<wp:inline')
    expect(await documentXml(saved)).not.toContain('<wp:anchor')
    editor.destroy()
  })

  it('keeps the rank when a loaded shape is dragged', async () => {
    const { editor, parsed } = await openShapeDoc()
    selectShape(editor)
    bringToFront(editor)
    // a drag commit writes new posOffsets; the rank must survive the rebuild
    editor.commands.updateAttributes('docProtected', {
      imageOffsetXEmu: 600000,
      imageOffsetYEmu: 100000,
    })
    const box = firstBox(await parseDocx(await saveShape(editor, parsed)))
    expect(box.z).toBe(1)
    expect(box.offsetXEmu).toBe(600000)
    expect(box.offsetYEmu).toBe(100000)
    editor.destroy()
  })

  it('keeps the anchor when a dragged shape has no decidable wrap', async () => {
    // the gallery default (center-aligned square) parses as wrapSides with no
    // side; a null wrap must not win over the anchor rebuild and go inline
    const centered = buildShapeParagraphXml({ prst: 'rect', withTextbox: true })
    const { editor, parsed } = await openShapeDoc(centered)
    selectShape(editor)
    bringToFront(editor)
    editor.commands.updateAttributes('docProtected', {
      imageOffsetXEmu: 600000,
      imageOffsetYEmu: 100000,
    })
    const saved = await saveShape(editor, parsed)
    const box = firstBox(await parseDocx(saved))
    expect(await documentXml(saved)).toContain('<wp:anchor')
    expect(box.offsetXEmu).toBe(600000)
    expect(box.offsetYEmu).toBe(100000)
    expect(box.z).toBe(1)
    editor.destroy()
  })

  it('targets the selected shape in a two-shape paragraph', async () => {
    // a textless first shape is the drawing boxDrawingSegments skips: ordinal
    // targeting would wrap the texted second shape instead
    const textless = buildShapeParagraphXml({ prst: 'rect', withTextbox: false, id: 7 })
    const texted = buildShapeParagraphXml({ prst: 'rect', withTextbox: true, id: 8 })
    const bodyXml =
      textless.slice(0, textless.indexOf('</w:p>')) +
      texted.slice(texted.indexOf('<w:p>') + '<w:p>'.length)
    const { editor, parsed } = await openShapeDoc(bodyXml)
    expect(parsed.blocks.find((b) => b.textboxes?.length)!.textboxes).toHaveLength(2)
    selectShape(editor)
    setFloatingWrap(editor, 'behind')
    const boxes = (await parseDocx(await saveShape(editor, parsed))).blocks.find(
      (b) => b.textboxes?.length,
    )!.textboxes!
    expect(boxes).toHaveLength(2)
    expect(boxes[0].behind).toBe(true)
    expect(boxes[1].behind).toBeFalsy()
    expect(boxes[1].wrapSides).toBe(true)
    editor.destroy()
  })

  describe('one drawing of a two-shape paragraph moved on its own', () => {
    const shape = (id: number, h: string, v: string) =>
      buildShapeParagraphXml({ prst: 'rect', withTextbox: true, id })
        .replace(/<wp:positionH[\s\S]*?<\/wp:positionH>/, h)
        .replace(/<wp:positionV[\s\S]*?<\/wp:positionV>/, v)
    const offsetH = (emu: number) =>
      `<wp:positionH relativeFrom="column"><wp:posOffset>${emu}</wp:posOffset></wp:positionH>`
    const offsetV = (emu: number) =>
      `<wp:positionV relativeFrom="paragraph"><wp:posOffset>${emu}</wp:posOffset></wp:positionV>`
    const pair = (first: string, second: string) =>
      first.slice(0, first.lastIndexOf('</w:p>')) + second.slice(second.indexOf('<w:p>') + 5)
    const positions = (xml: string) =>
      Array.from(xml.matchAll(/<wp:position[HV][\s\S]*?<\/wp:position[HV]>/g), (m) => m[0])

    function pick(editor: Editor, index: number): void {
      let pos = -1
      editor.state.doc.descendants((node, at) => {
        if (pos === -1 && node.type.name === 'docProtected' && node.attrs.textboxes) pos = at
        return true
      })
      editor.view.dispatch(selectBoxAt(editor.state.tr, pos, index))
    }

    it('adds the distance to the offsets of that drawing and leaves the other one alone', async () => {
      const bodyXml = pair(
        shape(7, offsetH(100000), offsetV(200000)),
        shape(8, offsetH(900000), offsetV(300000)),
      )
      const { editor, parsed } = await openShapeDoc(bodyXml)
      pick(editor, 1)
      expect(alignableCount(editor.state)).toBe(1)
      expect(moveOwnBox(editor, 10, -20, { x: 300, y: 400 })).toBe(true)
      const xml = await documentXml(await saveShape(editor, parsed))
      expect(positions(xml)).toEqual([
        offsetH(100000),
        offsetV(200000),
        offsetH(900000 + 95250),
        offsetV(300000 - 190500),
      ])
      editor.destroy()
    })

    it('writes an axis the file places by alignment from the page corner', async () => {
      const centred =
        '<wp:positionH relativeFrom="margin"><wp:align>center</wp:align></wp:positionH>'
      const bodyXml = pair(
        shape(7, centred, offsetV(200000)),
        shape(8, offsetH(900000), offsetV(300000)),
      )
      const { editor, parsed } = await openShapeDoc(bodyXml)
      pick(editor, 0)
      expect(moveOwnBox(editor, 40, 0, { x: 96, y: 500 })).toBe(true)
      const xml = await documentXml(await saveShape(editor, parsed))
      expect(positions(xml)).toEqual([
        '<wp:positionH relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionH>',
        offsetV(200000),
        offsetH(900000),
        offsetV(300000),
      ])
      editor.destroy()
    })

    it('is not offered for a shape alone in its paragraph', async () => {
      const { editor } = await openShapeDoc()
      selectShape(editor)
      expect(moveOwnBox(editor, 10, 10, { x: 0, y: 0 })).toBe(false)
      editor.destroy()
    })
  })
})
