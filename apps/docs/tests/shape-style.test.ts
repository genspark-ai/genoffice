/** Shape Fill > Gradient and Picture, Shape Outline > Dashes and Arrows: what is picked is what the file holds */
import { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import { parseDocx, saveDocx, type TextboxDisplay } from '@genoffice/docx-engine'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { insertShapeAt } from '../src/renderer/components/ribbon-tabs'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { textboxBoxStyle } from '../src/renderer/editor/protected-render'
import {
  SHAPE_ARROWS,
  SHAPE_DASHES,
  shapeArrowsOf,
  withShapeFill,
} from '../src/renderer/editor/shape-style'
import { gradientPresetOf } from '../src/renderer/editor/text-fx'
import { commandRunner } from './helpers/ribbon-props'

const PNG =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='

async function open(bytes: Uint8Array) {
  const parsed = await parseDocx(bytes)
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  const select = () =>
    editor.state.doc.descendants((node, at) => {
      if (node.attrs.textboxes)
        editor.view.dispatch(
          editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, at)),
        )
    })
  select()
  const box = () => (editor.getAttributes('docProtected').textboxes as TextboxDisplay[])[0]
  const save = async () => {
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const out = await saveDocx(parsed, plan.saveBlocks, { newPictures: plan.newPictures })
    const xml = await (await JSZip.loadAsync(out)).file('word/document.xml')!.async('string')
    return { out, xml }
  }
  return { editor, box, save, select, run: commandRunner(editor) }
}

async function newShape(prst: string) {
  const doc = await open(await buildDocx({ bodyXml: '<w:p><w:r><w:t>Body</w:t></w:r></w:p>' }))
  insertShapeAt(doc.editor, prst)
  doc.select()
  return doc
}

async function shape(prst: string) {
  const doc = await newShape(prst)
  // from the file, as a shape that was there: what is picked next is a step of its own
  const { out } = await doc.save()
  doc.editor.destroy()
  return open(out)
}

/** the box's own drawing, and the layer its arrowheads are in */
const drawing = (box: TextboxDisplay) =>
  [...textboxBoxStyle(box).matchAll(/data:image\/svg\+xml,([^"]*)/g)]
    .map((m) => decodeURIComponent(m[1]))
    .join('')

const LIGHT = gradientPresetOf('light', '4472C4')
const RADIAL = gradientPresetOf('topSpotlight', 'ED7D31')

describe('shape outline', () => {
  it('every dash is read back, from a new shape and from one of the file', async () => {
    let doc = await shape('ellipse')
    for (const dash of [...SHAPE_DASHES.slice(1), 'solid']) {
      doc.run('shape-outline-dash', dash)
      const { out, xml } = await doc.save()
      if (dash !== 'solid') expect(xml).toContain(`<a:prstDash val="${dash}"/>`)
      expect(xml.match(/<a:ln[ >]/g)).toHaveLength(1)
      doc.editor.destroy()
      doc = await open(out)
      expect(doc.box().borderDashStyle ?? 'solid').toBe(dash)
    }
    doc.editor.destroy()
  })

  for (const kind of ['line', 'lineArrow', 'lineArrowDouble', 'lineBent', 'lineCurved'])
    it(`${kind} looks the same new and reopened`, async () => {
      let doc = await newShape(kind)
      const shown = drawing(doc.box())
      const width = doc.box().borderWidthPx
      const { out } = await doc.save()
      doc.editor.destroy()
      doc = await open(out)
      expect(doc.box().borderWidthPx).toBe(width)
      expect(drawing(doc.box())).toBe(shown)
      doc.editor.destroy()
    })

  for (const kind of ['line', 'lineBent'])
    it(`${kind} takes each arrow and keeps its direction`, async () => {
      let doc = await shape(kind)
      for (const arrows of ['start', 'both', 'end', 'start', 'none', 'end'] as const) {
        doc.run('shape-outline-arrows', arrows)
        const shown = drawing(doc.box())
        const { out, xml } = await doc.save()
        expect(xml, arrows).not.toMatch(/flip[HV]="1"/)
        expect(/<a:headEnd type="triangle"/.test(xml), arrows).toBe(/start|both/.test(arrows))
        expect(/<a:tailEnd type="triangle"/.test(xml), arrows).toBe(/end|both/.test(arrows))
        doc.editor.destroy()
        doc = await open(out)
        expect(shapeArrowsOf(doc.box())).toBe(arrows)
        // the page shows the arrow at the same end before and after
        expect(drawing(doc.box()), arrows).toBe(shown)
      }
      expect(SHAPE_ARROWS).toHaveLength(4)
      doc.editor.destroy()
    })

  it('leaves a closed shape without arrows', async () => {
    const doc = await shape('ellipse')
    const before = doc.box()
    doc.run('shape-outline-arrows', 'both')
    expect(doc.box()).toEqual(before)
    doc.editor.destroy()
  })
})

describe('shape fill', () => {
  it('goes from gradient to gradient, to a picture and back to a colour, each undone in one step', async () => {
    let doc = await shape('ellipse')
    const plain = doc.box()
    doc.run('shape-fill-gradient', JSON.stringify(LIGHT))
    const light = doc.box()
    expect(light.fillGradient!.stops.map((s) => s.color)).toEqual(LIGHT.stops.map((s) => s.color))
    expect(drawing(light)).toContain('<linearGradient id="sg"')
    doc.editor.commands.undo()
    expect(doc.box()).toEqual(plain)
    doc.editor.commands.redo()

    let saved = await doc.save()
    doc.editor.destroy()
    doc = await open(saved.out)
    expect(doc.box()).toMatchObject({ fill: light.fill, fillGradient: light.fillGradient })

    doc.run('shape-fill-gradient', JSON.stringify(RADIAL))
    const radial = doc.box().fillGradient
    saved = await doc.save()
    expect(saved.xml.match(/<a:gradFill/g)).toHaveLength(1)
    doc.editor.destroy()
    doc = await open(saved.out)
    expect(doc.box().fillGradient).toEqual(radial)

    const picture = withShapeFill(doc.box(), {
      kind: 'picture',
      dataUrl: `data:image/png;base64,${PNG}`,
    })
    doc.editor.commands.updateAttributes('docProtected', { textboxes: [picture] })
    expect(textboxBoxStyle(doc.box())).toMatch(
      /background-image:url\("data:image\/svg.*,url\("data:image\/png/,
    )
    saved = await doc.save()
    expect(saved.xml).not.toContain('<a:gradFill')
    expect(saved.xml).not.toContain('aidocs-new-pic')
    doc.editor.destroy()
    doc = await open(saved.out)
    expect(doc.box().fillImageDataUrl).toContain(PNG)
    expect(doc.box().fill).toBeUndefined()

    doc.editor.commands.updateAttributes('docProtected', {
      textboxes: [withShapeFill(doc.box(), { kind: 'solid', hex: 'C00000' })],
    })
    saved = await doc.save()
    expect(saved.xml).not.toContain('<a:blipFill')
    doc.editor.destroy()
    doc = await open(saved.out)
    expect(doc.box().fill).toBe('C00000')
    expect(doc.box().fillImageDataUrl).toBeUndefined()
    doc.editor.destroy()
  })
})
