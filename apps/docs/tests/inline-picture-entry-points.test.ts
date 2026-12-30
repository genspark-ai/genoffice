/**
 * A picture in a line of text is reached by what reaches a picture block:
 * Crop and Remove Background, the alignment buttons, a turn and a preset
 * place in Size and Position, and the AI's picture tools.
 */
import { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import { parseDocx, saveDocx, type Run } from '@genoffice/docx-engine'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { executeOps } from '../src/renderer/ai/ops'
import { buildDocumentContext } from '../src/renderer/ai/protocol'
import { blockPictureSource } from '../src/renderer/ai/tools'
import { runMenuCommand, type CommandHost } from '../src/renderer/commands/menu-commands'
import { initialCropRect } from '../src/renderer/components/PictureDialogs'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { pictureEditSource, type PictureEditSource } from '../src/renderer/editor/picture-bytes'
import { applyPictureGeometry, selectedPictureGeometry } from '../src/renderer/editor/picture-props'
import type { ActionCommandId } from '../src/shared/commands'

const drawing = (docPr: string, srcRect = '') =>
  '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
  `<wp:extent cx="952500" cy="476250"/>${docPr}` +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="Picture 1"/><pic:cNvPicPr/></pic:nvPicPr>' +
  `<pic:blipFill><a:blip r:embed="rId10"/>${srcRect}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="476250"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
  '</a:graphicData></a:graphic></wp:inline></w:drawing>'

const PLAIN = '<wp:docPr id="1" name="Picture 1"/>'
/** the same picture floating over the text, which is a picture block */
const floating = drawing(PLAIN)
  .replace(
    '<wp:inline distT="0" distB="0" distL="0" distR="0">',
    '<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" ' +
      'relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
      '<wp:simplePos x="0" y="0"/>' +
      '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
      '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>',
  )
  .replace(PLAIN, `<wp:wrapTopAndBottom/>${PLAIN}`)
  .replace('</wp:inline>', '</wp:anchor>')
const text = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const amongText = (picture: string) =>
  `<w:p>${text('Before ')}<w:r>${picture}</w:r>${text(' after.')}</w:p>`
const alone = (picture: string) => `<w:p><w:r>${picture}</w:r></w:p><w:p>${text('Text')}</w:p>`

const editors: Editor[] = []
afterEach(() => {
  for (const editor of editors.splice(0)) editor.destroy()
})

async function open(bodyXml: string) {
  const source = await buildDocx({ bodyXml, withImage: true })
  const parsed = await parseDocx(source)
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  editors.push(editor)
  const select = (name: string, nth = 0) => {
    const found: number[] = []
    editor.state.doc.descendants((node, at) => {
      if (node.type.name === name) found.push(at)
    })
    const pos = found[nth]
    editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos)))
    return pos
  }
  return { editor, parsed, select }
}

function hostOf(editor: Editor) {
  const openPictureDialog = vi.fn<(kind: string, source: PictureEditSource) => void>()
  const base = { editor, hasDoc: true, openPictureDialog }
  const host = new Proxy(base as unknown as CommandHost, {
    get: (target, key) => (key in target ? target[key as keyof CommandHost] : () => {}),
  })
  return {
    openPictureDialog,
    run: (id: ActionCommandId, payload?: string) => runMenuCommand(host, id, payload),
  }
}

async function saved(editor: Editor, parsed: Awaited<ReturnType<typeof parseDocx>>) {
  const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
  const reparsed = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
  const runs = reparsed.blocks.flatMap((block) => ('runs' in block ? (block.runs ?? []) : []))
  return { plan, reparsed, image: runs.find((run: Run) => run.image)?.image }
}

describe('Crop and Remove Background on a picture in a line of text', () => {
  it('open on its bytes, in the editor that holds it, with the part its file shows', async () => {
    const cropped = drawing(PLAIN, '<a:srcRect l="25000" t="10000" r="5000"/>')
    const { editor, select } = await open(amongText(cropped))
    const { run, openPictureDialog } = hostOf(editor)

    run('picture-edit', 'crop')
    expect(openPictureDialog).not.toHaveBeenCalled()

    const pos = select('docInlineImage')
    const dataUrl = editor.state.doc.nodeAt(pos)!.attrs.dataUrl
    run('picture-edit', 'crop')
    expect(openPictureDialog).toHaveBeenLastCalledWith('crop', {
      editor,
      dataUrl,
      shown: { l: 0.25, t: 0.1, r: 0.05, b: 0 },
    })
    run('picture-edit', 'cutout')
    expect(openPictureDialog).toHaveBeenLastCalledWith(
      'cutout',
      expect.objectContaining({ dataUrl }),
    )
    run('picture-edit', 'sideways')
    expect(openPictureDialog).toHaveBeenCalledTimes(2)
  })

  it('open on a picture alone in its paragraph and in a table cell, with no crop to start from', async () => {
    const cell = `<w:tbl><w:tr><w:tc><w:p>${text('In a cell ')}<w:r>${drawing(PLAIN)}</w:r></w:p></w:tc></w:tr></w:tbl>`
    const { editor, select } = await open(cell + `<w:p>${text('Text')}</w:p>`)
    select('docInlineImage')
    expect(pictureEditSource(editor)).toMatchObject({ editor, shown: null })
  })

  it('stay closed for a picture drawn from several, and for one with no blip to take new bytes', async () => {
    const { editor, select } = await open(amongText(drawing(PLAIN)))
    const pos = select('docInlineImage')
    const attrs = editor.state.doc.nodeAt(pos)!.attrs
    const set = (over: Record<string, unknown>) => {
      const tr = editor.state.tr.setNodeMarkup(pos, undefined, { ...attrs, ...over })
      editor.view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, pos)))
    }
    expect(pictureEditSource(editor)).not.toBeNull()
    set({ layers: [{ dataUrl: attrs.dataUrl }] })
    expect(pictureEditSource(editor)).toBeNull()
    set({ xml: '<w:pict><v:shape><v:imagedata r:id="rId10"/></v:shape></w:pict>' })
    expect(pictureEditSource(editor)).toBeNull()
  })

  it('take a side cropped outward as the edge of the bytes', async () => {
    const outward = drawing(PLAIN, '<a:srcRect l="25000" r="-10000"/>')
    const { editor, select } = await open(amongText(outward))
    select('docInlineImage')
    expect(pictureEditSource(editor)!.shown).toEqual({ l: 0.25, t: 0, r: 0, b: 0 })
  })

  it('still open on a picture block, whose own bytes they take whole', async () => {
    const dataUrl = 'data:image/png;base64,AAAA'
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [{ type: 'docProtected', attrs: { blockType: 'image', imageDataUrl: dataUrl } }],
      },
    })
    editors.push(editor)
    editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, 0)))
    expect(pictureEditSource(editor)).toEqual({ editor, dataUrl, shown: null })
  })

  it('the crop box starts on what the file shows, and on the whole picture when that is not inside it', () => {
    expect(initialCropRect(null)).toEqual({ l: 0, t: 0, r: 1, b: 1 })
    expect(initialCropRect({ l: 0.25, t: 0.1, r: 0.05, b: 0 })).toEqual({
      l: 0.25,
      t: 0.1,
      r: 0.95,
      b: 1,
    })
    expect(initialCropRect({ l: -0.1, t: 0, r: 0, b: 0 })).toEqual({ l: 0, t: 0, r: 1, b: 1 })
    expect(initialCropRect({ l: 0.6, t: 0, r: 0.5, b: 0 })).toEqual({ l: 0, t: 0, r: 1, b: 1 })
  })
})

describe('the alignment commands on a selected picture', () => {
  it('align the paragraph of a picture in a line of text', async () => {
    const { editor, select } = await open(amongText(drawing(PLAIN)))
    select('docInlineImage')
    const { run } = hostOf(editor)
    run('align-center')
    expect(editor.state.doc.child(0).attrs.align).toBe('center')
    run('align-left')
    expect(editor.state.doc.child(0).attrs.align).toBeNull()
  })

  it('set the picture block its own alignment, as its buttons did', async () => {
    const { editor, select } = await open(alone(floating))
    const pos = select('docProtected')
    const { run } = hostOf(editor)
    run('align-right')
    expect(editor.state.doc.nodeAt(pos)!.attrs.imageAlign).toBe('right')
    run('align-left')
    expect(editor.state.doc.nodeAt(pos)!.attrs.imageAlign).toBeNull()
  })
})

describe('Size and Position on a picture in a line of text', () => {
  it('turns it by any angle, on the node and in the file', async () => {
    const { editor, parsed, select } = await open(amongText(drawing(PLAIN)))
    const pos = select('docInlineImage')
    const current = selectedPictureGeometry(editor)!
    expect(current).toMatchObject({ canRotate: true, rotDeg: 0 })
    expect(applyPictureGeometry(editor, { ...current, rotDeg: 30 })).toBe(true)
    expect(editor.state.doc.nodeAt(pos)!.attrs).toMatchObject({
      rotDeg: 30,
      widthPx: 100,
      heightPx: 50,
    })
    const { image } = await saved(editor, parsed)
    expect(image?.xml).toContain('<a:xfrm rot="1800000">')
    expect(image?.xml).toContain('<wp:extent cx="952500" cy="476250"/>')
    expect(image?.rotDeg).toBe(30)

    expect(applyPictureGeometry(editor, { ...selectedPictureGeometry(editor)!, rotDeg: 360 })).toBe(
      true,
    )
    expect(editor.state.doc.nodeAt(pos)!.attrs.rotDeg).toBeNull()
    expect((await saved(editor, parsed)).image?.xml).not.toContain(' rot=')
  })

  it('leaves the turn of a picture drawn from several alone', async () => {
    const { editor, select } = await open(amongText(drawing(PLAIN)))
    const pos = select('docInlineImage')
    const attrs = editor.state.doc.nodeAt(pos)!.attrs
    const tr = editor.state.tr.setNodeMarkup(pos, undefined, {
      ...attrs,
      layers: [{ dataUrl: attrs.dataUrl }],
    })
    editor.view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, pos)))
    const current = selectedPictureGeometry(editor)!
    expect(current.canRotate).toBe(false)
    applyPictureGeometry(editor, { ...current, rotDeg: 45 })
    expect(editor.state.doc.nodeAt(pos)!.attrs.rotDeg).toBeNull()
  })

  it('takes a preset place with the new size and turn in one undo step', async () => {
    const { editor, select } = await open(amongText(drawing(PLAIN)))
    select('docInlineImage')
    const current = selectedPictureGeometry(editor)!
    expect(current).toMatchObject({ canPreset: true, preset: null })
    applyPictureGeometry(editor, {
      ...current,
      widthPx: 200,
      heightPx: 100,
      rotDeg: 15,
      preset: { h: 'right', v: 'top' },
    })
    expect(editor.state.doc.child(0).attrs).toMatchObject({
      blockType: 'image',
      imageWidthPx: 200,
      imageHeightPx: 100,
      imageRotDeg: 15,
      imagePosH: 'right',
      imagePosV: 'top',
    })
    expect(editor.state.doc.child(1).textContent).toBe('Before  after.')
    editor.commands.undo()
    expect(editor.state.doc.childCount).toBe(1)
    expect(editor.state.doc.child(0).child(1).attrs).toMatchObject({ widthPx: 100, rotDeg: null })
  })

  it('places a recolored picture, which a new picture block would not write, on its own drawing', async () => {
    const { editor, select } = await open(amongText(drawing(PLAIN)))
    const pos = select('docInlineImage')
    const attrs = editor.state.doc.nodeAt(pos)!.attrs
    const tr = editor.state.tr.setNodeMarkup(pos, undefined, {
      ...attrs,
      effects: { grayscale: true },
    })
    editor.view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, pos)))
    const current = selectedPictureGeometry(editor)!
    expect(current).toMatchObject({ canPreset: true, preset: null })
    applyPictureGeometry(editor, { ...current, widthPx: 200, preset: { h: 'right', v: 'top' } })
    expect(editor.state.doc.childCount).toBe(1)
    expect(editor.state.selection.from).toBe(pos)
    expect(editor.state.doc.nodeAt(pos)!.attrs).toMatchObject({
      effects: { grayscale: true },
      widthPx: 200,
      wrap: 'square-right',
      posH: 'right',
      posV: 'top',
      relH: 'margin',
      relV: 'margin',
      offsetXEmu: null,
      offsetYEmu: null,
    })
  })

  it('places a cropped picture alone in its paragraph where it is, with the new size, and saves the crop', async () => {
    const { editor, parsed, select } = await open(
      alone(drawing(PLAIN, '<a:srcRect t="20000" b="10000"/>')),
    )
    const pos = select('docInlineImage')
    const before = editor.getJSON()
    const current = selectedPictureGeometry(editor)!
    expect(current).toMatchObject({ canPreset: true, preset: null, floating: false })
    applyPictureGeometry(editor, {
      ...current,
      widthPx: 200,
      heightPx: 100,
      preset: { h: 'center', v: 'bottom' },
    })
    expect(editor.state.doc.childCount).toBe(2)
    expect(editor.state.selection).toBeInstanceOf(NodeSelection)
    expect(editor.state.selection.from).toBe(pos)
    const node = editor.state.doc.nodeAt(pos)!
    expect(node.type.name).toBe('docInlineImage')
    expect(node.attrs).toMatchObject({
      widthPx: 200,
      heightPx: 100,
      wrap: 'square-left',
      posH: 'center',
      posV: 'bottom',
      relH: 'margin',
      relV: 'margin',
      offsetXEmu: null,
      offsetYEmu: null,
    })
    expect(selectedPictureGeometry(editor)).toMatchObject({ floating: true })

    const { reparsed } = await saved(editor, parsed)
    const [block] = reparsed.blocks
    expect(block).toMatchObject({
      type: 'image',
      imageWrap: 'square-left',
      imagePosH: 'center',
      imagePosV: 'bottom',
      imageRelH: 'margin',
      imageRelV: 'margin',
      imageWidthPx: 200,
      imageHeightPx: 100,
    })
    const xml = block.originalXml ?? ''
    expect(xml.match(/<wp:anchor\b/g)).toHaveLength(1)
    expect(xml).toContain('<a:srcRect t="20000" b="10000"/>')
    expect(xml).toContain(
      '<wp:positionH relativeFrom="margin"><wp:align>center</wp:align></wp:positionH>',
    )
    expect(xml).toContain(
      '<wp:positionV relativeFrom="margin"><wp:align>bottom</wp:align></wp:positionV>',
    )
    editor.commands.undo()
    expect(editor.getJSON()).toEqual(before)
  })

  it('offers no preset place inside a table cell', async () => {
    const cell = `<w:tbl><w:tr><w:tc><w:p>${text('In a cell ')}<w:r>${drawing(PLAIN)}</w:r></w:p></w:tc></w:tr></w:tbl>`
    const { editor, select } = await open(cell + `<w:p>${text('Text')}</w:p>`)
    select('docInlineImage')
    expect(selectedPictureGeometry(editor)).toMatchObject({ canPreset: false, canRotate: true })
  })
})

describe('a Position preset on a picture in a line of text', () => {
  it('keeps the alternative text its file holds and the file it is linked to', async () => {
    const described = drawing('<wp:docPr id="1" name="Picture 1" descr="A &amp; B chart"/>')
    const { editor, parsed, select } = await open(amongText(described))
    const pos = select('docInlineImage')
    const attrs = editor.state.doc.nodeAt(pos)!.attrs
    expect(attrs.altText).toBeNull()
    const tr = editor.state.tr.setNodeMarkup(pos, undefined, {
      ...attrs,
      link: 'file:///C:/charts/sales.png',
    })
    editor.view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, pos)))

    hostOf(editor).run('picture-position', 'left,top')
    expect(editor.state.doc.child(0).attrs).toMatchObject({
      blockType: 'image',
      imageAlt: 'A & B chart',
      imageLink: 'file:///C:/charts/sales.png',
    })
    const { plan, reparsed } = await saved(editor, parsed)
    const written = plan.saveBlocks.find((block) => block.kind === 'image')
    expect(written).toMatchObject({
      image: { altText: 'A & B chart', linkTarget: 'file:///C:/charts/sales.png' },
    })
    expect(reparsed.blocks[0]).toMatchObject({ type: 'image', imageAlt: 'A & B chart' })
  })

  it('keeps the text typed in this session over the file one, and none when it was cleared', async () => {
    const described = drawing('<wp:docPr id="1" name="Picture 1" descr="From the file"/>')
    for (const [typed, kept] of [
      ['Typed now', 'Typed now'],
      ['', null],
    ] as const) {
      const { editor, select } = await open(amongText(described))
      const pos = select('docInlineImage')
      const tr = editor.state.tr.setNodeMarkup(pos, undefined, {
        ...editor.state.doc.nodeAt(pos)!.attrs,
        altText: typed,
      })
      editor.view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, pos)))
      hostOf(editor).run('picture-position', 'center,center')
      expect(editor.state.doc.child(0).attrs.imageAlt).toBe(kept)
    }
  })
})

describe('the AI picture tools on pictures in a line of text', () => {
  const body =
    alone(floating) +
    `<w:p>${text('Logo ')}<w:r>${drawing(PLAIN)}</w:r>${text(' and seal ')}<w:r>${drawing(PLAIN)}</w:r></w:p>`

  // 0 picture block | 1 Text | 2 two pictures in text | 3 picture alone, as a paragraph
  async function openWithPictureParagraph() {
    const opened = await open(body)
    const { editor } = opened
    const run = editor.state.doc.child(2).child(1)
    const end = editor.state.doc.content.size
    editor.view.dispatch(
      editor.state.tr.insert(end, editor.schema.nodes.docParagraph.create(null, run)),
    )
    return opened
  }

  it('lists them with the way to see them', async () => {
    const { editor } = await openWithPictureParagraph()
    const context = buildDocumentContext(editor)
    expect(context).toMatch(/^0\|[^|]+\|\(picture, no text — use analyze_media with blockIndex 0/m)
    expect(context).toContain(
      '2|p|Logo and seal (2 pictures — use analyze_media with blockIndex 2 and pictureIndex 0-1 to see them)',
    )
    expect(context).toContain(
      '3|p|(1 picture, no text — use analyze_media with blockIndex 3 to see it)',
    )
    expect(context).toContain('1|p|Text\n')
  })

  it('hands analyze_media the picture a block index and a picture index name', async () => {
    const { editor } = await openWithPictureParagraph()
    const src = editor.state.doc.child(2).child(1).attrs.dataUrl
    expect(src).toMatch(/^data:image\/png/)
    expect(blockPictureSource(editor, 0)).toBe(editor.state.doc.child(0).attrs.imageDataUrl)
    expect(blockPictureSource(editor, 0, 1)).toBeNull()
    expect(blockPictureSource(editor, 1)).toBeNull()
    expect(blockPictureSource(editor, 2)).toBe(src)
    expect(blockPictureSource(editor, 2, 1)).toBe(src)
    expect(blockPictureSource(editor, 2, 2)).toBeNull()
    expect(blockPictureSource(editor, 3)).toBe(src)
    expect(blockPictureSource(editor, 9)).toBeNull()
    expect(blockPictureSource(editor, 2, 'x')).toBeNull()
  })

  it('nodeType image matches a paragraph that holds only a picture, not one with text around it', async () => {
    const { editor } = await openWithPictureParagraph()
    const outcome = executeOps(editor, [
      { op: 'setImageProperties', target: { nodeType: 'image' }, widthPx: 50, align: 'center' },
    ])
    expect(outcome.ok).toBe(true)
    expect(outcome.results[0]).toMatchObject({ matched: 2, changed: 2 })
    const { doc } = editor.state
    expect(doc.child(0).attrs).toMatchObject({
      imageWidthPx: 50,
      imageHeightPx: 25,
      imageAlign: 'center',
    })
    expect(doc.child(3).attrs.align).toBe('center')
    expect(doc.child(3).child(0).attrs).toMatchObject({ widthPx: 50, heightPx: 25 })
    expect(doc.child(2).attrs.align).toBeNull()
    expect(doc.child(2).child(1).attrs.widthPx).toBe(100)
  })

  it('sizes, describes and aligns the pictures of a block named by its index', async () => {
    const { editor, parsed } = await openWithPictureParagraph()
    const outcome = executeOps(editor, [
      {
        op: 'setImageProperties',
        target: { blockIndexes: [2] },
        pictureIndex: 1,
        heightPx: 100,
        altText: 'Company seal',
        align: 'right',
      },
      { op: 'setImageProperties', target: { blockIndexes: [0] }, altText: 'Cover' },
    ])
    expect(outcome.ok).toBe(true)
    expect(outcome.results[0]).toMatchObject({ matched: 1, changed: 1 })
    const para = editor.state.doc.child(2)
    expect(para.attrs.align).toBe('right')
    expect(para.child(1).attrs).toMatchObject({ widthPx: 100, altText: null })
    expect(para.child(3).attrs).toMatchObject({
      widthPx: 200,
      heightPx: 100,
      altText: 'Company seal',
    })
    expect(editor.state.doc.child(0).attrs.imageAlt).toBe('Cover')

    const { reparsed } = await saved(editor, parsed)
    const pictures = reparsed.blocks[2].runs!.filter((r) => r.image)
    expect(pictures[1].image!.xml).toContain('descr="Company seal"')
    expect(pictures[1].image).toMatchObject({ widthPx: 200, heightPx: 100 })
    expect(pictures[0].image!.xml).not.toContain('descr=')

    editor.commands.undo()
    expect(editor.state.doc.child(2).child(3).attrs.widthPx).toBe(100)
  })

  it('a selection or a text match reaches pictures in text without moving their paragraph', async () => {
    const { editor } = await openWithPictureParagraph()
    const outcome = executeOps(editor, [
      { op: 'setImageProperties', target: { containsText: 'Logo' }, widthPx: 40, align: 'center' },
    ])
    expect(outcome.results[0]).toMatchObject({ matched: 1, changed: 2 })
    const para = editor.state.doc.child(2)
    expect(para.attrs.align).toBeNull()
    expect([para.child(1).attrs.widthPx, para.child(3).attrs.widthPx]).toEqual([40, 40])
  })

  it('rejects a picture index or an alternative text of the wrong kind', async () => {
    const { editor } = await openWithPictureParagraph()
    const bad = (over: Record<string, unknown>) =>
      executeOps(editor, [{ op: 'setImageProperties', target: { blockIndexes: [2] }, ...over }])
    expect(bad({ pictureIndex: -1, widthPx: 10 }).ok).toBe(false)
    expect(bad({ altText: 5 }).ok).toBe(false)
    expect(bad({ pictureIndex: 0 }).error).toContain('give at least one of')
  })
})
