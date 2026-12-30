/**
 * Shape Format Arrange: the stacking commands the ribbon and the object
 * context menu share. Ranks are document-global among floating anchors, and
 * an inline anchor is promoted to a front float so the reorder is visible —
 * Word's "Bring to Front" on an inline picture does the same.
 */
import { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { parseDocx, saveDocx, type TextboxDisplay } from '@genoffice/docx-engine'
import { docxWith, para, pictureRun, shapeParagraph } from '../../../e2e/docs-objects-fixture'
import {
  buildDocx,
  IMAGE_PARAGRAPH_XML,
} from '../../../packages/docx-engine/tests/helpers/build-docx'
import { insertShapeAt } from '../src/renderer/components/ribbon-tabs'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { selectBoxAt } from '../src/renderer/editor/selected-box'
import {
  SHAPE_INLINE_WRAP,
  boxWithZ,
  bringForward,
  bringToFront,
  sendBackward,
  sendToBack,
  setFloatingWrap,
  shapeWrapOf,
} from '../src/renderer/editor/floating-z-order'

/** the picture floating over the text: a picture block, where one in line is a character of its paragraph */
const FLOATING_PICTURE_XML = IMAGE_PARAGRAPH_XML.replace(
  '<wp:inline>',
  '<wp:anchor behindDoc="0" simplePos="0" relativeHeight="251658240"><wp:simplePos x="0" y="0"/>' +
    '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
    '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>',
)
  .replace('<a:graphic ', '<wp:wrapTopAndBottom/><a:graphic ')
  .replace('</wp:inline>', '</wp:anchor>')

async function openDoc(bodyXml: string, withImage = false): Promise<Editor> {
  const source = await buildDocx({ bodyXml, withImage })
  const parsed = await parseDocx(source)
  const element = document.createElement('div')
  document.body.appendChild(element)
  return new Editor({
    element,
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
}

/** two picture blocks put back in line that stay blocks (one holding a crop does): neither has a rank yet */
async function openAnchors(): Promise<Editor> {
  const editor = await openDoc(FLOATING_PICTURE_XML + FLOATING_PICTURE_XML, true)
  for (const index of [0, 1]) setAttrs(editor, index, { imageWrap: null })
  return editor
}

function insertShape(editor: Editor): number {
  insertShapeAt(editor, 'rect')
  let pos = -1
  editor.state.doc.descendants((node, at) => {
    if (node.type.name === 'docProtected' && node.attrs.textboxes) pos = at
    return true
  })
  editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos)))
  return pos
}

function boxesOf(editor: Editor, pos: number): TextboxDisplay[] {
  return editor.state.doc.nodeAt(pos)!.attrs.textboxes as TextboxDisplay[]
}

function setBoxes(editor: Editor, boxes: TextboxDisplay[]): void {
  editor.commands.updateAttributes('docProtected', { textboxes: boxes })
}

function anchorPositions(editor: Editor): number[] {
  const out: number[] = []
  editor.state.doc.forEach((node, pos) => {
    if (node.type.name === 'docProtected') out.push(pos)
  })
  return out
}

function select(editor: Editor, index: number): void {
  editor.view.dispatch(
    editor.state.tr.setSelection(
      NodeSelection.create(editor.state.doc, anchorPositions(editor)[index]),
    ),
  )
}

function setAttrs(editor: Editor, index: number, attrs: Record<string, unknown>): void {
  select(editor, index)
  editor.commands.updateAttributes('docProtected', attrs)
}

function attrsOf(
  editor: Editor,
  index: number,
): { imageWrap: string | null; imageZOrder: number | null } {
  const node = editor.state.doc.nodeAt(anchorPositions(editor)[index])!
  return { imageWrap: node.attrs.imageWrap ?? null, imageZOrder: node.attrs.imageZOrder ?? null }
}

function close(editor: Editor): void {
  const container = (editor.view.dom as HTMLElement).parentElement
  editor.destroy()
  container?.remove()
}

describe('floating z-order commands', () => {
  it('bringForward promotes an inline anchor to a front float one step up', async () => {
    const editor = await openAnchors()
    select(editor, 0)
    bringForward(editor)
    expect(attrsOf(editor, 0)).toEqual({ imageWrap: 'front', imageZOrder: 1 })
    expect(attrsOf(editor, 1)).toEqual({ imageWrap: null, imageZOrder: null }) // sibling untouched
    close(editor)
  })

  it('leaves a picture in a line of text, which has no rank, as it is', async () => {
    const editor = await openDoc(IMAGE_PARAGRAPH_XML, true)
    expect(editor.state.doc.child(0).type.name).toBe('docParagraph')
    editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, 1)))
    const before = editor.state.doc
    for (const order of [bringForward, sendBackward, bringToFront, sendToBack]) order(editor)
    expect(editor.state.doc.eq(before)).toBe(true)
    close(editor)
  })

  it('sendBackward on an inline anchor floats it in front with rank -1', async () => {
    const editor = await openAnchors()
    select(editor, 0)
    sendBackward(editor)
    expect(attrsOf(editor, 0)).toEqual({ imageWrap: 'front', imageZOrder: -1 })
    close(editor)
  })

  it('bringToFront outranks the highest float in the document, behind ranks included', async () => {
    const editor = await openAnchors()
    setAttrs(editor, 0, { imageWrap: 'front', imageZOrder: 3 })
    setAttrs(editor, 1, { imageWrap: 'behind', imageZOrder: 5 })
    select(editor, 0)
    bringToFront(editor)
    expect(attrsOf(editor, 0)).toEqual({ imageWrap: 'front', imageZOrder: 6 })
    expect(attrsOf(editor, 1)).toEqual({ imageWrap: 'behind', imageZOrder: 5 })
    close(editor)
  })

  it('sendToBack drops below the lowest float in the document', async () => {
    const editor = await openAnchors()
    setAttrs(editor, 0, { imageWrap: 'front', imageZOrder: 2 })
    setAttrs(editor, 1, { imageWrap: 'behind', imageZOrder: -1 })
    select(editor, 0)
    sendToBack(editor)
    expect(attrsOf(editor, 0)).toEqual({ imageWrap: 'front', imageZOrder: -2 })
    close(editor)
  })

  it('bringForward/sendBackward step one rank and leave the float wrap alone', async () => {
    const editor = await openAnchors()
    setAttrs(editor, 0, { imageWrap: 'front', imageZOrder: 3 })
    select(editor, 0)
    bringForward(editor)
    expect(attrsOf(editor, 0)).toEqual({ imageWrap: 'front', imageZOrder: 4 })
    sendBackward(editor)
    expect(attrsOf(editor, 0)).toEqual({ imageWrap: 'front', imageZOrder: 3 })
    close(editor)
  })

  it('steps a behind anchor one rank and keeps its wrap', async () => {
    const editor = await openAnchors()
    setAttrs(editor, 0, { imageWrap: 'behind', imageZOrder: -1 })
    select(editor, 0)
    bringForward(editor)
    expect(attrsOf(editor, 0)).toEqual({ imageWrap: 'behind', imageZOrder: 0 })
    close(editor)
    expect(document.body.children).toHaveLength(0)
  })
})

describe('one step crosses ranks spaced the way Word writes them', () => {
  it('moves a picture block past the nearest rank on either side', async () => {
    const editor = await openAnchors()
    setAttrs(editor, 0, { imageWrap: 'front', imageZOrder: 1024 })
    setAttrs(editor, 1, { imageWrap: 'front', imageZOrder: 2048 })
    select(editor, 0)
    bringForward(editor)
    expect(attrsOf(editor, 0).imageZOrder).toBe(2049)
    sendBackward(editor)
    expect(attrsOf(editor, 0).imageZOrder).toBe(2047)
    close(editor)
  })

  it('moves a shape past a picture block and past a sibling box of its own paragraph', async () => {
    const editor = await openDoc(
      '<w:p><w:r><w:t>Body text</w:t></w:r></w:p>' + FLOATING_PICTURE_XML,
      true,
    )
    setAttrs(editor, 0, { imageWrap: 'front', imageZOrder: 3072 })
    const pos = insertShape(editor)
    const [box] = boxesOf(editor, pos)
    setBoxes(editor, [
      { ...box, floating: true, noWrap: true, z: 1024 },
      { ...box, floating: true, noWrap: true, z: 2048 },
    ])
    bringForward(editor)
    expect(boxesOf(editor, pos).map((b) => b.z)).toEqual([2049, 2048])
    bringForward(editor)
    expect(boxesOf(editor, pos).map((b) => b.z)).toEqual([3073, 2048])
    sendBackward(editor)
    expect(boxesOf(editor, pos)[0].z).toBe(3071)
    close(editor)
  })
})

describe('a step after a save has been read back', () => {
  const ranked = (xml: string, rank: number) =>
    xml.replace(/relativeHeight="\d+"/, `relativeHeight="${251658240 + rank}"`)
  const ranksIn = (xml: string) =>
    Array.from(xml.matchAll(/relativeHeight="(\d+)"/g), (m) => Number(m[1]) - 251658240)

  async function opened(bytes: Uint8Array) {
    const parsed = await parseDocx(bytes)
    const element = document.createElement('div')
    document.body.appendChild(element)
    const editor = new Editor({
      element,
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    const save = async () =>
      saveDocx(parsed, pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks).saveBlocks)
    return { editor, save }
  }

  const savedRanks = async (bytes: Uint8Array) =>
    ranksIn(await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string'))

  it('crosses a picture block that text wraps around, on the document parsed from the saved bytes', async () => {
    const source = new Uint8Array(
      await docxWith(
        para('First') +
          ranked(shapeParagraph(1, 40, 30, 120, 60), 1024) +
          para('Second') +
          ranked(shapeParagraph(2, 260, 20, 120, 60), 2048) +
          para('Third') +
          ranked(`<w:p>${pictureRun(3, 30, 20, 90, 70)}</w:p>`, 3072) +
          para('Last'),
      ),
    )
    const first = await opened(source)
    select(first.editor, 0)
    bringForward(first.editor)
    const once = await first.save()
    expect(await savedRanks(once)).toEqual([2049, 2048, 3072])
    close(first.editor)

    const second = await opened(once)
    // the picture is read back with text wrapping square around it, and still has its rank
    expect(attrsOf(second.editor, 2)).toEqual({ imageWrap: 'square-left', imageZOrder: 3072 })
    select(second.editor, 0)
    bringForward(second.editor)
    expect(await savedRanks(await second.save())).toEqual([3073, 2048, 3072])

    select(second.editor, 2)
    sendBackward(second.editor)
    expect(await savedRanks(await second.save())).toEqual([3073, 2048, 2047])
    close(second.editor)
  })

  it('exchanges ranks with the neighbour when the rank past it is taken, before and after a re-read', async () => {
    const source = new Uint8Array(
      await docxWith(
        para('First') +
          ranked(shapeParagraph(1, 40, 30, 120, 60), 1024) +
          para('Second') +
          ranked(shapeParagraph(2, 260, 20, 120, 60), 1026) +
          para('Third') +
          ranked(`<w:p>${pictureRun(3, 30, 20, 90, 70)}</w:p>`, 1025) +
          para('Last'),
      ),
    )
    const first = await opened(source)
    select(first.editor, 0)
    bringForward(first.editor)
    const once = await first.save()
    expect(await savedRanks(once)).toEqual([1025, 1026, 1024])
    first.editor.commands.undo()
    expect(await savedRanks(await first.save())).toEqual([1024, 1026, 1025])
    close(first.editor)

    const second = await opened(once)
    // the wrapped picture took the shape's rank and kept its wrap
    expect(attrsOf(second.editor, 2)).toEqual({ imageWrap: 'square-left', imageZOrder: 1024 })
    select(second.editor, 1)
    sendBackward(second.editor)
    expect(await savedRanks(await second.save())).toEqual([1026, 1025, 1024])
    // a free rank past the neighbour is taken as before, and nobody else is renumbered
    sendBackward(second.editor)
    expect(await savedRanks(await second.save())).toEqual([1026, 1023, 1024])
    select(second.editor, 0)
    sendBackward(second.editor)
    expect(await savedRanks(await second.save())).toEqual([1024, 1023, 1026])
    expect(attrsOf(second.editor, 2)).toEqual({ imageWrap: 'square-left', imageZOrder: 1026 })
    close(second.editor)
  })

  it('exchanges ranks between boxes of one paragraph and keeps the first box mirror in step', async () => {
    const editor = await openDoc(
      '<w:p><w:r><w:t>Body text</w:t></w:r></w:p>' + FLOATING_PICTURE_XML,
      true,
    )
    setAttrs(editor, 0, { imageWrap: 'front', imageZOrder: 0 })
    const pos = insertShape(editor)
    const [box] = boxesOf(editor, pos)
    setBoxes(editor, [
      { ...box, floating: true, noWrap: true, z: 1 },
      { ...box, floating: true, noWrap: true, z: 2 },
      { ...box, floating: true, noWrap: true, z: 3 },
    ])
    editor.view.dispatch(selectBoxAt(editor.state.tr, pos, 1))
    sendBackward(editor)
    expect(boxesOf(editor, pos).map((b) => b.z)).toEqual([2, 1, 3])
    expect(editor.state.doc.nodeAt(pos)!.attrs.imageZOrder).toBe(2)
    expect(attrsOf(editor, 0).imageZOrder).toBe(0)
    // the picture block below is the neighbour now
    sendBackward(editor)
    expect(boxesOf(editor, pos).map((b) => b.z)).toEqual([2, -1, 3])
    bringForward(editor)
    bringForward(editor)
    expect(boxesOf(editor, pos).map((b) => b.z)).toEqual([1, 2, 3])
    expect(editor.state.doc.nodeAt(pos)!.attrs.imageZOrder).toBe(1)
    expect(attrsOf(editor, 0)).toEqual({ imageWrap: 'front', imageZOrder: 0 })
    close(editor)
  })

  it('counts a wrapped picture block for Bring to Front and Send to Back, and leaves one in line out', async () => {
    const editor = await openAnchors()
    setAttrs(editor, 0, { imageWrap: 'front', imageZOrder: 5 })
    setAttrs(editor, 1, { imageWrap: 'topBottom', imageZOrder: 9 })
    select(editor, 0)
    bringToFront(editor)
    expect(attrsOf(editor, 0).imageZOrder).toBe(10)
    setAttrs(editor, 1, { imageWrap: null, imageZOrder: 40 })
    select(editor, 0)
    bringForward(editor)
    expect(attrsOf(editor, 0).imageZOrder).toBe(11)
    close(editor)
  })
})

describe('shape box-model mapping', () => {
  const box = (extra: Partial<TextboxDisplay> = {}): TextboxDisplay => ({ paras: [], ...extra })

  it('shapeWrapOf reads the mode out of the box fields', () => {
    expect(shapeWrapOf(box({ behind: true }))).toBe('behind')
    expect(shapeWrapOf(box({ wrapSide: 'left' }))).toBe('square-left')
    expect(shapeWrapOf(box({ wrapSide: 'right' }))).toBe('square-right')
    expect(shapeWrapOf(box({ floating: true, pageBand: true }))).toBe('topBottom')
    expect(shapeWrapOf(box({ bandBottomPx: 40 }))).toBe('topBottom')
    expect(shapeWrapOf(box({ floating: true }))).toBe('front')
    expect(shapeWrapOf(box())).toBeNull()
  })

  it('boxWithZ floats an in-flow box, preserves a side wrap and a float mode', () => {
    expect(boxWithZ(box(), 2)).toEqual({
      paras: [],
      z: 2,
      floating: true,
      behind: false,
      noWrap: true,
    })
    const side = box({ wrapSides: true, wrapSide: 'left', wrapEdgePx: 0, wrapGapPx: 12 })
    expect(boxWithZ(side, 3)).toEqual({ ...side, z: 3 })
    const floater = box({ floating: true, behind: true, noWrap: true, z: 1 })
    expect(boxWithZ(floater, 4)).toEqual({ ...floater, z: 4 })
  })
})

describe('shape wrap and stacking commands', () => {
  it('setFloatingWrap(behind) writes the shape box and mirrors the node attr', async () => {
    const editor = await openDoc('<w:p><w:r><w:t>Body text</w:t></w:r></w:p>')
    const pos = insertShape(editor)
    setFloatingWrap(editor, 'behind')
    const boxes = boxesOf(editor, pos)
    expect(boxes[0].behind).toBe(true)
    expect(boxes[0].floating).toBe(true)
    expect(editor.state.doc.nodeAt(pos)!.attrs.imageWrap).toBe('behind')
    close(editor)
  })

  it('setFloatingWrap(square-left) sets the box side wrap', async () => {
    const editor = await openDoc('<w:p><w:r><w:t>Body text</w:t></w:r></w:p>')
    const pos = insertShape(editor)
    setFloatingWrap(editor, 'square-left')
    const boxes = boxesOf(editor, pos)
    expect(boxes[0].wrapSides).toBe(true)
    expect(boxes[0].wrapSide).toBe('left')
    expect(editor.state.doc.nodeAt(pos)!.attrs.imageWrap).toBe('square-left')
    close(editor)
  })

  it('setFloatingWrap(null) clears every wrap field from the box', async () => {
    const editor = await openDoc('<w:p><w:r><w:t>Body text</w:t></w:r></w:p>')
    const pos = insertShape(editor)
    setFloatingWrap(editor, 'behind')
    setFloatingWrap(editor, null)
    const box = boxesOf(editor, pos)[0]
    expect('floating' in box).toBe(false)
    expect('behind' in box).toBe(false)
    expect('noWrap' in box).toBe(false)
    expect('wrapSides' in box).toBe(false)
    expect('wrapSide' in box).toBe(false)
    expect('bandTopPx' in box).toBe(false)
    expect('bandBottomPx' in box).toBe(false)
    expect(shapeWrapOf(box)).toBeNull()
    expect(editor.state.doc.nodeAt(pos)!.attrs.imageWrap).toBe(SHAPE_INLINE_WRAP)
    close(editor)
  })

  it('bringToFront ranks a shape on the box model', async () => {
    const editor = await openDoc('<w:p><w:r><w:t>Body text</w:t></w:r></w:p>')
    const pos = insertShape(editor)
    bringToFront(editor)
    const boxes = boxesOf(editor, pos)
    expect(boxes[0].z).toBe(1)
    expect(boxes[0].floating).toBe(true)
    expect(editor.state.doc.nodeAt(pos)!.attrs.imageZOrder).toBe(1)
    close(editor)
  })

  it('bringToFront shares the document rank scale with floating images', async () => {
    const editor = await openDoc(
      '<w:p><w:r><w:t>Body text</w:t></w:r></w:p>' + FLOATING_PICTURE_XML,
      true,
    )
    let imagePos = -1
    editor.state.doc.descendants((node, at) => {
      if (node.type.name === 'docProtected' && node.attrs.blockType === 'image') imagePos = at
      return true
    })
    editor.view.dispatch(
      editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, imagePos)),
    )
    editor.commands.updateAttributes('docProtected', { imageWrap: 'front', imageZOrder: 3 })

    const pos = insertShape(editor)
    bringToFront(editor)
    expect(boxesOf(editor, pos)[0].z).toBe(4)
    close(editor)
  })

  it('topBottom keeps an existing band when the box has no fixed height', async () => {
    const editor = await openDoc('<w:p><w:r><w:t>Body text</w:t></w:r></w:p>')
    const pos = insertShape(editor)
    const noHeight = { ...boxesOf(editor, pos)[0] }
    delete noHeight.heightPx
    setBoxes(editor, [{ ...noHeight, bandBottomPx: 40 }])
    setFloatingWrap(editor, 'topBottom')
    const box = boxesOf(editor, pos)[0]
    expect(box.floating).toBe(true)
    expect(box.bandBottomPx).toBeGreaterThanOrEqual(40)
    close(editor)
  })

  it('topBottom drops a bandBeside flag left by a previous wrap', async () => {
    const editor = await openDoc('<w:p><w:r><w:t>Body text</w:t></w:r></w:p>')
    const pos = insertShape(editor)
    setBoxes(editor, [{ ...boxesOf(editor, pos)[0], bandBeside: true, bandBottomPx: 40 }])
    setFloatingWrap(editor, 'topBottom')
    const box = boxesOf(editor, pos)[0]
    expect('bandBeside' in box).toBe(false)
    expect(box.bandBottomPx).toBe(40)
    close(editor)
  })

  it('setFloatingWrap ignores an unknown mode', async () => {
    const editor = await openDoc('<w:p><w:r><w:t>Body text</w:t></w:r></w:p>')
    const pos = insertShape(editor)
    const before = { ...boxesOf(editor, pos)[0] }
    const wrapBefore = editor.state.doc.nodeAt(pos)!.attrs.imageWrap
    setFloatingWrap(editor, 'definitely-not-a-mode')
    expect(boxesOf(editor, pos)[0]).toEqual(before)
    expect(editor.state.doc.nodeAt(pos)!.attrs.imageWrap).toBe(wrapBefore)
    close(editor)
  })

  it('setFloatingWrap maps tight-left to the square-left box wrap', async () => {
    const editor = await openDoc('<w:p><w:r><w:t>Body text</w:t></w:r></w:p>')
    const pos = insertShape(editor)
    setFloatingWrap(editor, 'tight-left')
    const box = boxesOf(editor, pos)[0]
    expect(box.wrapSides).toBe(true)
    expect(box.wrapSide).toBe('left')
    expect(editor.state.doc.nodeAt(pos)!.attrs.imageWrap).toBe('square-left')
    close(editor)
  })

  const openFloatingPicture = async (extra: Record<string, unknown> = {}) => {
    const editor = await openDoc(FLOATING_PICTURE_XML, true)
    select(editor, 0)
    editor.commands.updateAttributes('docProtected', {
      imageWrap: 'square-left',
      imagePosH: 'left',
      imagePosV: 'top',
      imageOffsetXEmu: 9144,
      imageOffsetYEmu: 9144,
      ...extra,
    })
    return editor
  }

  it('setFloatingWrap(null) on a floating picture makes it a character of a paragraph, still selected', async () => {
    const editor = await openFloatingPicture({ imageRotDeg: 90 })
    const block = editor.state.doc.child(0).attrs
    setFloatingWrap(editor, null)
    expect(anchorPositions(editor)).toEqual([])
    const paragraph = editor.state.doc.child(0)
    expect(paragraph.type.name).toBe('docParagraph')
    // the paragraph the block stood for: its place in the file and its own properties
    expect(paragraph.attrs.docxIndex).toBe(block.docxIndex)
    expect(paragraph.childCount).toBe(1)
    const picture = paragraph.child(0)
    expect(picture.type.name).toBe('docInlineImage')
    // the file's own drawing goes with it, so what it holds is saved from its bytes
    expect(picture.attrs.xml).toContain('<wp:anchor')
    expect(picture.attrs).toMatchObject({
      dataUrl: block.imageDataUrl,
      widthPx: block.imageWidthPx,
      heightPx: block.imageHeightPx,
      rotDeg: 90,
      wrap: null,
      offsetXEmu: null,
      offsetYEmu: null,
      posH: null,
      posV: null,
    })
    const { selection } = editor.state
    expect(selection).toBeInstanceOf(NodeSelection)
    expect((selection as NodeSelection).node).toBe(picture)
    editor.commands.undo()
    expect(editor.state.doc.child(0).type.name).toBe('docProtected')
    close(editor)
  })

  it('setFloatingWrap(null) on a picture whose alternative text was edited keeps the block, which saves the edit', async () => {
    const editor = await openFloatingPicture({ imageAlt: 'Logo' })
    setFloatingWrap(editor, null)
    const attrs = editor.state.doc.nodeAt(anchorPositions(editor)[0])!.attrs
    expect(attrs).toMatchObject({ blockType: 'image', imageAlt: 'Logo', imageWrap: null })
    close(editor)
  })

  it('setFloatingWrap(null) on a picture block holding a crop clears its floating position attrs', async () => {
    const editor = await openFloatingPicture({ imageCrop: { l: 0.1, t: 0, r: 0.1, b: 0 } })
    setFloatingWrap(editor, null)
    const attrs = editor.state.doc.nodeAt(anchorPositions(editor)[0])!.attrs
    expect(attrs.blockType).toBe('image')
    expect(attrs.imageCrop).toEqual({ l: 0.1, t: 0, r: 0.1, b: 0 })
    expect(attrs.imageWrap).toBeNull()
    expect(attrs.imagePosH).toBeNull()
    expect(attrs.imagePosV).toBeNull()
    expect(attrs.imageOffsetXEmu).toBeNull()
    expect(attrs.imageOffsetYEmu).toBeNull()
    close(editor)
  })

  it('setFloatingWrap only rewrites the first box of a multi-box node', async () => {
    const editor = await openDoc('<w:p><w:r><w:t>Body text</w:t></w:r></w:p>')
    const pos = insertShape(editor)
    const second: TextboxDisplay = { paras: [{ runs: [{ text: 'second' }] }], fill: 'FF0000' }
    setBoxes(editor, [boxesOf(editor, pos)[0], second])
    setFloatingWrap(editor, 'behind')
    const boxes = boxesOf(editor, pos)
    expect(boxes[0].behind).toBe(true)
    expect(boxes[1]).toEqual(second)
    close(editor)
  })
})
