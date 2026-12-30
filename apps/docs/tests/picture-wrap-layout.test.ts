/**
 * Word's Tight and Through in the Wrap Text menu, the distance from text and
 * the frame an offset measures from in Size and Position (genoffice#3193).
 */
import { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import { parseDocx, saveDocx, type Run } from '@genoffice/docx-engine'
import { describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { WRAP_OPTIONS } from '../src/renderer/components/ContextMenu'
import { arrangeStateOf, wrapModeOf, wrapOnItsSide } from '../src/renderer/editor/arrange-target'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { setFloatingWrap } from '../src/renderer/editor/floating-z-order'
import {
  honouredWrapDistSides,
  measureFrameOrigins,
  pictureLayoutFacts,
  restatableAxes,
  restatedOffset,
  shownWrapDistPx,
} from '../src/renderer/editor/picture-layout'
import { applyPictureGeometry, selectedPictureGeometry } from '../src/renderer/editor/picture-props'

const EMU = 9525
const SQUARE = '<wp:wrapSquare wrapText="bothSides"/>'
const TIGHT =
  '<wp:wrapTight wrapText="bothSides"><wp:wrapPolygon edited="0"><wp:start x="0" y="0"/>' +
  '<wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/>' +
  '<wp:lineTo x="0" y="0"/></wp:wrapPolygon></wp:wrapTight>'

const anchored = (o: { wrap?: string; relH?: string; relV?: string; x?: number; y?: number }) =>
  '<w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" ' +
  'relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  `<wp:positionH relativeFrom="${o.relH ?? 'column'}"><wp:posOffset>${o.x ?? 476250}</wp:posOffset></wp:positionH>` +
  `<wp:positionV relativeFrom="${o.relV ?? 'paragraph'}"><wp:posOffset>${o.y ?? 0}</wp:posOffset></wp:positionV>` +
  `<wp:extent cx="1905000" cy="1270000"/>${o.wrap ?? SQUARE}<wp:docPr id="1" name="Picture 1"/>` +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="Picture 1"/><pic:cNvPicPr/></pic:nvPicPr>' +
  '<pic:blipFill><a:blip r:embed="rId10"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="1270000"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
  '</a:graphicData></a:graphic></wp:anchor></w:drawing>'

const amongText = (drawing: string) =>
  `<w:p><w:r><w:t>Text that wraps around the picture.</w:t></w:r><w:r>${drawing}</w:r></w:p>` +
  '<w:p><w:r><w:t>Next paragraph.</w:t></w:r></w:p>'

const alone = (drawing: string) =>
  `<w:p><w:r>${drawing}</w:r></w:p><w:p><w:r><w:t>Next paragraph.</w:t></w:r></w:p>`

async function open(bodyXml: string) {
  const source = await buildDocx({ bodyXml, withImage: true })
  const parsed = await parseDocx(source)
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  let pos = -1
  editor.state.doc.descendants((node, at) => {
    if (pos === -1 && (node.type.name === 'docInlineImage' || node.attrs.blockType === 'image'))
      pos = at
  })
  editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos)))
  const attrs = () => editor.state.doc.nodeAt(pos)!.attrs
  return { editor, parsed, source, pos, attrs }
}

async function saved(editor: Editor, parsed: Awaited<ReturnType<typeof parseDocx>>) {
  const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
  const bytes = await saveDocx(parsed, plan.saveBlocks)
  const reparsed = await parseDocx(bytes)
  const runs = reparsed.blocks.flatMap((block) => ('runs' in block ? (block.runs ?? []) : []))
  const block = reparsed.blocks.find((b) => b.type === 'image')
  return {
    bytes,
    run: runs.find((run: Run) => run.image)?.image,
    block,
    blockXml: block?.originalXml ?? '',
  }
}

describe('Wrap Text menu', () => {
  it('lists Tight and Through after Square, as Word does, for pictures only', () => {
    expect(WRAP_OPTIONS.map((o) => o.value)).toEqual([
      null,
      'square',
      'tight',
      'through',
      'topBottom',
      'behind',
      'front',
    ])
    expect(WRAP_OPTIONS.filter((o) => o.picturesOnly).map((o) => o.value)).toEqual([
      'tight',
      'through',
    ])
  })

  it('keeps the picture on its side when the mode changes, and starts a new one on the left', () => {
    const at = (wrap: string | null, posH: string | null = null) => ({ wrap, posH })
    expect(wrapOnItsSide('tight', at('square-right'))).toBe('tight-right')
    expect(wrapOnItsSide('square', at('through-left', 'right'))).toBe('square-left')
    expect(wrapOnItsSide('square', at('front', 'right'))).toBe('square-right')
    expect(wrapOnItsSide('through', at(null))).toBe('through-left')
    expect(wrapOnItsSide('behind', at('square-right'))).toBe('behind')
  })

  it('names the wrap of a picture the file already wraps tight', async () => {
    const run = await open(amongText(anchored({ wrap: TIGHT })))
    expect(arrangeStateOf(run.editor, null)).toMatchObject({
      kind: 'runPicture',
      wrap: 'tight-left',
    })
    expect(
      WRAP_OPTIONS.filter((o) => o.value === wrapModeOf(arrangeStateOf(run.editor, null).wrap)),
    ).toHaveLength(1)
    run.editor.destroy()
    const block = await open(
      alone(anchored({ wrap: TIGHT.replaceAll('wrapTight', 'wrapThrough') })),
    )
    expect(arrangeStateOf(block.editor, null)).toMatchObject({
      kind: 'blockPicture',
      wrap: 'through-left',
    })
    block.editor.destroy()
  })
})

describe('Tight and Through on save', () => {
  it('a picture in a run of text keeps its place and gets a polygon', async () => {
    const { editor, parsed, attrs } = await open(amongText(anchored({ relH: 'page', y: 95250 })))
    setFloatingWrap(editor, 'tight-left')
    expect(attrs().wrap).toBe('tight-left')
    const tight = await saved(editor, parsed)
    expect(tight.run?.wrap).toBe('tight-left')
    expect(tight.run?.xml).toContain(TIGHT)
    expect(tight.run?.xml).toContain(
      '<wp:positionH relativeFrom="page"><wp:posOffset>476250</wp:posOffset></wp:positionH>',
    )
    expect(tight.run?.xml).toContain('<wp:posOffset>95250</wp:posOffset>')

    setFloatingWrap(editor, 'through-left')
    const through = await saved(editor, parsed)
    expect(through.run?.wrap).toBe('through-left')
    expect(through.run?.xml).toMatch(/<wp:wrapThrough wrapText="bothSides"><wp:wrapPolygon /)
    expect(through.run?.xml).not.toContain('wp:wrapTight')
    editor.destroy()
  })

  it('a picture block keeps its anchor, offsets and distances on the same side', async () => {
    const drawing = anchored({ relV: 'page', y: 1905000 }).replace('distT="0"', 'distT="63500"')
    const { editor, parsed, attrs, source } = await open(alone(drawing))
    expect(attrs().imageWrap).toBe('square-left')
    expect(
      await saveDocx(parsed, pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks).saveBlocks),
    ).toEqual(source)
    setFloatingWrap(editor, 'tight-left')
    const { block, blockXml } = await saved(editor, parsed)
    expect(block?.imageWrap).toBe('tight-left')
    expect(blockXml).toContain(TIGHT)
    expect(blockXml).toContain('distT="63500" distB="0" distL="114300" distR="114300"')
    expect(blockXml).toContain(
      '<wp:positionV relativeFrom="page"><wp:posOffset>1905000</wp:posOffset></wp:positionV>',
    )
    expect(blockXml).toContain('<wp:posOffset>476250</wp:posOffset>')
    editor.destroy()
  })

  it('a picture block given another wrap keeps its distances', async () => {
    const drawing = anchored({}).replace('distB="0"', 'distB="127000"')
    const { editor, parsed } = await open(alone(drawing))
    setFloatingWrap(editor, 'topBottom')
    const { block, blockXml } = await saved(editor, parsed)
    expect(block?.imageWrap).toBe('topBottom')
    expect(blockXml).toContain('distT="0" distB="127000" distL="114300" distR="114300"')
    editor.destroy()
  })

  it('an in-line picture block made tight is anchored with a polygon', async () => {
    const inline = anchored({})
      .replace(/<wp:anchor[^>]*>/, '<wp:inline distT="0" distB="0" distL="0" distR="0">')
      .replace(/<wp:simplePos[\s\S]*?<\/wp:positionV>/, '')
      .replace(SQUARE, '')
      .replace('</wp:anchor>', '</wp:inline>')
    const { editor, parsed } = await open(alone(inline))
    setFloatingWrap(editor, 'tight-right')
    const { block, blockXml } = await saved(editor, parsed)
    expect(block?.imageWrap).toBe('tight-right')
    expect(blockXml).toContain(TIGHT)
    editor.destroy()
  })
})

describe('the sides whose distance from text the page keeps clear', () => {
  const sides = (inline: boolean, attrs: Record<string, unknown>) =>
    honouredWrapDistSides(pictureLayoutFacts(inline, attrs))
  const size = { widthPx: 200, heightPx: 100, imageWidthPx: 200, imageHeightPx: 100 }

  it('offers the text side, and the top and bottom of a square or a band', () => {
    expect(sides(true, { ...size, wrap: 'square-left' })).toEqual(['top', 'bottom', 'right'])
    expect(sides(true, { ...size, wrap: 'square-right' })).toEqual(['top', 'bottom', 'left'])
    expect(sides(false, { ...size, imageWrap: 'topBottom' })).toEqual(['top', 'bottom'])
    expect(sides(false, { ...size, imageWrap: 'square-right' })).toEqual(['top', 'bottom', 'left'])
  })

  it('offers the sides alone for tight and through, like Word', () => {
    expect(sides(true, { ...size, wrap: 'tight-left' })).toEqual(['right'])
    expect(sides(false, { ...size, imageWrap: 'through-right' })).toEqual(['left'])
  })

  it('offers none in line, in front of or behind the text', () => {
    for (const wrap of [null, 'front', 'behind']) {
      expect(sides(true, { ...size, wrap })).toEqual([])
      expect(sides(false, { ...size, imageWrap: wrap })).toEqual([])
    }
  })

  it('leaves out the top where a vertical position places the picture', () => {
    expect(sides(true, { ...size, wrap: 'square-left', offsetYEmu: 95250 })).toEqual([
      'bottom',
      'right',
    ])
    expect(sides(true, { ...size, wrap: 'square-left', offsetYEmu: 0, relV: 'page' })).toEqual([
      'bottom',
      'right',
    ])
    expect(sides(true, { ...size, wrap: 'square-left', lineCenterV: true })).toEqual([
      'bottom',
      'right',
    ])
    expect(sides(false, { ...size, imageWrap: 'square-left', imageRotDeg: 90 })).toEqual([
      'bottom',
      'right',
    ])
    expect(sides(false, { ...size, imageWrap: 'topBottom', imageOffsetYEmu: 0 })).toEqual([
      'top',
      'bottom',
    ])
  })

  it('offers the bottom alone for a picture block drawn as a band', () => {
    expect(
      sides(false, { ...size, imageWrap: 'square-left', imageBand: true, imageOffsetXEmu: 0 }),
    ).toEqual(['bottom'])
  })

  it('shows the gap the page draws for a side the file does not name', () => {
    const attrs = { ...size, wrap: 'square-left', wrapDistTopEmu: 63500 }
    const shown = shownWrapDistPx(pictureLayoutFacts(true, attrs), attrs)
    expect(shown.top).toBeCloseTo(63500 / EMU)
    expect(shown).toMatchObject({ bottom: 0, right: 12 })
    expect(shown.left).toBeUndefined()
  })
})

describe('restating an offset in another frame', () => {
  const h = { column: 96, margin: 96, page: 0 }
  const v = { paragraph: 310.5, margin: 96, page: 0 }

  it('keeps the picture where it is on the page', () => {
    expect(restatedOffset(50, 'column', 'page', h)).toBe(146)
    expect(restatedOffset(146, 'page', 'margin', h)).toBe(50)
    expect(restatedOffset(50, 'column', 'margin', h)).toBe(50)
    expect(restatedOffset(10, 'paragraph', 'page', v)).toBe(320.5)
    expect(restatedOffset(320.5, 'page', 'paragraph', v)).toBe(10)
    expect(restatedOffset(10, 'paragraph', 'margin', v)).toBe(224.5)
    expect(restatedOffset(-20, 'margin', 'page', v)).toBe(76)
  })

  it('has no answer for a frame the page does not place', () => {
    expect(restatedOffset(10, 'line', 'page', v)).toBeNull()
    expect(restatedOffset(10, 'column', 'page', null)).toBeNull()
    expect(restatedOffset(10, 'line', 'line', null)).toBe(10)
  })

  it('offers the vertical frame where the page lays it out', () => {
    const axes = (inline: boolean, attrs: Record<string, unknown>) =>
      restatableAxes(pictureLayoutFacts(inline, attrs))
    expect(axes(true, { wrap: 'front' })).toEqual({ h: true, v: true })
    expect(axes(true, { wrap: 'square-left' })).toEqual({ h: true, v: false })
    expect(axes(true, { wrap: 'behind', relV: 'line' })).toEqual({ h: true, v: false })
    expect(axes(false, { imageWrap: 'square-left' })).toEqual({ h: true, v: true })
    expect(axes(false, { imageWrap: null })).toEqual({ h: false, v: false })
    expect(axes(false, { imageWrap: 'square-left', imageBand: true, imageOffsetXEmu: 0 })).toEqual({
      h: false,
      v: false,
    })
  })
})

describe('Size and Position: distance from text and frames', () => {
  it('reads and writes the distances of a picture in a run of text', async () => {
    // a height in whole px: the dialog rounds the size it hands back
    const { editor, parsed, attrs, source } = await open(
      amongText(anchored({}).replaceAll('1270000', '952500')),
    )
    const current = selectedPictureGeometry(editor)!
    expect(current.wrapDistPx).toEqual({ top: 0, bottom: 0, right: 12 })
    expect(current.frame).toEqual({ h: 'column', v: 'paragraph' })

    // OK with nothing changed leaves the file as it is
    applyPictureGeometry(editor, current)
    expect(
      await saveDocx(parsed, pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks).saveBlocks),
    ).toEqual(source)

    applyPictureGeometry(editor, {
      ...current,
      wrapDistPx: { top: 6, bottom: 0, right: 24, left: 99 },
    })
    expect(attrs()).toMatchObject({
      wrapDistTopEmu: 6 * EMU,
      wrapDistBottomEmu: 0,
      wrapDistLeftEmu: 114300,
      wrapDistRightEmu: 24 * EMU,
    })
    const { run } = await saved(editor, parsed)
    expect(run?.xml).toContain(`distT="${6 * EMU}" distB="0" distL="114300" distR="${24 * EMU}"`)
    editor.commands.undo()
    expect(attrs().wrapDistRightEmu).toBe(114300)
    editor.destroy()
  })

  it('writes the frames of a picture in a run of text with the restated offsets', async () => {
    const { editor, parsed, attrs } = await open(
      amongText(anchored({ wrap: '<wp:wrapNone/>', x: 476250, y: 95250 })),
    )
    const current = selectedPictureGeometry(editor)!
    expect(current.offsetPx).toEqual({ x: 50, y: 10 })
    applyPictureGeometry(editor, {
      ...current,
      offsetPx: { x: 146, y: 320 },
      frame: { h: 'page', v: 'margin' },
    })
    expect(attrs()).toMatchObject({
      relH: 'page',
      relV: 'margin',
      offsetXEmu: 146 * EMU,
      offsetYEmu: 320 * EMU,
    })
    expect(selectedPictureGeometry(editor)!.frame).toEqual({ h: 'page', v: 'margin' })
    const { run } = await saved(editor, parsed)
    expect(run?.xml).toContain(
      `<wp:positionH relativeFrom="page"><wp:posOffset>${146 * EMU}</wp:posOffset></wp:positionH>`,
    )
    expect(run?.xml).toContain(
      `<wp:positionV relativeFrom="margin"><wp:posOffset>${320 * EMU}</wp:posOffset></wp:positionV>`,
    )
    expect(run).toMatchObject({ relH: 'page', relV: 'margin' })
    editor.destroy()
  })

  it('writes the distances and frames of a picture block', async () => {
    const { editor, parsed, attrs } = await open(
      alone(anchored({ relH: 'page', x: 1390650, y: 0 })),
    )
    const current = selectedPictureGeometry(editor)!
    expect(current.frame).toEqual({ h: 'page', v: 'paragraph' })
    expect(current.wrapDistPx).toEqual({ top: 0, bottom: 0, right: 12 })
    applyPictureGeometry(editor, {
      ...current,
      offsetPx: { x: 50, y: 0 },
      frame: { h: 'column', v: 'paragraph' },
      wrapDistPx: { top: 0, bottom: 8, right: 12 },
    })
    expect(attrs()).toMatchObject({
      imageRelH: null,
      imageOffsetXEmu: 50 * EMU,
      imageWrapDistBottomEmu: 8 * EMU,
    })
    const { block, blockXml } = await saved(editor, parsed)
    expect(blockXml).toContain(
      `<wp:positionH relativeFrom="column"><wp:posOffset>${50 * EMU}</wp:posOffset></wp:positionH>`,
    )
    expect(blockXml).toContain(
      '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>',
    )
    expect(blockXml).toContain(`distT="0" distB="${8 * EMU}" distL="114300" distR="114300"`)
    expect(blockXml).toContain(SQUARE)
    expect(block?.imageRelH).toBeUndefined()
    editor.destroy()
  })

  it('measures where the frames start from the paper, its margins and the anchor paragraph', async () => {
    const { editor, pos } = await open(amongText(anchored({ wrap: '<wp:wrapNone/>' })))
    const paper = document.createElement('div')
    paper.className = 'doc-page'
    paper.style.padding = '96px 120px'
    document.body.appendChild(paper)
    paper.appendChild(editor.view.dom)
    const rect = (left: number, top: number, width: number, height: number) =>
      ({ left, top, width, height, right: left + width, bottom: top + height }) as DOMRect
    const real = Element.prototype.getBoundingClientRect
    Element.prototype.getBoundingClientRect = function (this: Element) {
      return this === paper ? rect(100, 50, 816, 1056) : rect(220, 300, 576, 20)
    }
    try {
      expect(measureFrameOrigins(editor.view, pos)).toEqual({
        h: { column: 120, margin: 120, page: 0 },
        v: { paragraph: 250, margin: 96, page: 0 },
      })
      const geometry = selectedPictureGeometry(editor)!
      expect(restatedOffset(geometry.offsetPx!.x, 'column', 'page', geometry.frameOrigins.h)).toBe(
        170,
      )
    } finally {
      Element.prototype.getBoundingClientRect = real
      paper.remove()
    }
    editor.destroy()
  })

  it('offers no frame to restate in where the page was not measured', async () => {
    const { editor } = await open(amongText(anchored({})))
    expect(selectedPictureGeometry(editor)!.frameOrigins).toEqual({ h: null, v: null })
    editor.destroy()
  })
})

describe('a frame the page does not lay out', () => {
  const patch = (editor: Editor, pos: number, attrs: Record<string, unknown>) => {
    const node = editor.state.doc.nodeAt(pos)!
    const tr = editor.state.tr.setNodeMarkup(pos, undefined, { ...node.attrs, ...attrs })
    editor.view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, pos)))
  }

  it('is shown as itself and has no frame to be restated in', async () => {
    for (const [relH, relV] of [
      ['character', 'paragraph'],
      ['leftMargin', 'topMargin'],
      ['outsideMargin', 'line'],
    ]) {
      for (const body of [alone, amongText]) {
        const { editor, pos } = await open(body(anchored({ relH, relV, wrap: '<wp:wrapNone/>' })))
        const geometry = selectedPictureGeometry(editor)!
        expect(geometry.frame).toEqual({
          h: relH,
          v: relV === 'paragraph' ? 'paragraph' : relV,
        })
        const facts = pictureLayoutFacts(
          editor.state.doc.nodeAt(pos)!.type.name === 'docInlineImage',
          editor.state.doc.nodeAt(pos)!.attrs,
        )
        expect(restatableAxes(facts)).toEqual({ h: false, v: relV === 'paragraph' })
        editor.destroy()
      }
    }
  })

  it('keeps a character frame when the other axis of a picture block is restated', async () => {
    const { editor, parsed, pos } = await open(alone(anchored({ relH: 'character', y: 95250 })))
    const current = selectedPictureGeometry(editor)!
    applyPictureGeometry(editor, {
      ...current,
      offsetPx: { x: current.offsetPx!.x, y: 300 },
      frame: { h: current.frame.h, v: 'page' },
    })
    expect(editor.state.doc.nodeAt(pos)!.attrs).toMatchObject({
      imageRelH: null,
      imageRelV: 'page',
    })
    const { blockXml } = await saved(editor, parsed)
    expect(blockXml).toContain(
      '<wp:positionH relativeFrom="character"><wp:posOffset>476250</wp:posOffset></wp:positionH>',
    )
    expect(blockXml).toContain(
      `<wp:positionV relativeFrom="page"><wp:posOffset>${300 * EMU}</wp:posOffset></wp:positionV>`,
    )
    editor.destroy()
  })

  it('keeps a line frame through a horizontal restating and a wrap change before the save', async () => {
    const { editor, parsed, pos } = await open(
      alone(anchored({ relV: 'line', y: 95250 }).replace('distT="0"', 'distT="63500"')),
    )
    patch(editor, pos, { imageRelH: 'page', imageOffsetXEmu: 1390650 })
    setFloatingWrap(editor, 'topBottom')
    const { block, blockXml } = await saved(editor, parsed)
    expect(block?.imageWrap).toBe('topBottom')
    expect(blockXml).toContain(
      '<wp:positionH relativeFrom="page"><wp:posOffset>1390650</wp:posOffset></wp:positionH>',
    )
    expect(blockXml).toContain(
      '<wp:positionV relativeFrom="line"><wp:posOffset>95250</wp:posOffset></wp:positionV>',
    )
    expect(blockXml).toContain('distT="63500"')
    editor.destroy()
  })

  it('a wrap change alone leaves the offsets and frames the file had', async () => {
    for (const wrap of ['topBottom', 'front', 'behind', 'tight-left', 'square-right'] as const) {
      const { editor, parsed } = await open(
        alone(anchored({ relH: 'page', relV: 'margin', x: 1390650, y: 95250 })),
      )
      setFloatingWrap(editor, wrap)
      const { block, blockXml } = await saved(editor, parsed)
      expect(block?.imageWrap).toBe(wrap)
      expect(blockXml).toContain(
        '<wp:positionH relativeFrom="page"><wp:posOffset>1390650</wp:posOffset></wp:positionH>',
      )
      expect(blockXml).toContain(
        '<wp:positionV relativeFrom="margin"><wp:posOffset>95250</wp:posOffset></wp:positionV>',
      )
      editor.destroy()
    }
  })

  it('a side flip of a picture placed by an offset is read back on the new side', async () => {
    for (const body of [alone, amongText]) {
      const { editor, parsed } = await open(body(anchored({ wrap: TIGHT })))
      setFloatingWrap(editor, 'tight-right')
      const { block, run } = await saved(editor, parsed)
      const xml = block?.originalXml ?? run?.xml ?? ''
      expect(block?.imageWrap ?? run?.wrap).toBe('tight-right')
      expect(xml).toContain('<wp:posOffset>476250</wp:posOffset>')
      expect(xml).toContain('<wp:wrapTight wrapText="left"><wp:wrapPolygon edited="0">')
      editor.destroy()
    }
  })
})
