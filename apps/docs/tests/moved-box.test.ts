/**
 * A text box that text flows around, dragged: what the editor lays out must be
 * what the saved file opens as (side, edge, rows, wrap), one undo step a drag.
 */
import { Editor } from '@tiptap/core'
import { afterEach, describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import {
  buildShapeParagraphXml,
  parseDocx,
  readSectionSettings,
  saveDocx,
  textColumnEmu,
  type TextboxDisplay,
} from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { setBoxSectionLookup } from '../src/renderer/editor/moved-box'

const PX = 9525
// the test sectPr: a column of 9026 twips
const COLUMN_EMU = 5731510
const COLUMN_PX = COLUMN_EMU / PX
const POLYGON =
  '<wp:wrapPolygon edited="0"><wp:start x="0" y="0"/><wp:lineTo x="9000" y="21600"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon>'

function boxXml(o: { x?: number; y?: number; w?: number; wrap?: string; pPr?: string }): string {
  const at = (axis: string, from: string, px: number) =>
    `<wp:position${axis} relativeFrom="${from}"><wp:posOffset>${px * PX}</wp:posOffset></wp:position${axis}>`
  return buildShapeParagraphXml({
    prst: 'rect',
    withTextbox: true,
    id: 42,
    widthEmu: (o.w ?? 220) * PX,
    heightEmu: 78 * PX,
  })
    .replace(/<wp:positionH[\s\S]*?<\/wp:positionH>/, at('H', 'column', o.x ?? 0))
    .replace(/<wp:positionV[\s\S]*?<\/wp:positionV>/, at('V', 'paragraph', o.y ?? 0))
    .replace(/<wp:wrapSquare[^>]*\/>/, o.wrap ?? '<wp:wrapSquare wrapText="bothSides"/>')
    .replace('<w:p>', `<w:p>${o.pPr ?? ''}`)
}

const BODY = '<w:p><w:r><w:t>Body text</w:t></w:r></w:p>'
type Parsed = Awaited<ReturnType<typeof parseDocx>>
let editor: Editor | null = null

async function open(xml: string): Promise<Parsed> {
  const parsed = await parseDocx(await buildDocx({ bodyXml: xml + BODY }))
  editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  const settings = readSectionSettings(parsed)
  expect(textColumnEmu(settings)).toBe(COLUMN_EMU)
  setBoxSectionLookup(() => settings)
  return parsed
}

afterEach(() => {
  setBoxSectionLookup(null)
  editor?.destroy()
  editor = null
})

function drag(dx: number, dy: number): void {
  const handle = editor!.view.dom.querySelector('.doc-protected-textboxes .doc-move-handle')!
  const at = (x: number, y: number) => ({ bubbles: true, button: 0, clientX: x, clientY: y })
  handle.dispatchEvent(new MouseEvent('mousedown', at(10, 10)))
  window.dispatchEvent(new MouseEvent('mousemove', at(10 + dx, 10 + dy)))
  window.dispatchEvent(new MouseEvent('mouseup', at(10 + dx, 10 + dy)))
}

/** how a box paragraph is laid out: its wrap and offsets, and the place of its box */
function layoutOf(attrs: Record<string, unknown>): Record<string, unknown> {
  const { paras: _paras, ...box } = (attrs.textboxes as TextboxDisplay[])[0]
  return {
    box,
    wrap: attrs.imageWrap,
    x: attrs.imageOffsetXEmu,
    y: attrs.imageOffsetYEmu,
    line: attrs.anchorLine,
  }
}
const shown = () => layoutOf(editor!.state.doc.child(0).attrs)

async function saved(parsed: Parsed) {
  const plan = pmDocToSavePlan(editor!.getJSON() as PmNode, parsed.blocks)
  const bytes = await saveDocx(parsed, plan.saveBlocks)
  const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string')
  const doc = blocksToPmDoc((await parseDocx(bytes)).blocks) as { content: PmNode[] }
  // the attributes a fresh editor would give the reopened paragraph
  const reopened = editor!.schema.nodeFromJSON(doc.content[0]).attrs
  return { xml, layout: layoutOf(reopened) }
}

describe('a dragged box that text flows around', () => {
  const line = '<w:pPr><w:spacing w:after="240"/><w:rPr><w:sz w:val="40"/></w:rPr></w:pPr>'
  const tight = `<wp:wrapTight wrapText="bothSides">${POLYGON}</wp:wrapTight>`
  const through = `<wp:wrapThrough wrapText="bothSides">${POLYGON}</wp:wrapThrough>`
  it.each([
    ['along its side', {}, [80, 60], 'square-left', { wrapSide: 'left', wrapEdgePx: 80 }],
    [
      'across the middle',
      {},
      [320, 60],
      'square-right',
      { wrapSide: 'right', wrapEdgePx: COLUMN_PX - 540 },
    ],
    ['back across it', { x: 380 }, [-370, 9], 'square-left', { wrapSide: 'left', wrapEdgePx: 10 }],
    [
      'to where no text fits beside it',
      { w: 550, pPr: line },
      [26, 60],
      'square-left',
      { bandTopPx: 60, bandBottomPx: 138, floating: true },
    ],
    [
      'off the whole column',
      { w: 602, pPr: line },
      [120, 60],
      'square-right',
      { wrapSide: 'right' },
    ],
    [
      'with rows of its own',
      { wrap: '<wp:wrapTopAndBottom/>' },
      [80, 60],
      'topBottom',
      { bandTopPx: 60, bandBottomPx: 138 },
    ],
    ['with a tight outline', { wrap: tight }, [80, 60], 'tight-left', { wrapSide: 'left' }],
    ['tight across the middle', { wrap: tight }, [320, 0], 'tight-right', { wrapSide: 'right' }],
    ['with a through outline', { wrap: through }, [80, 60], 'through-left', { wrapSide: 'left' }],
  ] as const)('%s shows as the saved file opens', async (_name, from, [dx, dy], wrap, box) => {
    const parsed = await open(boxXml(from))
    const before = shown()
    drag(dx, dy)
    const after = shown()
    expect(after.wrap).toBe(wrap)
    expect(after.box).toMatchObject(
      'wrapEdgePx' in box ? { ...box, wrapEdgePx: expect.closeTo(box.wrapEdgePx, 1) } : box,
    )
    const { xml, layout } = await saved(parsed)
    expect(layout).toEqual(after)
    if (wrap.startsWith('t') && wrap !== 'topBottom') expect(xml).toContain(POLYGON)
    editor!.commands.undo()
    expect(shown()).toEqual(before)
    editor!.commands.redo()
    expect(shown()).toEqual(after)
  })

  it('goes on from where it shows when it is dragged again', async () => {
    const parsed = await open(boxXml({}))
    drag(80, 60)
    drag(30, 10)
    expect(shown()).toMatchObject({ x: 110 * PX, y: 70 * PX, box: { wrapEdgePx: 110 } })
    expect((await saved(parsed)).layout).toEqual(shown())
  })

  it.each([
    ['left', 0],
    ['right', 380],
  ])('keeps a height above its paragraph when a box on the %s goes sideways', async (_name, x) => {
    const parsed = await open(boxXml({ x, y: -90 }))
    drag(-20, 0)
    // a hand's shake is no move up or down
    drag(-20, 2)
    const { xml, layout } = await saved(parsed)
    const offsets = Array.from(xml.matchAll(/<wp:posOffset>(-?\d+)</g), (m) => Number(m[1]))
    expect(offsets).toEqual([(x - 40) * PX, -90 * PX])
    expect(layout).toEqual(shown())
    // down from where it shows, the top of its paragraph
    drag(0, 30)
    expect(shown()).toMatchObject({ x: (x - 40) * PX, y: 30 * PX })
  })

  it.each([
    ['left', 12345],
    ['right', 3630001],
  ])('keeps its place across to the last unit when a box on the %s goes down', async (_n, emu) => {
    const parsed = await open(
      boxXml({}).replace('<wp:posOffset>0</wp:posOffset>', `<wp:posOffset>${emu}</wp:posOffset>`),
    )
    drag(0, 25)
    const { xml, layout } = await saved(parsed)
    expect(xml).toContain(`<wp:posOffset>${emu}</wp:posOffset>`)
    expect(layout).toEqual(shown())
  })

  it('leaves the wrap of a paragraph with two drawings to what its first one shows', async () => {
    const second = boxXml({ x: 300 }).replaceAll('"42"', '"43"')
    const first = boxXml({})
    const parsed = await open(
      first.slice(0, first.lastIndexOf('</w:p>')) + second.slice(second.indexOf('<w:p>') + 5),
    )
    drag(70, 40)
    const { xml } = await saved(parsed)
    const offsets = Array.from(xml.matchAll(/<wp:posOffset>(-?\d+)</g), (m) => Number(m[1]) / PX)
    expect(offsets).toEqual([70, 40, 300, 0])
    expect(xml.slice(0, xml.indexOf('<wp:docPr'))).toContain('<wp:wrapNone/>')
  })

  it.each([
    ['square', '<wp:wrapSquare wrapText="bothSides"/>', '<wp:wrapSquare'],
    ['tight', tight, POLYGON],
  ])('keeps the %s wrap of a box its file centers', async (_name, wrap, kept) => {
    const parsed = await open(
      boxXml({ wrap }).replace(
        /(<wp:positionH[^>]*>)<wp:posOffset>\d+<\/wp:posOffset>/,
        '$1<wp:align>center</wp:align>',
      ),
    )
    drag(90, 30)
    const { xml, layout } = await saved(parsed)
    expect(xml).toContain(kept)
    expect(xml).not.toContain('wrapTopAndBottom')
    expect(layout).toEqual(shown())
  })

  it('saves the bytes it opened once the drag is undone', async () => {
    const parsed = await open(boxXml({}))
    drag(320, 60)
    editor!.commands.undo()
    expect(pmDocToSavePlan(editor!.getJSON() as PmNode, parsed.blocks).changedCount).toBe(0)
  })

  it('moves a box in front of the text by its offsets alone', async () => {
    const parsed = await open(boxXml({ wrap: '<wp:wrapNone/>' }))
    const { box } = shown()
    drag(80, 60)
    expect(shown().box).toEqual({ ...(box as object), offsetXEmu: 80 * PX, offsetYEmu: 60 * PX })
    expect((await saved(parsed)).xml).toContain('<wp:wrapNone/>')
  })
})
