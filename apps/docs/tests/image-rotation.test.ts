/**
 * Pictures with a pic a:xfrm rot: Word turns the bitmap about the centre of
 * its unrotated extent and lets the flow reserve the rotated bounding box, so
 * a 90° landscape photo stands upright in a portrait slot. Both the block
 * image path and the run-level docInlineImage path (table cells, paragraphs
 * mixing text and anchors) must apply the turn.
 */
import { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { parseDocx } from '@genoffice/docx-engine'
import { describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { Ribbon } from '../src/renderer/components/Ribbon'
import { computeFormatState } from '../src/renderer/components/ribbon-format-state'
import { rotateSelectedObject } from '../src/renderer/editor/arrange-target'
import { t } from '../src/renderer/i18n/locale'
import { ribbonProps } from './helpers/ribbon-props'
import { blocksToPmDoc } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  acrossAxes,
  dragAlongAxes,
  extentShiftPx,
  foldQuarterTurnMargins,
  handleAxesOf,
  quarterTurnInsetPx,
} from '../src/renderer/editor/image-rotation'

const PIC = (xfrmAttrs: string) =>
  '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:pic><pic:blipFill><a:blip r:embed="rId10"/></pic:blipFill>' +
  `<pic:spPr><a:xfrm${xfrmAttrs}><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'

/** 200×100 px landscape picture turned a quarter clockwise */
const INLINE_ROTATED =
  '<w:r><w:drawing><wp:inline><wp:extent cx="1905000" cy="952500"/>' +
  PIC(' rot="5400000"') +
  '</wp:inline></w:drawing></w:r>'

const anchorRotated = (wrap: string, posOffsetEmu: number) =>
  '<w:r><w:drawing>' +
  '<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  `<wp:positionH relativeFrom="column"><wp:posOffset>${posOffsetEmu}</wp:posOffset></wp:positionH>` +
  '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
  '<wp:extent cx="1905000" cy="952500"/>' +
  wrap +
  '<wp:docPr id="1" name="pic 1"/>' +
  PIC(' rot="5400000"') +
  '</wp:anchor></w:drawing></w:r>'

async function open(bodyXml: string) {
  const parsed = await parseDocx(await buildDocx({ bodyXml, withImage: true }))
  return new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
}

describe('quarterTurnInsetPx', () => {
  it('is half the side difference for quarter turns only', () => {
    expect(quarterTurnInsetPx(200, 100, 90)).toBe(50)
    expect(quarterTurnInsetPx(200, 100, 270)).toBe(50)
    expect(quarterTurnInsetPx(200, 100, -90)).toBe(50)
    expect(quarterTurnInsetPx(100, 200, 90)).toBe(-50)
    expect(quarterTurnInsetPx(200, 100, 180)).toBe(0)
    expect(quarterTurnInsetPx(200, 100, 45)).toBe(0)
    expect(quarterTurnInsetPx(200, 100, null)).toBe(0)
  })
})

describe('foldQuarterTurnMargins', () => {
  it('adds the inset to declared margins and leaves other declarations alone', () => {
    expect(foldQuarterTurnMargins(50, 'margin-top:-12.0px;margin-left:146.0px')).toBe(
      'margin-top:38.0px;margin-right:-50.0px;margin-bottom:50.0px;margin-left:96.0px',
    )
    expect(foldQuarterTurnMargins(50, 'margin-left:calc(28px + 1em)')).toBe(
      'margin-top:50.0px;margin-right:-50.0px;margin-bottom:50.0px;margin-left:calc(28px + 1em + -50.0px)',
    )
    expect(foldQuarterTurnMargins(0, 'margin-top:-12.0px')).toBe('margin-top:-12.0px')
    expect(foldQuarterTurnMargins(0, '')).toBe('')
  })
})

describe('rotated pictures', () => {
  it('turns a table-cell picture about its centre inside a swapped footprint', async () => {
    const editor = await open(
      '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p>' +
        INLINE_ROTATED +
        '</w:p></w:tc></w:tr></w:tbl>',
    )
    const img = editor.view.dom.querySelector<HTMLImageElement>('img.doc-inline-img')!
    expect(img.style.width).toBe('200px')
    expect(img.style.height).toBe('100px')
    expect(img.style.transform).toBe('rotate(90deg)')
    expect(img.style.marginTop).toBe('50px')
    expect(img.style.marginBottom).toBe('50px')
    expect(img.style.marginLeft).toBe('-50px')
    expect(img.style.marginRight).toBe('-50px')
    // the column clamp must meet the turned bounding box, not the extent
    expect(img.style.maxWidth).toBe('none')
    editor.destroy()
  })

  it('leaves an unrotated table-cell picture untouched', async () => {
    const editor = await open(
      '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p>' +
        INLINE_ROTATED.replace(' rot="5400000"', '') +
        '</w:p></w:tc></w:tr></w:tbl>',
    )
    const img = editor.view.dom.querySelector<HTMLImageElement>('img.doc-inline-img')!
    expect(img.style.transform).toBe('')
    expect(img.style.margin).toBe('')
    editor.destroy()
  })

  it('keeps a run-level tight float pinned at its offset and grows toward the text', async () => {
    // 1in offset: the extent box still ends at 96+200px, the text side gives
    // way by the inset (12px distance - 50px); the extent box top stays on the
    // anchor line and the turned visual reaches 50px above it (Word)
    const editor = await open(
      '<w:p><w:r><w:t>before</w:t></w:r>' +
        anchorRotated('<wp:wrapTight wrapText="left"/>', 914400) +
        '<w:r><w:t>after</w:t></w:r></w:p>',
    )
    const img = editor.view.dom.querySelector<HTMLImageElement>(
      'img.doc-inline-img--wrap-tight-right',
    )!
    expect(img.style.transform).toBe('rotate(90deg)')
    // jsdom folds the margins into a shorthand it cannot split again once a
    // var() fallback is inside: top / right / bottom / left
    expect(img.getAttribute('style')).toMatch(
      new RegExp(
        String.raw`margin: 0\.0px max\(100% - calc\(296(\.0)?px - var\(--anchor-ind,0px\) - var\(--anchor-pad,0px\)\), -1 \* var\(--doc-margin-right,0px\)\) calc\(50\.0px \+ clamp\(.*\) min\(-38\.0px, calc\(`,
      ),
    )
    editor.destroy()
  })

  it('composes the turn with the overlay translate of a run-level front anchor', async () => {
    const editor = await open(
      '<w:p><w:r><w:t>before</w:t></w:r>' +
        anchorRotated('<wp:wrapNone/>', 914400) +
        '<w:r><w:t>after</w:t></w:r></w:p>',
    )
    const img = editor.view.dom.querySelector<HTMLImageElement>(
      '.doc-inline-img-anchor > img.doc-inline-img',
    )!
    expect(img.style.transform).toBe(
      'translate(calc(96.0px - var(--anchor-ind,0px)), calc(0.0px - var(--anchor-before,0px))) rotate(90deg)',
    )
    expect(img.style.marginTop).toBe('')
    editor.destroy()
  })

  it('keeps the band gap of a run-level topBottom picture', async () => {
    const editor = await open(
      '<w:p><w:r><w:t>before</w:t></w:r>' +
        anchorRotated('<wp:wrapTopAndBottom/>', 0).replace(' distT="0" distB="0"', '') +
        '<w:r><w:t>after</w:t></w:r></w:p>',
    )
    const img = editor.view.dom.querySelector<HTMLImageElement>(
      'img.doc-inline-img--wrap-topBottom',
    )!
    expect(img.style.transform).toBe('rotate(90deg)')
    expect(img.style.marginTop).toBe('52px')
    expect(img.style.marginBottom).toBe('52px')
    // the posOffset X places the extent box (no quarter-turn inset on a wrapped picture)
    expect(img.style.marginLeft).toBe('0px')
    editor.destroy()
  })

  it('pins a run-level right float at its box when the sliver guard fires', async () => {
    // 120x100 picture (inset 10) at x=20px: visual left 30px sits in the sliver
    const editor = await open(
      '<w:p><w:r><w:t>before</w:t></w:r>' +
        anchorRotated('<wp:wrapTight wrapText="left"/>', 190500)
          .replace('<wp:extent cx="1905000" cy="952500"/>', '<wp:extent cx="1143000" cy="952500"/>')
          .replace('<a:ext cx="1905000" cy="952500"/>', '<a:ext cx="1143000" cy="952500"/>') +
        '<w:r><w:t>after</w:t></w:r></w:p>',
    )
    const img = editor.view.dom.querySelector<HTMLImageElement>(
      'img.doc-inline-img--wrap-tight-right',
    )!
    expect(img.getAttribute('style')).toMatch(
      new RegExp(
        String.raw`margin: 0\.0px max\(100% - calc\(140(\.0)?px - var\(--anchor-ind,0px\) - var\(--anchor-pad,0px\)\), -1 \* var\(--doc-margin-right,0px\)\) calc\(10\.0px \+ clamp\(.*\) 20\.0px`,
      ),
    )
    editor.destroy()
  })

  it('folds the footprint into the positioning margins of a cropped topBottom picture', async () => {
    const cropped = anchorRotated('<wp:wrapTopAndBottom/>', 914400).replace(
      '<pic:blipFill><a:blip r:embed="rId10"/></pic:blipFill>',
      '<pic:blipFill><a:blip r:embed="rId10"/><a:srcRect l="10000" r="10000"/></pic:blipFill>',
    )
    const editor = await open('<w:p>' + cropped + '</w:p>')
    const wrap = editor.view.dom.querySelector<HTMLElement>('.doc-img-crop')!
    expect(wrap.style.transform).toBe('rotate(90deg)')
    expect(wrap.style.marginLeft).toBe('96px')
    // the 50px lift of the turned visual folds into the footprint growth
    expect(wrap.style.marginTop).toBe('0px')
    expect(wrap.style.marginRight).toBe('-50px')
    expect(wrap.style.marginBottom).toBe('50px')
    editor.destroy()
  })

  it('swaps the footprint of a block-level inline picture', async () => {
    const editor = await open('<w:p>' + INLINE_ROTATED + '</w:p>')
    const img = editor.view.dom.querySelector<HTMLImageElement>(
      '.doc-protected[data-doc-protected="image"] img',
    )!
    expect(img.style.transform).toBe('rotate(90deg)')
    expect(img.style.margin).toBe('50px -50px')
    expect(img.style.maxWidth).toBe('none')
    editor.destroy()
  })
})

describe('handle axes of a turned picture (genoffice#3091)', () => {
  it('swaps the sides only where the handles sit on the quarter-turned bounds', () => {
    expect(handleAxesOf(270, 'bounds').swap).toBe(true)
    expect(handleAxesOf(-90, 'bounds').swap).toBe(true)
    expect(handleAxesOf(180, 'bounds').swap).toBe(false)
    expect(handleAxesOf(90, 'extent').swap).toBe(false)
    expect(handleAxesOf(90, 'turned')).toMatchObject({ swap: false, turnDeg: 90 })
    const axes = handleAxesOf(90, 'bounds')
    expect(acrossAxes(axes, { w: 200, h: 100 })).toEqual({ w: 100, h: 200 })
    expect(acrossAxes(axes, acrossAxes(axes, { w: 200, h: 100 }))).toEqual({ w: 200, h: 100 })
  })

  it('reads a pointer move along a frame that turns with the picture', () => {
    const near = (got: { dx: number; dy: number }, dx: number, dy: number) => {
      expect(got.dx).toBeCloseTo(dx)
      expect(got.dy).toBeCloseTo(dy)
    }
    near(dragAlongAxes(handleAxesOf(90, 'bounds'), 30, 10), 30, 10)
    // turned a quarter clockwise, the frame's east side faces down the page
    near(dragAlongAxes(handleAxesOf(90, 'turned'), 0, 30), 30, 0)
    near(dragAlongAxes(handleAxesOf(180, 'turned'), -30, 0), 30, 0)
    near(dragAlongAxes(handleAxesOf(0, 'turned', { flipH: true }), -30, 5), 30, 5)
  })

  it('moves the extent so the side across from the handle stays put', () => {
    const shift = (rot: number, frame: 'bounds' | 'turned', sides: object, next: object) => {
      const got = extentShiftPx(
        handleAxesOf(rot, frame),
        sides,
        { w: 200, h: 100 },
        next as { w: number; h: number },
      )
      return { x: Math.round(got.x), y: Math.round(got.y) }
    }
    expect(shift(0, 'bounds', { east: true }, { w: 240, h: 100 })).toEqual({ x: 0, y: 0 })
    expect(shift(0, 'bounds', { west: true }, { w: 240, h: 100 })).toEqual({ x: -40, y: 0 })
    // the covered box is 100 wide: its east side takes the height from 100 to 140
    expect(shift(90, 'bounds', { east: true }, { w: 200, h: 140 })).toEqual({ x: 20, y: -20 })
    expect(shift(90, 'bounds', { west: true }, { w: 200, h: 140 })).toEqual({ x: -20, y: -20 })
    expect(shift(180, 'turned', { east: true }, { w: 240, h: 100 })).toEqual({ x: -40, y: 0 })
  })
})

describe('dragging a handle of a quarter-turned picture (genoffice#3091)', () => {
  const drag = (handle: Element, dx: number, dy: number) => {
    const at = (type: string, x: number, y: number) =>
      new MouseEvent(type, { bubbles: true, cancelable: true, button: 0, clientX: x, clientY: y })
    handle.dispatchEvent(at('mousedown', 100, 100))
    window.dispatchEvent(at('mousemove', 100 + dx, 100 + dy))
    window.dispatchEvent(at('mouseup', 100 + dx, 100 + dy))
  }
  const pictureAttrs = (editor: Editor, type: string) => {
    let found: Record<string, unknown> | null = null
    editor.state.doc.descendants((node) => {
      if (node.type.name === type && !found) found = node.attrs
    })
    return found as unknown as Record<string, unknown>
  }

  it('sizes the side the handle is on: a picture block', async () => {
    const editor = await open(`<w:p>${INLINE_ROTATED}</w:p>`)
    const handle = (dir: string) => editor.view.dom.querySelector(`.img-resize-handle-${dir}`)!
    drag(handle('e'), 40, 0)
    // 200x100 turned a quarter covers 100x200: its east side is the picture's height
    expect(pictureAttrs(editor, 'docProtected')).toMatchObject({
      imageWidthPx: 200,
      imageHeightPx: 140,
      imageRotDeg: 90,
    })
    drag(handle('s'), 0, 30)
    expect(pictureAttrs(editor, 'docProtected')).toMatchObject({
      imageWidthPx: 230,
      imageHeightPx: 140,
    })
    drag(handle('w'), 20, 0)
    expect(pictureAttrs(editor, 'docProtected')).toMatchObject({
      imageWidthPx: 230,
      imageHeightPx: 120,
    })
    editor.destroy()
  })

  it('sizes the side the handle is on: a picture in a table cell', async () => {
    const editor = await open(
      '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p>' +
        INLINE_ROTATED +
        '</w:p></w:tc></w:tr></w:tbl>',
    )
    // jsdom has no hit testing: the cell drag that reads it first finds nothing
    document.elementFromPoint = () => null
    drag(editor.view.dom.querySelector('.doc-inline-pic .img-resize-handle-e')!, 40, 0)
    expect(pictureAttrs(editor, 'docInlineImage')).toMatchObject({
      widthPx: 200,
      heightPx: 140,
      rotDeg: 90,
    })
    drag(editor.view.dom.querySelector('.doc-inline-pic .img-resize-handle-n')!, 0, -30)
    expect(pictureAttrs(editor, 'docInlineImage')).toMatchObject({ widthPx: 230, heightPx: 140 })
    editor.destroy()
  })

  it('leaves the handles of an unturned picture as they were', async () => {
    const editor = await open(`<w:p>${INLINE_ROTATED.replace(' rot="5400000"', '')}</w:p>`)
    drag(editor.view.dom.querySelector('.img-resize-handle-e')!, 40, 0)
    expect(pictureAttrs(editor, 'docProtected')).toMatchObject({
      imageWidthPx: 240,
      imageHeightPx: 100,
    })
    editor.destroy()
  })

  it('keeps the far side of a floating picture where it is', async () => {
    const editor = await open(
      `<w:p>${anchorRotated('<wp:wrapSquare wrapText="bothSides"/>', 914400)}</w:p>`,
    )
    const before = pictureAttrs(editor, 'docProtected')
    expect(before).toMatchObject({ imageWidthPx: 200, imageHeightPx: 100 })
    drag(editor.view.dom.querySelector('.img-resize-handle-e')!, 40, 0)
    const after = pictureAttrs(editor, 'docProtected')
    expect(after).toMatchObject({ imageWidthPx: 200, imageHeightPx: 140 })
    // the extent's corner follows the centre: 20px right and 20px up
    expect(Number(after.imageOffsetXEmu) - Number(before.imageOffsetXEmu)).toBe(20 * 9525)
    expect(Number(after.imageOffsetYEmu) - Number(before.imageOffsetYEmu)).toBe(-20 * 9525)
    editor.destroy()
  })
})

describe('Picture Format ribbon dimensions', () => {
  it.each(['block', 'inline'])(
    'uses the page axes for a quarter-turned %s picture',
    async (kind) => {
      const body = '<w:p>' + INLINE_ROTATED + '</w:p>'
      const editor = await open(
        kind === 'block'
          ? body
          : '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>' +
              body +
              '</w:tc></w:tr></w:tbl>',
      )
      const container = document.body.appendChild(document.createElement('div'))
      const root = createRoot(container)
      const globals = globalThis as typeof globalThis & { IS_REACT_ACT_ENVIRONMENT?: boolean }
      const previous = globals.IS_REACT_ACT_ENVIRONMENT
      globals.IS_REACT_ACT_ENVIRONMENT = true
      try {
        const inline = kind === 'inline'
        let pos = -1
        editor.state.doc.descendants((node, at) => {
          if (inline ? node.type.name === 'docInlineImage' : node.attrs.blockType === 'image') {
            pos = at
          }
        })
        expect(pos).toBeGreaterThanOrEqual(0)
        editor.view.dispatch(
          editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos)),
        )
        const ribbonSize = () => {
          const { imageWidthPx, imageHeightPx } = computeFormatState(editor)
          return [imageWidthPx, imageHeightPx]
        }
        expect(ribbonSize()).toEqual([100, 200])
        expect(rotateSelectedObject(editor, null, 90)).toBe(true)
        expect(ribbonSize()).toEqual([200, 100])
        expect(rotateSelectedObject(editor, null, 90)).toBe(true)
        expect(ribbonSize()).toEqual([100, 200])

        act(() =>
          root.render(createElement(Ribbon, ribbonProps(editor, computeFormatState(editor)))),
        )
        const width = container.querySelector<HTMLInputElement>(
          `input[aria-label="${t('ribbonPicWidth')}"]`,
        )!
        const ratio = container.querySelector<HTMLInputElement>('.table-tool-check input')!
        expect(width).toBeTruthy()
        act(() => ratio.click())
        act(() => {
          width.focus()
          width.value = '112.5pt'
          width.blur()
        })

        const { attrs } = editor.state.doc.nodeAt(pos)!
        expect(
          inline ? [attrs.widthPx, attrs.heightPx] : [attrs.imageWidthPx, attrs.imageHeightPx],
        ).toEqual([200, 150])
        expect(ribbonSize()).toEqual([150, 200])
      } finally {
        act(() => root.unmount())
        container.remove()
        editor.destroy()
        globals.IS_REACT_ACT_ENVIRONMENT = previous
      }
    },
  )
})
