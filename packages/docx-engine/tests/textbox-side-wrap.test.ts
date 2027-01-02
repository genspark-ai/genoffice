import { describe, expect, it } from 'vitest'
import { parseDocx } from '../src/parse'
import { buildDocx } from './helpers/build-docx'

// test sectPr: A4 with 1440-twip margins → column = 9026 twips = 5731510 EMU
const COL_EMU = 5731510
const MARGIN_EMU = 914400

function callout(o: { x: number; cx: number; relH?: string; y?: number }): string {
  return (
    `<w:p><w:r><w:drawing>` +
    `<wp:anchor distT="45720" distB="45720" distL="114300" distR="114300" simplePos="0" ` +
    `relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">` +
    `<wp:simplePos x="0" y="0"/>` +
    `<wp:positionH relativeFrom="${o.relH ?? 'column'}"><wp:posOffset>${o.x}</wp:posOffset></wp:positionH>` +
    `<wp:positionV relativeFrom="paragraph"><wp:posOffset>${o.y ?? -900000}</wp:posOffset></wp:positionV>` +
    `<wp:extent cx="${o.cx}" cy="1000000"/><wp:wrapSquare wrapText="bothSides"/>` +
    `<wp:docPr id="7" name="Zone de texte 2"/><a:graphic>` +
    `<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">` +
    `<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/>` +
    `<a:ext cx="${o.cx}" cy="1000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
    `<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></wps:spPr>` +
    `<wps:txbx><w:txbxContent><w:p><w:r><w:t>Callout</w:t></w:r></w:p></w:txbxContent></wps:txbx>` +
    `<wps:bodyPr wrap="square" anchor="t"><a:noAutofit/></wps:bodyPr></wps:wsp>` +
    `</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>` +
    `<w:r><w:t>Body text of the anchor paragraph.</w:t></w:r></w:p>`
  )
}

describe('in-column wrapSquare textbox: side wrap', () => {
  it('floats a right-hand box on the right, keeping its page-relative X', async () => {
    const doc = await parseDocx(
      await buildDocx({ bodyXml: callout({ relH: 'page', x: MARGIN_EMU + 3500000, cx: 2000000 }) }),
    )
    const [box] = doc.blocks[0].textboxes!
    expect(box.floating).toBeUndefined()
    expect(box.bandBottomPx).toBeUndefined()
    expect(box.wrapSide).toBe('right')
    expect(box.wrapEdgePx).toBeCloseTo((COL_EMU - 3500000 - 2000000) / 9525, 1)
    expect(box.wrapGapPx).toBeCloseTo(12, 1)
  })

  it('floats a left-hand box on the left', async () => {
    const doc = await parseDocx(await buildDocx({ bodyXml: callout({ x: 0, cx: 2000000 }) }))
    const [box] = doc.blocks[0].textboxes!
    expect(box.wrapSide).toBe('left')
    expect(box.wrapEdgePx).toBe(0)
  })

  it('leaves a column-spanning box to the band path', async () => {
    const doc = await parseDocx(await buildDocx({ bodyXml: callout({ x: 0, cx: 5600000 }) }))
    const [box] = doc.blocks[0].textboxes!
    expect(box.wrapSide).toBeUndefined()
    expect(box.floating).toBe(true)
  })

  // Word goes by the text then, so the room beside it isn't known from the file (#3547)
  it('floats a column-spanning box on the left when it fits its text', async () => {
    const fits = (o: { x: number; cx: number }) =>
      callout(o).replace('wrap="square" anchor="t"><a:noAutofit/>', 'wrap="none"><a:spAutoFit/>')
    for (const at of [
      { x: 0, cx: 5600000 },
      { x: 200000, cx: 6000000 },
    ]) {
      const doc = await parseDocx(await buildDocx({ bodyXml: fits(at) }))
      const [box] = doc.blocks[0].textboxes!
      expect(box).toMatchObject({ fitsText: true, wrapSide: 'left' })
      expect(box.wrapEdgePx).toBeCloseTo(at.x / 9525, 1)
      expect(box.floating).toBeUndefined()
      // placed down the page it is one too: wide or clear of the text, by its saved width only
      for (const x of [at.x, -at.cx]) {
        const xml = fits({ ...at, x }).replace(
          'V relativeFrom="paragraph"><wp:posOffset>-',
          'V relativeFrom="margin"><wp:posOffset>',
        )
        const down = await parseDocx(await buildDocx({ bodyXml: xml }))
        expect(down.blocks[0].textboxes![0].floating).toBeUndefined()
      }
    }
  })
})

describe('anchor line of an empty paragraph holding side-wrapped boxes', () => {
  const drawingRun = (o: { x: number; cx: number }): string =>
    /<w:r><w:drawing>[\s\S]*?<\/w:drawing><\/w:r>/.exec(callout(o))![0]
  const emptyAnchor = (...boxes: { x: number; cx: number }[]): string =>
    `<w:p><w:pPr><w:spacing w:after="160"/></w:pPr>${boxes.map(drawingRun).join('')}</w:p>`

  it('carries the paragraph format when several boxes float over the line', async () => {
    const doc = await parseDocx(
      await buildDocx({
        bodyXml: emptyAnchor({ x: 0, cx: 1500000 }, { x: 3000000, cx: 1500000 }),
      }),
    )
    const block = doc.blocks[0]
    expect(block.textboxes).toHaveLength(2)
    expect(block.textboxes!.every((b) => b.floating)).toBe(true)
    expect(block.imageWrap).toMatch(/-(?:left|right)$/)
    expect(block.anchorLine?.format?.spaceAfter).toBe(160)
  })

  it('carries it for a single CSS-floated box too: a move can put the box over the line', async () => {
    const doc = await parseDocx(await buildDocx({ bodyXml: emptyAnchor({ x: 0, cx: 2000000 }) }))
    expect(doc.blocks[0].textboxes![0].wrapSide).toBe('left')
    expect(doc.blocks[0].anchorLine?.format?.spaceAfter).toBe(160)
  })
})
