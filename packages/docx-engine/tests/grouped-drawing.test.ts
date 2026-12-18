import { describe, expect, it } from 'vitest'
import { parseDocx } from '../src/parse'
import { saveDocx } from '../src/patch'
import { buildDocx } from './helpers/build-docx'
import { GROUPED_DRAWING, GROUPED_DRAWING_WITH_PICTURE } from './helpers/grouped-drawing'
import { patchDrawingGroups, patchDrawingShapes } from '../src/drawing-edit'

describe('grouped DrawingML child coordinates', () => {
  it('maps small child extents before converting to pixels and keeps every line', async () => {
    const doc = await parseDocx(await buildDocx({ bodyXml: GROUPED_DRAWING }))
    const boxes = doc.blocks[0].textboxes!
    expect(boxes).toHaveLength(5)
    expect(boxes[0]).toMatchObject({
      widthPx: 200,
      heightPx: 40,
      offsetXEmu: 190500,
      offsetYEmu: 190500,
    })
    expect(boxes[1]).toMatchObject({ widthPx: 200, heightPx: 40, offsetXEmu: 3048000 })
    expect(boxes[2]).toMatchObject({ shapeId: '12', widthPx: 100, heightPx: 0, prst: 'lineArrow' })
    expect(boxes[3]).toMatchObject({ shapeId: '13', widthPx: 0, heightPx: 100 })
    expect(boxes[4]).toMatchObject({ shapeId: '14', widthPx: 100, heightPx: 60 })
    expect(boxes[2].lineStyle?.tailEnd).toEqual({ type: 'triangle', width: 'med', length: 'med' })
    expect(boxes[3].lineStyle?.dash).toBe('dash')
    expect(boxes[4].lineStyle?.compound).toBe('thickThin')
  })

  it('does not change authored bytes when the group is untouched', async () => {
    const bytes = await buildDocx({ bodyXml: GROUPED_DRAWING })
    const doc = await parseDocx(bytes)
    const saved = await saveDocx(
      doc,
      doc.blocks
        .filter((b) => !b.hidden)
        .map((b) => ({ kind: 'original' as const, docxIndex: b.docxIndex! })),
    )
    expect(saved).toEqual(bytes)
  })

  it('uses outer shape ordinals when a preceding textbox contains a nested drawing', async () => {
    const nested =
      '<w:r><w:drawing><wp:inline><wp:extent cx="9525" cy="9525"/><a:graphic><a:graphicData><wps:wsp><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9525" cy="9525"/></a:xfrm><a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="000000"/></a:solidFill></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
    const xml = GROUPED_DRAWING.replace(
      '<w:t>Source</w:t></w:r>',
      `<w:t>Source</w:t></w:r>${nested}`,
    ).replace('<wps:cNvPr id="11" name="Box 11"/>', '')
    const doc = await parseDocx(await buildDocx({ bodyXml: xml }))
    const before = doc.blocks[0].textboxes!
    const index = before.findIndex((b) =>
      b.paras.some((p) => p.runs.some((r) => r.text === 'Destination')),
    )
    const after = before.map((b, i) => (i === index ? { ...b, widthPx: 240 } : b))
    const changed = patchDrawingShapes(xml, before, after)
    const reparsed = await parseDocx(await buildDocx({ bodyXml: changed }))
    expect(
      reparsed.blocks[0].textboxes!.find((b) =>
        b.paras.some((p) => p.runs.some((r) => r.text === 'Destination')),
      )?.widthPx,
    ).toBe(240)
  })

  it('round-trips geometry written with paired offset and extent tags', async () => {
    const xml = GROUPED_DRAWING.replace(/<a:(off|ext)\b([^>]*)\/>/g, '<a:$1$2></a:$1>')
    const doc = await parseDocx(await buildDocx({ bodyXml: xml }))
    const before = doc.blocks[0].textboxes!
    const after = before.map((b, i) =>
      i === 1 ? { ...b, widthPx: 240, offsetXEmu: b.offsetXEmu! + 95250 } : b,
    )
    const changed = patchDrawingShapes(xml, before, after)
    const saved = await parseDocx(await buildDocx({ bodyXml: changed }))
    expect(saved.blocks[0].textboxes![1]).toMatchObject({ widthPx: 240, offsetXEmu: 3143250 })
  })

  it('excludes fallback drawings from source drawing ordinals', async () => {
    const run = GROUPED_DRAWING.slice('<w:p><w:r>'.length, -'</w:r></w:p>'.length)
    const alt = `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"><mc:Choice Requires="wpg">${run}</mc:Choice><mc:Fallback>${run}</mc:Fallback></mc:AlternateContent>`
    const second = run.replaceAll('id="10"', 'id="20"').replaceAll('id="11"', 'id="21"')
    const xml = `<w:p><w:r>${alt}${second}</w:r></w:p>`
    const doc = await parseDocx(await buildDocx({ bodyXml: xml }))
    const before = doc.blocks[0].textboxes!
    const after = before.map((b) => (b.shapeId === '21' ? { ...b, widthPx: 240 } : b))
    const changed = patchDrawingShapes(xml, before, after)
    const saved = await parseDocx(await buildDocx({ bodyXml: changed }))
    expect(saved.blocks[0].textboxes!.find((b) => b.shapeId === '21')?.widthPx).toBe(240)
    expect(saved.blocks[0].textboxes!.find((b) => b.shapeId === '11')?.widthPx).toBe(200)
  })

  it('moves the outer group and resizes its picture without writing over its siblings', async () => {
    const input = GROUPED_DRAWING_WITH_PICTURE
    const doc = await parseDocx(await buildDocx({ bodyXml: input, withImage: true }))
    const boxes = doc.blocks[0].textboxes!
    const photo = boxes.at(-1)!
    expect(photo.drawingSource).toMatchObject({
      drawingIndex: 0,
      grouped: true,
      name: 'Weather tile',
    })
    const edited = patchDrawingShapes(input, boxes, [
      ...boxes.slice(0, -1),
      { ...photo, offsetXEmu: photo.offsetXEmu! + 95250, widthPx: 180, heightPx: 135 },
    ])
    const dxEmu = 285750
    const dyEmu = 190500
    const moved = patchDrawingGroups(edited, boxes, { 0: { dxEmu, dyEmu } })
    const parsed = await parseDocx(await buildDocx({ bodyXml: moved, withImage: true }))
    const saved = parsed.blocks[0].textboxes!
    expect(saved).toHaveLength(boxes.length)
    for (const [i, before] of boxes.slice(0, -1).entries()) {
      expect(saved[i]).toMatchObject({
        widthPx: before.widthPx,
        heightPx: before.heightPx,
        offsetXEmu: before.offsetXEmu! + dxEmu,
        offsetYEmu: before.offsetYEmu! + dyEmu,
      })
    }
    expect(saved.at(-1)).toMatchObject({
      picture: true,
      fillImageDataUrl: photo.fillImageDataUrl,
      widthPx: 180,
      heightPx: 135,
      offsetXEmu: photo.offsetXEmu! + dxEmu + 95250,
      offsetYEmu: photo.offsetYEmu! + dyEmu,
    })
    expect(moved).toContain('<wp:wrapTopAndBottom/>')
    expect(moved).toContain('<a:chOff x="1000" y="2000"/>')
    expect(moved).toContain('margin-left:22.5pt;margin-top:15pt;position:absolute')
    expect(moved).toContain('left:7500;top:2400;width:1800;height:1350')
  })

  it('keeps multiple pictures in the same drawing group', async () => {
    const picture = /<pic:pic>[\s\S]*?<\/pic:pic>/.exec(GROUPED_DRAWING_WITH_PICTURE)![0]
    const xml = GROUPED_DRAWING_WITH_PICTURE.replace(
      '</wpg:wgp>',
      picture.replace('id="15"', 'id="16"').replace('name="Weather tile"', 'name="Cloud tile"') +
        '</wpg:wgp>',
    )
    const parsed = await parseDocx(await buildDocx({ bodyXml: xml, withImage: true }))
    const pictures = parsed.blocks[0].textboxes!.filter((box) => box.picture)
    expect(pictures.map((box) => box.shapeId)).toEqual(['15', '16'])
    expect(pictures.map((box) => box.drawingSource?.drawingIndex)).toEqual([0, 0])
  })

  it('retains the anchor basis and wrap when moving an existing group again', async () => {
    const doc = await parseDocx(await buildDocx({ bodyXml: GROUPED_DRAWING }))
    const xml = patchDrawingGroups(GROUPED_DRAWING, doc.blocks[0].textboxes!, {
      0: { dxEmu: 10000, dyEmu: 5000 },
    }).replace('relativeFrom="column"', 'relativeFrom="margin"')
    const anchored = await parseDocx(await buildDocx({ bodyXml: xml }))
    const moved = patchDrawingGroups(xml, anchored.blocks[0].textboxes!, {
      0: { dxEmu: -5000, dyEmu: 15000 },
    })
    expect(moved).toContain('<wp:positionH relativeFrom="margin"><wp:posOffset>5000')
    expect(moved).toContain('<wp:positionV relativeFrom="paragraph"><wp:posOffset>20000')
    expect(moved).toContain('<wp:wrapTopAndBottom/>')
  })

  it('does not paint a grouped line whose stroke is explicitly disabled', async () => {
    const xml = GROUPED_DRAWING.replace(
      /(<wps:cNvPr id="13"[\s\S]*?<a:ln[^>]*>)<a:solidFill>[\s\S]*?<\/a:solidFill>/,
      '$1<a:noFill/>',
    )
    const doc = await parseDocx(await buildDocx({ bodyXml: xml }))
    expect(doc.blocks[0].textboxes!.some((b) => b.shapeId === '13')).toBe(false)
    expect(doc.blocks[0].textboxes!.find((b) => b.shapeId === '14')?.widthPx).toBe(100)
  })
})
