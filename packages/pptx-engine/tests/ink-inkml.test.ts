/**
 * Ink as PowerPoint stores it: an InkML content part in an mc:Choice with a picture as the
 * Fallback. New ink is written in that form, and such ink is read as strokes.
 */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import {
  addInk,
  createBlankPptx,
  decodeInkTrace,
  deleteElement,
  inkGeometry,
  openPptx,
  parseInkml,
  savePptx,
  solidPng,
  type OpenedPptx,
  type PictureElement,
} from '../src/index'

const PNG = new Uint8Array(solidPng(2, 2, [255, 0, 0]))
const lastPicture = (opened: OpenedPptx) => opened.deck.slides[0]!.elements.at(-1) as PictureElement
const part = async (bytes: Uint8Array, path: string) =>
  (await JSZip.loadAsync(bytes)).file(path)?.async('string')

const INKML_HEAD =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  '<inkml:ink xmlns:inkml="http://www.w3.org/2003/InkML"><inkml:definitions>' +
  '<inkml:context xml:id="ctx0"><inkml:inkSource xml:id="inkSrc0"><inkml:traceFormat>' +
  '<inkml:channel name="X" type="integer" min="-2.14748E9" max="2.14748E9" units="cm"/>' +
  '<inkml:channel name="Y" type="integer" min="-2.14748E9" max="2.14748E9" units="cm"/>' +
  '<inkml:channel name="F" type="integer" max="32767" units="dev"/></inkml:traceFormat>' +
  '<inkml:channelProperties>' +
  '<inkml:channelProperty channel="X" name="resolution" value="1000" units="1/cm"/>' +
  '<inkml:channelProperty channel="Y" name="resolution" value="1000" units="1/cm"/>' +
  '<inkml:channelProperty channel="F" name="resolution" value="0" units="1/dev"/>' +
  '</inkml:channelProperties></inkml:inkSource>'

describe('InkML traces', () => {
  it('reads explicit values, then first and second differences, each holding until the next prefix', () => {
    // the opening of a stroke PowerPoint's show pen wrote
    expect(decodeInkTrace(`6159 7581 24575,'58'17'0,"1"1"0,-1-1 0,0 1 0`)).toEqual([
      6159, 7581, 6217, 7598, 6276, 7616, 6334, 7633, 6392, 7651,
    ])
    expect(decodeInkTrace("10 20,'5'-5,!100 200,7 1")).toEqual([10, 20, 15, 15, 100, 215, 7, 216])
    expect(decodeInkTrace('3 4 9,* ? 9')).toEqual([3, 4, 3, 4])
  })

  it('never throws on what it cannot read', () => {
    expect(decodeInkTrace('')).toEqual([])
    expect(decodeInkTrace("nonsense,'',,")).toEqual([])
    const frame = { x: 0, y: 0, cx: 360, cy: 360 }
    expect(parseInkml('<not-ink/>', frame)).toBeNull()
    expect(
      parseInkml(INKML_HEAD + '</inkml:context></inkml:definitions></inkml:ink>', frame),
    ).toBeNull()
  })

  it('reads a part full of tags that never close in one pass, and stops at its trace limit', () => {
    const frame = { x: 0, y: 0, cx: 360, cy: 360 }
    const tail = '</inkml:definitions></inkml:ink>'
    const open = INKML_HEAD + '</inkml:context>' + '<inkml:trace>1 1,2 2'.repeat(150_000)
    expect(parseInkml(open + tail, frame)).toBeNull()
    const one = '<inkml:trace>1 1,2 2</inkml:trace>'
    const head = INKML_HEAD + '</inkml:context>'
    expect(parseInkml(head + one + tail, frame)?.traces).toHaveLength(1)
    expect(parseInkml(head + '<inkml:trace/>'.repeat(5000) + one + tail, frame)).toBeNull()
  })

  it('places the points by the content part frame, and follows it when the ink was moved or resized', () => {
    const xml =
      INKML_HEAD +
      '</inkml:context><inkml:brush xml:id="br0">' +
      '<inkml:brushProperty name="width" value="0.05292" units="cm"/>' +
      '<inkml:brushProperty name="height" value="0.05292" units="cm"/>' +
      '<inkml:brushProperty name="color" value="#FF0000"/></inkml:brush>' +
      '<inkml:brush xml:id="br1">' +
      '<inkml:brushProperty name="width" value="0.08819" units="cm"/>' +
      '<inkml:brushProperty name="height" value="0.35278" units="cm"/>' +
      '<inkml:brushProperty name="color" value="#FFFF00"/>' +
      '<inkml:brushProperty name="tip" value="rectangle"/>' +
      '<inkml:brushProperty name="rasterOp" value="maskPen"/></inkml:brush></inkml:definitions>' +
      `<inkml:trace contextRef="#ctx0" brushRef="#br0">1000 2000 24575,'100'0'0</inkml:trace>` +
      `<inkml:trace contextRef="#ctx0" brushRef="#br1">1000 2000 0,'0'50'0</inkml:trace></inkml:ink>`
    const own = { x: 360000, y: 720000, cx: 101 * 360, cy: 51 * 360 }
    const ink = parseInkml(xml, own)!
    expect(ink.traces.map((t) => [t.color, t.highlighter ?? false])).toEqual([
      ['FF0000', false],
      ['FFFF00', true],
    ])
    expect(ink.traces[0]!.points).toEqual([360000, 720000, 396000, 720000])
    expect(ink.traces[1]!.points).toEqual([360000, 720000, 360000, 738000])
    expect(ink.traces[0]!.width).toBeCloseTo(19051.2, 1)
    // half the highlighter's brush, in whole trace units, as PowerPoint pads its picture
    expect(ink.pad).toEqual({ x: 44 * 360, y: 176 * 360 })

    const moved = parseInkml(xml, { x: 0, y: 0, cx: 201 * 360, cy: 51 * 360 })!
    expect(moved.traces[0]!.points).toEqual([0, 0, 72000, 0])
    // an empty tag written with a space before its slash reads the same
    expect(parseInkml(xml.replaceAll('/>', ' />'), own)).toEqual(ink)
  })
})

describe('addInk', () => {
  const pen = { tool: 'pen' as const, color: 'ff0000', picture: PNG }

  it("writes a stroke the way PowerPoint's show keeps one", async () => {
    const opened = await openPptx(await createBlankPptx())
    const points = [2217240, 2729160, 2238120, 2735280, 2217600, 2729000]
    expect(addInk(opened, 0, { ...pen, points })).not.toBeNull()
    const saved = await savePptx(opened)
    const xml = (await part(saved, 'ppt/slides/slide1.xml'))!

    const inkRId = /<p:contentPart p14:bwMode="auto" r:id="([^"]+)">/.exec(xml)![1]
    const imageRId = /<mc:Fallback><p:pic>[\s\S]*<a:blip r:embed="([^"]+)"\/>/.exec(xml)![1]
    const id = /<p14:cNvPr id="(\d+)" name="Ink (\d+)">/.exec(xml)!
    expect(Number(id[2])).toBe(Number(id[1]) - 1)
    expect(xml).toContain(`<p:cNvPr id="${id[1]}" name="Ink ${id[2]}">`)
    expect(xml).toContain(
      '<mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14">',
    )
    expect(xml).toContain('</p14:cNvPr><p14:cNvContentPartPr/><p14:nvPr/></p14:nvContentPartPr>')
    // the frame is the points' box plus one unit; the picture is half the 1.5 pt pen larger each way
    expect(xml).toContain(
      '<p14:xfrm><a:off x="2217240" y="2729160"/><a:ext cx="21240" cy="6480"/></p14:xfrm>',
    )
    expect(xml).toContain(
      '<p:spPr><a:xfrm><a:off x="2207880" y="2719800"/><a:ext cx="39960" cy="25200"/></a:xfrm>',
    )
    const rels = (await part(saved, 'ppt/slides/_rels/slide1.xml.rels'))!
    expect(rels).toContain(
      `<Relationship Id="${inkRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../ink/ink1.xml"/>`,
    )
    expect(rels).toMatch(new RegExp(`Id="${imageRId}" Type="[^"]+/image" Target="../media/`))
    expect(await part(saved, '[Content_Types].xml')).toContain(
      '<Override PartName="/ppt/ink/ink1.xml" ContentType="application/inkml+xml"/>',
    )
    const inkml = (await part(saved, 'ppt/ink/ink1.xml'))!
    expect(inkml.startsWith(INKML_HEAD + '<inkml:timestamp xml:id="ts0" timeString="')).toBe(true)
    expect(inkml).toContain(
      '</inkml:context><inkml:brush xml:id="br0">' +
        '<inkml:brushProperty name="width" value="0.05292" units="cm"/>' +
        '<inkml:brushProperty name="height" value="0.05292" units="cm"/>' +
        '<inkml:brushProperty name="color" value="#FF0000"/></inkml:brush></inkml:definitions>' +
        `<inkml:trace contextRef="#ctx0" brushRef="#br0">6159 7581 24575,'58'17'0,'-57'-17'0</inkml:trace>`,
    )
  })

  it('writes the highlighter with its rectangular tip and no pressure channel, a tap as one spot', async () => {
    const opened = await openPptx(await createBlankPptx())
    addInk(opened, 0, {
      tool: 'highlighter',
      color: 'ffff00',
      picture: PNG,
      points: [2217240, 4695120, 2239200, 4695120],
    })
    addInk(opened, 0, { ...pen, points: [3513600, 2448360] })
    const saved = await savePptx(opened)
    const hl = (await part(saved, 'ppt/ink/ink1.xml'))!
    expect(hl).not.toContain('name="F"')
    expect(hl).toContain(
      '<inkml:brushProperty name="width" value="0.08819" units="cm"/>' +
        '<inkml:brushProperty name="height" value="0.35278" units="cm"/>' +
        '<inkml:brushProperty name="color" value="#FFFF00"/>' +
        '<inkml:brushProperty name="tip" value="rectangle"/>' +
        '<inkml:brushProperty name="rasterOp" value="maskPen"/>',
    )
    expect(hl).toContain(`brushRef="#br0">6159 13042,'61'0</inkml:trace>`)
    expect(await part(saved, 'ppt/ink/ink2.xml')).toContain(`>9760 6801 24575,'0'0'0</inkml:trace>`)
    const xml = (await part(saved, 'ppt/slides/slide1.xml'))!
    expect(xml).toContain('<a:off x="2201400" y="4631760"/><a:ext cx="54000" cy="127080"/>')
    expect(xml).toContain(
      '<p14:xfrm><a:off x="3513600" y="2448360"/><a:ext cx="360" cy="360"/></p14:xfrm>',
    )
    expect(xml).toContain('<a:off x="3504240" y="2439000"/><a:ext cx="19080" cy="19080"/>')
  })

  it('reads its own ink back as ink, and leaves an unedited file as it is', async () => {
    const opened = await openPptx(await createBlankPptx())
    const points = [360000, 720000, 720000, 1080000]
    addInk(opened, 0, { ...pen, points })
    expect(lastPicture(opened).ink?.traces[0]!.points).toEqual(points)
    const saved = await savePptx(opened)

    const back = await openPptx(saved)
    const el = lastPicture(back)
    expect(el.ink).toMatchObject({
      frame: inkGeometry({ ...pen, points }).frame,
      pad: { x: 9360, y: 9360 },
      traces: [{ color: 'FF0000', points }],
    })
    expect(el.transform.offset).toEqual(inkGeometry({ ...pen, points }).fallback)

    const again = await savePptx(back)
    for (const path of ['ppt/slides/slide1.xml', 'ppt/ink/ink1.xml', '[Content_Types].xml']) {
      expect(await part(again, path)).toBe(await part(saved, path))
    }
  })

  it('moving the picture moves the content part PowerPoint shows, and the strokes with it', async () => {
    const opened = await openPptx(await createBlankPptx())
    addInk(opened, 0, { ...pen, points: [360000, 720000, 720000, 1080000] })
    const back = await openPptx(await savePptx(opened))
    const el = lastPicture(back)
    const { offset } = el.transform
    el.transform = { ...el.transform, offset: { ...offset, x: offset.x + 36000, y: 0 } }
    el.dirtyTransform = true
    const saved = await savePptx(back)
    const xml = (await part(saved, 'ppt/slides/slide1.xml'))!
    expect(xml).toContain(
      '<p14:xfrm><a:off x="396000" y="9360"/><a:ext cx="360360" cy="360360"/></p14:xfrm>',
    )
    expect(xml).toContain(`<a:xfrm><a:off x="${offset.x + 36000}" y="0"/>`)
    expect(lastPicture(await openPptx(saved)).ink!.traces[0]!.points).toEqual([
      396000, 9360, 756000, 369360,
    ])
  })

  it('a second stroke gets the next free part, and deleting ink drops its part', async () => {
    const opened = await openPptx(await createBlankPptx())
    addInk(opened, 0, { ...pen, points: [0, 0, 3600, 3600] })
    const second = addInk(opened, 0, { ...pen, points: [7200, 7200, 9000, 9000] })!
    const two = await JSZip.loadAsync(await savePptx(opened))
    expect(two.file('ppt/ink/ink1.xml')).not.toBeNull()
    expect(two.file('ppt/ink/ink2.xml')).not.toBeNull()

    expect(deleteElement(opened, opened.deck.slides[0]!, second.elementId)).toBe(true)
    const saved = await savePptx(opened)
    const one = await JSZip.loadAsync(saved)
    expect(one.file('ppt/ink/ink2.xml')).toBeNull()
    expect(await part(saved, '[Content_Types].xml')).not.toContain('/ppt/ink/ink2.xml')
    expect(lastPicture(await openPptx(saved)).ink).toBeDefined()
  })

  it("writes the strokes of one show as one part and one object, as PowerPoint's Keep does", async () => {
    const opened = await openPptx(await createBlankPptx())
    const strokes = [
      { tool: 'pen' as const, color: 'ff0000', points: [360000, 360000, 720000, 396000] },
      {
        tool: 'pen' as const,
        color: 'ff0000',
        points: [1080000, 720000, 1116000, 684000],
        timeOffset: 1746,
      },
      {
        tool: 'highlighter' as const,
        color: 'ffff00',
        points: [360000, 1080000],
        timeOffset: 4000,
      },
    ]
    expect(addInk(opened, 0, { ...strokes[0]!, strokes, picture: PNG })).not.toBeNull()
    const saved = await savePptx(opened)
    const zip = await JSZip.loadAsync(saved)
    expect(zip.file('ppt/ink/ink2.xml')).toBeNull()
    const xml = (await part(saved, 'ppt/slides/slide1.xml'))!
    expect(xml.match(/<p:contentPart\b/g)).toHaveLength(1)
    // the frame is the box of every trace; the picture is larger by half the widest brush each way
    expect(xml).toContain(
      '<p14:xfrm><a:off x="360000" y="360000"/><a:ext cx="756360" cy="720360"/></p14:xfrm>',
    )
    const inkml = (await part(saved, 'ppt/ink/ink1.xml'))!
    expect(inkml.match(/<inkml:context\b/g)).toHaveLength(2)
    expect(inkml.match(/<inkml:brush\b/g)).toHaveLength(2)
    expect(inkml.match(/<inkml:trace\b[^>]*>/g)).toEqual([
      '<inkml:trace contextRef="#ctx0" brushRef="#br0">',
      '<inkml:trace contextRef="#ctx0" brushRef="#br0" timeOffset="1746">',
      '<inkml:trace contextRef="#ctx1" brushRef="#br1" timeOffset="4000">',
    ])
    expect(inkml).toContain(">3000 2000 24575,'100'-100'0</inkml:trace>")

    const ink = lastPicture(await openPptx(saved)).ink!
    expect(ink.traces.map((t) => t.points)).toEqual(
      strokes.map((s) => (s.points.length === 2 ? [...s.points, ...s.points] : s.points)),
    )
    expect(ink.traces.map((t) => !!t.highlighter)).toEqual([false, false, true])
  })

  it('refuses a stroke with no point', async () => {
    const opened = await openPptx(await createBlankPptx())
    expect(addInk(opened, 0, { ...pen, points: [] })).toBeNull()
    expect(addInk(opened, 0, { ...pen, points: [1, Number.NaN] })).toBeNull()
  })
})
