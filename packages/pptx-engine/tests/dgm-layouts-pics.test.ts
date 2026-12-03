import { deflateSync } from 'node:zlib'
import { describe, expect, it } from 'vitest'
import { validatePptx as validatePptxParts } from '../../../tools/ooxml-validate/validate-pptx.mjs'
import {
  addDiagram,
  buildDgmDataXml,
  buildDgmDrawingXml,
  buildDgmLayoutXml,
  convertDiagramToShapes,
  createBlankPptx,
  diagramPictureAt,
  duplicateSlide,
  editDiagramNode,
  openPptx,
  ownDgmLayout,
  readDgmPictures,
  resetDiagram,
  savePptx,
  setDiagramFormat,
  setDiagramLayout,
  setDiagramPicture,
  type DgmLayoutKey,
  type OpenedPptx,
  type PassthroughElement,
  type SmartArtItem,
} from '../src/index'
import { DATA, foreignDiagramDeck, OFFICE_LAYOUT } from './dgm-foreign-fixture'

const STD = { x: 2032000, y: 719666, cx: 8128000, cy: 5418667 }
const THREE = ['One', 'Two', 'Three']
const NESTED: SmartArtItem[] = [
  { text: 'Plan', children: [{ text: 'Scope' }, { text: 'Budget' }] },
  'Build',
  'Ship',
]
const PICTURES: DgmLayoutKey[] = [
  'radialList',
  'verticalPictureAccentList',
  'continuousPictureList',
  'bendingPictureAccentList',
]

function png(seed = 0): Uint8Array {
  const w = 8
  const raw = Buffer.alloc((w * 3 + 1) * w, seed * 40 + 20)
  for (let y = 0; y < w; y++) raw[y * (w * 3 + 1)] = 0
  const table = Array.from({ length: 256 }, (_v, n) => {
    let c = n
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
    return c >>> 0
  })
  const crc = (b: Buffer) => {
    let c = 0xffffffff
    for (const v of b) c = table[(c ^ v) & 0xff]! ^ (c >>> 8)
    return (c ^ 0xffffffff) >>> 0
  }
  const chunk = (type: string, data: Buffer) => {
    const head = Buffer.alloc(8)
    head.writeUInt32BE(data.length, 0)
    head.write(type, 4, 'ascii')
    const tail = Buffer.alloc(4)
    tail.writeUInt32BE(crc(Buffer.concat([head.subarray(4), data])), 0)
    return Buffer.concat([head, data, tail])
  }
  const ihdr = Buffer.alloc(13)
  ihdr.writeUInt32BE(w, 0)
  ihdr.writeUInt32BE(w, 4)
  ihdr[8] = 8
  ihdr[9] = 2
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', ihdr),
    chunk('IDAT', deflateSync(raw)),
    chunk('IEND', Buffer.alloc(0)),
  ])
}

interface Drawn {
  prst: string
  box: number[]
  size?: number
  words: string[]
  xml: string
}

const shapesOf = (xml: string): Drawn[] =>
  [...xml.matchAll(/<dsp:sp modelId="[^"]*">[\s\S]*?<\/dsp:sp>/g)].map(([sp]) => {
    const at = /<a:xfrm[^>]*><a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"/.exec(
      sp,
    )!
    const sz = / sz="(\d+)"/.exec(sp)
    return {
      prst: /prst="(\w+)"/.exec(sp)![1]!,
      box: [+at[1]!, +at[2]!, +at[3]!, +at[4]!],
      ...(sz ? { size: +sz[1]! / 100 } : {}),
      words: [...sp.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1]!),
      xml: sp,
    }
  })

const draw = (layout: DgmLayoutKey, items: SmartArtItem[], cx = STD.cx, cy = STD.cy): Drawn[] =>
  shapesOf(buildDgmDrawingXml(layout, buildDgmDataXml(items, { layout }), cx, cy))

function near(got: number[], measured: number[], within: number): void {
  got.forEach((v, i) =>
    expect(Math.abs(v - measured[i]!), `${got} vs ${measured}`).toBeLessThanOrEqual(within),
  )
}

const frame = (opened: OpenedPptx): PassthroughElement =>
  opened.deck.slides[0]!.elements.at(-1) as PassthroughElement
const part = (opened: OpenedPptx, kind: string, n = 1): string =>
  opened.archive.readText(`ppt/diagrams/${kind}${n}.xml`) ?? ''
const blips = (xml: string): number => xml.split('<a:blip ').length - 1
const names = (opened: OpenedPptx, re: RegExp): string[] =>
  [...opened.archive.entries.keys()].filter((p) => re.test(p)).sort()

async function diagram(layout: DgmLayoutKey, items: SmartArtItem[] = THREE) {
  const opened = await openPptx(await createBlankPptx())
  expect(addDiagram(opened, 0, { layout, items, offset: STD })).not.toBeNull()
  return opened
}

describe('the picture layouts', () => {
  it.each(PICTURES)('%s is written under our own id, edited and stays valid', async (layout) => {
    const opened = await diagram(layout, NESTED)
    const xml = part(opened, 'layout')
    expect(ownDgmLayout(xml)).toBe(layout)
    expect(xml).toContain(`uniqueId="urn:genoffice/officeart/layout/${layout}"`)
    expect(xml).toContain('blipPhldr="1"')
    expect(xml).not.toContain('microsoft')
    expect(
      editDiagramNode(opened, 0, frame(opened).id, 'addAfter', [0], { text: 'New' }),
    ).not.toBeNull()
    expect(frame(opened).diagram?.items.map((i) => i.text)).toEqual([
      'Plan',
      'New',
      'Build',
      'Ship',
    ])
    // without a picture the data part holds no presentation, as for every other layout
    expect(part(opened, 'data')).not.toContain('type="pres"')
    expect(await validatePptxParts(Buffer.from(await savePptx(opened)))).toEqual([])
  })

  it.each(PICTURES)("%s gives a point's id only to a shape that holds its text", (layout) => {
    // PowerPoint asks to repair a file whose drawing has a point's id on a shape without text
    const data = buildDgmDataXml(NESTED, { layout })
    const points = new Set([...data.matchAll(/<dgm:pt modelId="([^"]+)"/g)].map((m) => m[1]))
    const shapes = [
      ...buildDgmDrawingXml(layout, data, STD.cx, STD.cy).matchAll(
        /<dsp:sp modelId="([^"]*)">([\s\S]*?)<\/dsp:sp>/g,
      ),
    ]
    const named = shapes.filter((m) => points.has(m[1]!))
    expect(named.length).toBeGreaterThanOrEqual(3)
    expect(named.every((m) => m[2]!.includes('<dsp:txBody>'))).toBe(true)
  })

  it('Vertical Picture Accent List is what PowerPoint lays its definition out as', () => {
    // a margin by a length is read as points for millimetres: 0.44 of the height is stated 2.835 times over
    expect(buildDgmLayoutXml('verticalPictureAccentList')).toContain(
      '<dgm:constr type="lMarg" refType="h" fact="1.24724"/>',
    )
    const d = draw('verticalPictureAccentList', THREE)
    expect(d.map((s) => s.prst)).toEqual(Array(3).fill(['homePlate', 'ellipse']).flat())
    near(d[0]!.box, [1737697, 2526, 5405120, 1505029], 2600)
    near(d[1]!.box, [985182, 2526, 1505029, 1505029], 2600)
    near(d[5]!.box, [985182, 3911110, 1505029, 1505029], 2600)
    expect(d[0]!.size).toBe(65)
    near([+/lIns="(\d+)"/.exec(d[0]!.xml)![1]!], [662211], 700)
    // rows taller than the frame share its height
    const tall = draw('verticalPictureAccentList', THREE, 3657600, 5943600)
    near(tall[0]!.box, [918971, 768095, 2432304, 1225296], 2)
    near(tall[1]!.box, [306323, 768095, 1225296, 1225296], 2)
  })

  it('Continuous Picture List, Bending Picture Accent List and Radial List are as PowerPoint draws them', () => {
    const strip = draw('continuousPictureList', THREE)
    expect(strip.map((s) => s.prst)).toEqual([
      ...Array(3).fill(['roundRect', 'ellipse']).flat(),
      'leftRightArrow',
    ])
    near(strip[0]!.box, [1706, 0, 2655093, 5418667], 1800)
    near(strip[1]!.box, [81359, 325120, 2495788, 1804416], 1800)
    near(strip[6]!.box, [325120, 4334933, 7477760, 812800], 2)
    expect(strip[0]!.size).toBe(60)

    const tiles = draw('bendingPictureAccentList', NESTED)
    expect(tiles.map((s) => s.prst)).toEqual(
      Array(3).fill(['round2SameRect', 'rect', 'ellipse']).flat(),
    )
    near(tiles[0]!.box, [634, 1346305, 2375705, 1773407], 700)
    near(tiles[1]!.box, [634, 3119713, 2375705, 762559], 700)
    near(tiles[2]!.box, [1740886, 3240859, 831498, 831501], 700)
    expect(tiles[0]!.words).toEqual(['Scope', 'Budget'])
    expect(tiles[0]!.size).toBe(43)
    expect(tiles[1]!.size).toBe(53)

    const radial = draw('radialList', THREE)
    expect(radial.map((s) => s.prst)).toEqual([
      'line',
      'line',
      'line',
      'ellipse',
      'ellipse',
      'ellipse',
      'ellipse',
    ])
    // the spoke that rises is this app's line turned over; PowerPoint writes lineInv
    expect(radial[0]!.xml).toContain('<a:xfrm flipV="1">')
    near(radial[0]!.box, [2425018, 891370, 1618971, 1219958], 40)
    near(radial[3]!.box, [637749, 1715658, 1987362, 1987404], 40)
    near(radial[4]!.box, [3931952, 0, 1112914, 1112940], 40)
    expect(radial[4]!.size).toBe(25)
    // five items are drawn, the rest are kept
    expect(draw('radialList', [...THREE, 'Four', 'Five', 'Six', 'Seven'])).toHaveLength(11)
  })
})

describe('a picture in a place of a diagram', () => {
  it.each(PICTURES)(
    '%s: on the presentation point and the shape, each part naming the image',
    async (layout) => {
      const opened = await diagram(layout)
      const id = frame(opened).id
      const path = layout === 'radialList' ? undefined : [1]
      expect(diagramPictureAt(opened, 0, id, path)).toEqual({ filled: false })
      expect(setDiagramPicture(opened, 0, id, path, { bytes: png(), ext: 'png' })).not.toBeNull()
      expect(diagramPictureAt(opened, 0, id, path)).toEqual({ filled: true })
      const data = part(opened, 'data')
      // the whole presentation is written: PowerPoint drops a picture on a lone point
      expect(data).toMatch(
        /<dgm:pt modelId="[^"]+" type="pres"><dgm:prSet presAssocID="[^"]+" presName="(plates|strip|tiles|radial)"/,
      )
      const filled =
        /<dgm:pt modelId="[^"]+" type="pres"><dgm:prSet presAssocID="([^"]+)" presName="(\w+)"[^>]*\/><dgm:spPr><a:blipFill>/.exec(
          data,
        )!
      expect(filled[2]).toBe(
        {
          radialList: 'hub',
          verticalPictureAccentList: 'photo',
          continuousPictureList: 'photo',
          bendingPictureAccentList: 'corner',
        }[layout as string],
      )
      expect([...readDgmPictures(data).keys()]).toEqual([filled[1]])
      expect(blips(data)).toBe(1)
      const drawing = part(opened, 'drawing')
      expect(blips(drawing)).toBe(1)
      const shape = shapesOf(drawing).find((s) => s.xml.includes('<a:blipFill>'))!
      expect(shape.prst).toBe('ellipse')
      expect(shape.xml).not.toContain('<dsp:txBody>')
      expect(names(opened, /diagrams\/_rels|media/)).toEqual([
        'ppt/diagrams/_rels/data1.xml.rels',
        'ppt/diagrams/_rels/drawing1.xml.rels',
        'ppt/media/image1.png',
      ])
      const rel =
        /<Relationship Id="([^"]+)" Type="[^"]+\/image" Target="\.\.\/media\/image1\.png"\/>/
      expect(rel.exec(opened.archive.readText('ppt/diagrams/_rels/data1.xml.rels')!)?.[1]).toBe(
        rel.exec(opened.archive.readText('ppt/diagrams/_rels/drawing1.xml.rels')!)?.[1],
      )
      // read back: the place is filled, and the shape drawn for it has the image
      const again = await openPptx(await savePptx(opened))
      expect(await validatePptxParts(Buffer.from(await savePptx(again)))).toEqual([])
      const el = frame(again)
      expect(el.diagram?.slots?.filter((s) => s.filled)).toHaveLength(1)
      expect(el.diagram?.slots).toHaveLength(layout === 'radialList' ? 1 : 3)
      expect(JSON.stringify(el.previewShapes)).toContain('ppt/media/image1.png')

      // taken out again: no presentation, no relationships of its own
      expect(setDiagramPicture(again, 0, el.id, path, null)).not.toBeNull()
      expect(setDiagramPicture(again, 0, frame(again).id, path, null)).toBeNull()
      expect(part(again, 'data')).not.toContain('type="pres"')
      expect(blips(part(again, 'drawing'))).toBe(0)
      expect(names(again, /diagrams\/_rels/)).toEqual([])
      // the image left with the last relationship that named it
      expect(names(again, /media/)).toEqual([])
    },
  )

  it('has no place in an item under another, in a layout without places, or for a kind not embedded', async () => {
    const opened = await diagram('verticalPictureAccentList', NESTED)
    const id = frame(opened).id
    expect(setDiagramPicture(opened, 0, id, [0, 0], { bytes: png(), ext: 'png' })).toBeNull()
    expect(setDiagramPicture(opened, 0, id, undefined, { bytes: png(), ext: 'png' })).toBeNull()
    expect(setDiagramPicture(opened, 0, id, [0], { bytes: png(), ext: 'exe' })).toBeNull()
    expect(names(opened, /media/)).toEqual([])
    const list = await diagram('verticalBulletList')
    expect(diagramPictureAt(list, 0, frame(list).id, [0])).toBeNull()
  })

  it('stays with its item through the edits of the SmartArt Design tab', async () => {
    const opened = await diagram('continuousPictureList')
    const id = () => frame(opened).id
    setDiagramPicture(opened, 0, id(), [0], { bytes: png(0), ext: 'png' })
    setDiagramPicture(opened, 0, id(), [2], { bytes: png(1), ext: 'png' })
    const filledItems = (): string[] => {
      const d = frame(opened).diagram!
      return d.slots!.filter((s) => s.filled).map((s) => d.items[s.path![0]!]!.text)
    }
    expect(filledItems()).toEqual(['One', 'Three'])
    expect(editDiagramNode(opened, 0, id(), 'addBefore', [0], { text: 'Zero' })).not.toBeNull()
    expect(filledItems()).toEqual(['One', 'Three'])
    expect(editDiagramNode(opened, 0, id(), 'moveAfter', [1])).not.toBeNull()
    expect(frame(opened).diagram?.items.map((i) => i.text)).toEqual(['Zero', 'Two', 'One', 'Three'])
    expect(filledItems()).toEqual(['One', 'Three'])
    expect(setDiagramFormat(opened, 0, id(), { fill: '#1F7A4D' })).toBe(true)
    expect(filledItems()).toEqual(['One', 'Three'])
    // an item under another has no place: demoted, its picture goes
    expect(editDiagramNode(opened, 0, id(), 'demote', [2])).not.toBeNull()
    expect(filledItems()).toEqual(['Three'])
    expect(editDiagramNode(opened, 0, id(), 'delete', [2])).not.toBeNull()
    expect(filledItems()).toEqual([])
    expect(part(opened, 'data')).not.toContain('type="pres"')
    expect(names(opened, /diagrams\/_rels/)).toEqual([])
  })

  it('goes to another picture layout, survives Reset Graphic, and is dropped by a layout without places', async () => {
    const opened = await diagram('continuousPictureList')
    const id = () => frame(opened).id
    setDiagramPicture(opened, 0, id(), [1], { bytes: png(), ext: 'png' })
    setDiagramFormat(opened, 0, id(), { fill: '#1F7A4D' })
    expect(resetDiagram(opened, 0, id())).not.toBeNull()
    expect(blips(part(opened, 'data'))).toBe(1)
    expect(setDiagramLayout(opened, 0, id(), 'bendingPictureAccentList')).not.toBeNull()
    const data = part(opened, 'data')
    expect(data).toContain('presName="tiles"')
    expect(data).not.toContain('presName="strip"')
    expect(data).toMatch(/presName="corner"[^>]*\/><dgm:spPr><a:blipFill>/)
    expect(frame(opened).diagram?.slots?.map((s) => s.filled)).toEqual([false, true, false])
    expect(await validatePptxParts(Buffer.from(await savePptx(opened)))).toEqual([])
    expect(setDiagramLayout(opened, 0, id(), 'verticalBulletList')).not.toBeNull()
    expect(part(opened, 'data')).not.toContain('type="pres"')
    expect(blips(part(opened, 'drawing'))).toBe(0)
    expect(names(opened, /diagrams\/_rels/)).toEqual([])
    expect(await validatePptxParts(Buffer.from(await savePptx(opened)))).toEqual([])
  })

  it('is named from the slide after Convert to Shapes, and a copied slide has relationships of its own', async () => {
    const opened = await diagram('verticalPictureAccentList')
    setDiagramPicture(opened, 0, frame(opened).id, [0], { bytes: png(), ext: 'png' })
    expect(duplicateSlide(opened, 0)).not.toBeNull()
    expect(names(opened, /diagrams\/_rels/)).toEqual([
      'ppt/diagrams/_rels/data1.xml.rels',
      'ppt/diagrams/_rels/data2.xml.rels',
      'ppt/diagrams/_rels/drawing1.xml.rels',
      'ppt/diagrams/_rels/drawing2.xml.rels',
    ])
    expect(convertDiagramToShapes(opened, 0, frame(opened).id)).not.toBeNull()
    const again = await openPptx(await savePptx(opened))
    const slide = again.archive.readText(again.deck.slides[0]!.path)!
    const rid = /<a:blip [^>]*r:embed="([^"]+)"/.exec(slide)?.[1]
    expect(again.archive.readRels(again.deck.slides[0]!.path).get(rid!)?.target).toBe(
      '../media/image1.png',
    )
    // the copy is still a diagram with its picture
    const copy = again.deck.slides[1]!.elements.at(-1) as PassthroughElement
    expect(copy.diagram?.slots?.map((s) => s.filled)).toEqual([true, false, false])
    expect(await validatePptxParts(Buffer.from(await savePptx(again)))).toEqual([])
  })
})

describe("another application's diagram in one of the picture layouts", () => {
  const OFFICE: Array<[DgmLayoutKey, string]> = [
    ['radialList', 'radial2'],
    ['verticalPictureAccentList', 'vList3'],
    ['continuousPictureList', 'hList7'],
    ['bendingPictureAccentList', 'bList2'],
  ]

  it.each(OFFICE)(
    '%s (%s) takes every edit, and has no place to fill here',
    async (layout, officeName) => {
      const opened = await openPptx(await foreignDiagramDeck(layout, THREE, { officeName }))
      const el = frame(opened)
      expect(el.diagram).toMatchObject({ layout, foreign: true })
      expect(el.diagram?.textOnly).toBeUndefined()
      expect(el.diagram?.slots).toBeUndefined()
      const added = editDiagramNode(opened, 0, el.id, 'addAfter', [0], { text: 'New' })
      expect(added).not.toBeNull()
      expect(frame(opened).diagram?.items.map((i) => i.text)).toEqual([
        'One',
        'New',
        'Two',
        'Three',
      ])
      // its definition stays the other application's, and so does its presentation: no place of ours
      expect(part(opened, 'layout')).toContain(`${OFFICE_LAYOUT}${officeName}`)
      expect(frame(opened).diagram?.slots).toBeUndefined()
      const path = layout === 'radialList' ? undefined : [0]
      expect(diagramPictureAt(opened, 0, frame(opened).id, path)).toBeNull()
      expect(
        setDiagramPicture(opened, 0, frame(opened).id, path, { bytes: png(), ext: 'png' }),
      ).toBeNull()
      expect(names(opened, /media/)).toEqual([])
      expect(await validatePptxParts(Buffer.from(await savePptx(opened)))).toEqual([])
    },
  )

  it('with a picture in a place it is kept to its text, and the picture stays where it is', async () => {
    const opened = await openPptx(
      await foreignDiagramDeck('continuousPictureList', THREE, { officeName: 'hList7' }),
    )
    // a picture on a presentation point, as PowerPoint writes one
    const picture = '<a:blipFill><a:blip/><a:stretch><a:fillRect/></a:stretch></a:blipFill>'
    opened.archive.entries.set(
      DATA,
      Buffer.from(
        opened.archive
          .readText(DATA)!
          .replace(
            /(type="pres"><dgm:prSet [^>]*\/>)<dgm:spPr\/>/,
            `$1<dgm:spPr>${picture}</dgm:spPr>`,
          ),
      ),
    )
    const again = await openPptx(Buffer.from(await savePptx(opened)))
    const id = frame(again).id
    expect(frame(again).diagram).toMatchObject({ layout: null, textOnly: true, cached: true })
    expect(editDiagramNode(again, 0, id, 'addAfter', [0], { text: 'New' })).toBeNull()
    expect(setDiagramPicture(again, 0, id, [0], { bytes: png(), ext: 'png' })).toBeNull()
    expect(editDiagramNode(again, 0, id, 'setText', [0], { text: 'First' })).not.toBeNull()
    expect(again.archive.readText(DATA)).toContain(picture)
  })
})
