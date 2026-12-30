import { deflateSync } from 'node:zlib'
import { describe, expect, it } from 'vitest'
import { boardToVisio } from '../src/main/board-to-visio'
import { applyOps, describeBoard } from '../src/ops'
import { xmindFile } from '../src/renderer/export/xmind'
import { mindMapFilePages } from '../src/renderer/import/mind-map-file'
import { zipEntries, zipped } from '../src/renderer/import/zip'
import { withFold, withParent, withPicture, withTopic } from '../src/renderer/mind-map'
import { PICTURE_GAP, layoutOf } from '../src/renderer/shape-layout'
import { boardSchema, type Shape } from '../src/shared/board'
import { onePage, pageWith } from './one-page'

const ids = (prefix = 'n') => {
  let next = 0
  return () => `${prefix}${++next}`
}
const text = (value: string) => new TextEncoder().encode(value)

function png(width: number, height: number): Uint8Array {
  const chunk = (type: string, data: Buffer) => {
    const head = Buffer.alloc(8)
    head.writeUInt32BE(data.length)
    head.write(type, 4, 'latin1')
    return Buffer.concat([head, data, Buffer.alloc(4)])
  }
  const ihdr = Buffer.alloc(13)
  ihdr.writeUInt32BE(width, 0)
  ihdr.writeUInt32BE(height, 4)
  ihdr.set([8, 2, 0, 0, 0], 8)
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', ihdr),
    chunk('IDAT', deflateSync(Buffer.alloc((width * 3 + 1) * height))),
    chunk('IEND', Buffer.alloc(0)),
  ])
}
const url = (bytes: Uint8Array) => `data:image/png;base64,${Buffer.from(bytes).toString('base64')}`

const sheet = {
  title: 'Plan',
  rootTopic: {
    id: 'r',
    title: 'Launch',
    children: {
      attached: [
        { id: 'a', title: 'Logo', image: { src: 'xap:resources/logo.png', width: 80 } },
        { id: 'b', title: 'Poster', image: { src: 'xap:resources/big.png' } },
        { id: 'c', title: 'Lost', image: { src: 'xap:resources/none.png' } },
        { id: 'd', title: 'Plain' },
      ],
    },
  },
}
const file = () =>
  zipped([
    ['content.json', text(JSON.stringify([sheet]))],
    ['resources/logo.png', png(160, 120)],
    ['resources/big.png', png(1280, 480)],
  ])
const named = (shapes: readonly Shape[], words: string) =>
  shapes.find((shape) => 'text' in shape && shape.text === words)!
const apart = (shapes: readonly Shape[]) => {
  const topics = shapes.filter((shape) => shape.type !== 'arrow' && shape.type !== 'frame')
  return topics.every((a, i) =>
    topics
      .slice(i + 1)
      .every(
        (b) =>
          a.x >= b.x + b.width ||
          b.x >= a.x + a.width ||
          a.y >= b.y + b.height ||
          b.y >= a.y + a.height,
      ),
  )
}

describe('the picture in a topic of a mind map', () => {
  it('comes with an XMind file, at the size the map shows it, and the map makes room', async () => {
    const read = (await mindMapFilePages(file(), 'plan.xmind', ids()))!
    const { shapes } = read.pages[0]
    expect(boardSchema.safeParse(onePage(shapes)).success).toBe(true)
    expect(named(shapes, 'Logo').picture).toEqual({
      src: url(png(160, 120)),
      width: 80,
      height: 60,
    })
    expect(named(shapes, 'Poster').picture).toMatchObject({ width: 320, height: 120 })
    expect(named(shapes, 'Lost').picture).toBeUndefined()
    // only the one that is not in the file is left out
    expect(read.left).toBe(1)
    expect(named(shapes, 'Logo').height).toBe(named(shapes, 'Plain').height + 60 + PICTURE_GAP)
    expect(named(shapes, 'Poster').width).toBeGreaterThanOrEqual(320 + 24)
    expect(apart(shapes)).toBe(true)
  })

  it('comes with an older XMind file too', async () => {
    const xml =
      '<xmap-content><sheet id="s"><topic id="r"><title>Root</title><children><topics type="attached">' +
      '<topic id="a"><title>Seal</title><xhtml:img xhtml:src="xap:attachments/seal.png" svg:width="50" svg:height="40"/></topic>' +
      '</topics></children></topic></sheet></xmap-content>'
    const read = (await mindMapFilePages(
      zipped([
        ['content.xml', text(xml)],
        ['attachments/seal.png', png(100, 80)],
      ]),
      'old.xmind',
      ids(),
    ))!
    expect(named(read.pages[0].shapes, 'Seal').picture).toMatchObject({ width: 50, height: 40 })
    expect(read.left).toBe(0)
  })

  it('goes back into an XMind file, from a collapsed topic too, and reads the same again', async () => {
    const { pages } = (await mindMapFilePages(file(), 'plan.xmind', ids()))!
    const root = named(pages[0].shapes, 'Launch')
    const folded = withFold([...pages[0].shapes], root.id, true)!
    const out = xmindFile([{ shapes: folded }], ids('x'))!
    const parts = await zipEntries(out.file, ['content.json', 'manifest.json'], { room: 1 << 22 })
    const manifest = JSON.parse(new TextDecoder().decode(parts.get('manifest.json')))
    const pictures = Object.keys(manifest['file-entries']).filter((name) =>
      name.startsWith('resources/'),
    )
    expect(pictures).toHaveLength(2)
    const back = (await mindMapFilePages(out.file, 'out.xmind', ids('b')))!
    expect(back.left).toBe(0)
    expect(named(back.pages[0].shapes, 'Logo').picture).toEqual(
      named(pages[0].shapes, 'Logo').picture,
    )
    expect(named(back.pages[0].shapes, 'Poster').picture).toMatchObject({ width: 320, height: 120 })
    // one shown in another shape than its own comes back as it was shown, and two topics whose
    // ids differ only by a sign keep a picture each
    const logo = named(pages[0].shapes, 'Logo')
    const poster = named(pages[0].shapes, 'Poster')
    const odd = pages[0].shapes.map((shape) => {
      const twin = shape === logo ? 'a/b' : shape === poster ? 'a_b' : undefined
      const renamed = twin ? { ...shape, id: twin } : shape
      const line =
        renamed.type === 'arrow' && (renamed.to === logo.id || renamed.to === poster.id)
          ? { ...renamed, to: renamed.to === logo.id ? 'a/b' : 'a_b' }
          : renamed
      return shape === logo
        ? ({ ...line, picture: { ...logo.picture!, width: 80, height: 20 } } as Shape)
        : (line as Shape)
    })
    const again = (await mindMapFilePages(
      xmindFile([{ shapes: odd }], ids('y'))!.file,
      'o',
      ids(),
    ))!
    expect(named(again.pages[0].shapes, 'Logo').picture).toEqual({
      src: logo.picture!.src,
      width: 80,
      height: 20,
    })
    expect(named(again.pages[0].shapes, 'Poster').picture!.src).toBe(poster.picture!.src)
  })

  it('is put in and taken out of a topic, which grows and shrinks by it', async () => {
    const { pages } = (await mindMapFilePages(file(), 'plan.xmind', ids()))!
    const plain = named(pages[0].shapes, 'Plain')
    const picture = { src: url(png(40, 30)), width: 200, height: 150 }
    const put = withPicture([...pages[0].shapes], plain.id, picture)!
    expect(named(put, 'Plain')).toMatchObject({
      picture,
      height: plain.height + 150 + PICTURE_GAP,
      width: Math.max(plain.width, 224),
    })
    expect(apart(put)).toBe(true)
    const { area, picture: box } = layoutOf(named(put, 'Plain'))
    expect(box).toMatchObject({ width: 200, height: 150 })
    expect(area.y).toBe(box!.y + 150 + PICTURE_GAP)
    const out = withPicture(put, plain.id)!
    expect(named(out, 'Plain').picture).toBeUndefined()
    expect(named(out, 'Plain').height).toBe(plain.height)
    expect(withPicture(out, plain.id)).toBeUndefined()
    // the same picture at another height is another picture; the very same is no change
    const taller = withPicture(put, plain.id, { ...picture, height: 100 })!
    expect(named(taller, 'Plain').height).toBe(plain.height + 100 + PICTURE_GAP)
    expect(withPicture(put, plain.id, { ...picture })).toBeUndefined()
    // a parent put in over the topic is a plain topic: the picture stays with its own
    const over = withParent(put, plain.id, ids('p'))!
    const parent = over.shapes.find((shape) => shape.id === over.topic)!
    expect(parent.picture).toBeUndefined()
    expect(parent.height).toBe(plain.height)
    // a topic made beside one with a picture is as tall as a topic, not as the picture
    const grown = withTopic(put, plain.id, true, ids('t'))!
    expect(grown.shapes.find((shape) => shape.id === grown.topic)!.height).toBe(plain.height)
    // made smaller than its picture, the topic shows it smaller
    const small = layoutOf({ ...named(put, 'Plain'), width: 124 })
    expect(small.picture).toMatchObject({ width: 100, height: 75 })
  })

  it('is set by an operation, read with the board, and drawn in a Visio drawing', async () => {
    const { pages } = (await mindMapFilePages(file(), 'plan.xmind', ids()))!
    const page = pageWith(pages[0].shapes)
    const plain = named(page.shapes, 'Plain').id
    const logo = named(page.shapes, 'Logo').id
    const run = applyOps(
      page,
      [
        { op: 'picture', on: plain, src: url(png(640, 640)) },
        { op: 'picture', on: logo },
        { op: 'picture', on: logo },
        { op: 'picture', on: plain, src: url(png(10, 10)), x: 0, y: 0 },
      ],
      { id: ids('o') },
    )
    expect(run.rejected.map((item) => [item.index, item.reason])).toEqual([
      [2, 'unsupported'],
      [3, 'invalid'],
    ])
    const read = describeBoard(run.board)
    expect(read.find((object) => object.text === 'Plain')).toMatchObject({
      picture: { width: 240, height: 240 },
    })
    expect(read.find((object) => object.text === 'Logo')).not.toHaveProperty('picture')
    const drawn = boardToVisio(onePage(run.board.shapes)).pages[0].items
    const item = drawn.find((one) => one.key === `${plain}/picture`)!
    const topic = named(run.board.shapes, 'Plain')
    expect(item).toMatchObject({ image: { mime: 'image/png' } })
    // where it stands in the topic, wherever the drawing puts the topic
    const boxOf = (one: unknown) => (one as { box: { y: number; width: number } }).box
    const own = boxOf(drawn.find((one) => one.key === plain))
    expect(boxOf(item).width).toBe(240)
    expect(boxOf(item).y - own.y).toBe(layoutOf(topic).picture!.y)
  })
})
