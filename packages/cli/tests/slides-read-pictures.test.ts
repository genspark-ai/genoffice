import { existsSync, readFileSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { solidPng } from '@genoffice/pptx-engine'
import { fakeApp, run, tempDir, writeMinimalPdf } from './helpers'

const INCH = 914400

/** Without creation ids an element is known by its number in the slide, which every slide starts over. */
async function dropCreationIds(deck: string): Promise<void> {
  const zip = await JSZip.loadAsync(readFileSync(deck))
  for (const name of Object.keys(zip.files).filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n))) {
    const xml = await zip.file(name)!.async('string')
    zip.file(name, xml.replace(/<a16:creationId[^>]*\/>/g, ''))
  }
  writeFileSync(deck, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function twoSlideDeck(dir: string): Promise<string> {
  const png = join(dir, 'photo.png')
  writeFileSync(png, solidPng(400, 200, [20, 40, 60]))
  const ops = join(dir, 'create.json')
  writeFileSync(
    ops,
    JSON.stringify([
      {
        op: 'addElement',
        target: { slide: 0 },
        kind: 'rect',
        offset: { x: INCH, y: INCH, cx: 2 * INCH, cy: INCH },
        fill: '#0F8F80',
        stroke: { color: '#D2542F', widthEmu: 25400 },
      },
      {
        op: 'addPicture',
        target: { slide: 0 },
        bytes: png,
        offset: { x: 4 * INCH, y: INCH, cx: 2 * INCH, cy: 2 * INCH },
      },
      { op: 'addBlankSlide', target: { slide: 0 } },
      {
        op: 'addPicture',
        target: { slide: 1 },
        bytes: png,
        offset: { x: 5 * INCH, y: 3 * INCH, cx: 2 * INCH, cy: INCH },
      },
      {
        op: 'addTable',
        target: { slide: 1 },
        rows: 2,
        cols: 2,
        offset: { x: INCH, y: 5 * INCH, cx: 4 * INCH, cy: INCH },
      },
    ]),
  )
  const out = join(dir, 'deck.pptx')
  expect((await run(['create', '--type', 'pptx', '--ops', ops, '--out', out, '--json'])).code).toBe(
    0,
  )
  return out
}

interface El {
  id: string
  type: string
  shape?: string
  fill?: { type: string; color?: string }
  line?: { color?: string; widthPt: number }
  picture?: { file: string; width?: number; height?: number; path?: string }
  cells?: string[][]
}

async function pages(deck: string, ...flags: string[]): Promise<{ elements: El[] }[]> {
  const r = await run(['slides', 'read', deck, ...flags, '--json'])
  expect(r.code).toBe(0)
  return r.json().detail.pages
}

describe('slides read: fills, pictures and table cells', () => {
  it('names the fill, outline and geometry of a shape', async () => {
    const [first] = await pages(await twoSlideDeck(tempDir()))
    const rect = first!.elements.find((e) => e.type === 'shape')!
    expect(rect.shape).toBe('rect')
    expect(rect.fill).toEqual({ type: 'solid', color: '#0F8F80' })
    expect(rect.line).toEqual({ color: '#D2542F', widthPt: 2 })
  })

  it('names the source file of a picture with its pixel size', async () => {
    const [first] = await pages(await twoSlideDeck(tempDir()))
    const picture = first!.elements.find((e) => e.type === 'picture')!.picture!
    expect(picture.file).toMatch(/^ppt\/media\/.+\.png$/)
    expect(picture).toMatchObject({ width: 400, height: 200 })
    expect(picture.path).toBeUndefined()
  })

  it('--pictures saves each source file once and names the copy', async () => {
    const dir = tempDir()
    const deck = await twoSlideDeck(dir)
    const out = join(dir, 'pictures')
    const r = await run(['slides', 'read', deck, '--pictures', out, '--json'])
    expect(r.code).toBe(0)
    const paths = (r.json().detail.pages as { elements: El[] }[])
      .flatMap((p) => p.elements)
      .filter((e) => e.picture)
      .map((e) => e.picture!.path!)
    expect(paths).toHaveLength(2)
    for (const path of paths) {
      expect(path.startsWith(out)).toBe(true)
      expect(readFileSync(path).equals(readFileSync(join(dir, 'photo.png')))).toBe(true)
    }
    expect(r.json().output_path).toBe(out)
    expect(r.json().summary).toContain(`${new Set(paths).size} picture file(s) saved`)
  })

  it('--pictures makes the directory even when the deck has no picture', async () => {
    const dir = tempDir()
    const deck = join(dir, 'plain.pptx')
    const ops = join(dir, 'create.json')
    writeFileSync(
      ops,
      JSON.stringify([
        {
          op: 'addElement',
          target: { slide: 0 },
          kind: 'textbox',
          offset: { x: INCH, y: INCH, cx: INCH, cy: INCH },
          paragraphs: [{ runs: [{ text: 'Plain' }] }],
        },
      ]),
    )
    expect(
      (await run(['create', '--type', 'pptx', '--ops', ops, '--out', deck, '--json'])).code,
    ).toBe(0)
    const out = join(dir, 'none')
    const r = await run(['slides', 'read', deck, '--pictures', out, '--json'])
    expect(r.json().summary).toContain('0 picture file(s) saved')
    expect(existsSync(out)).toBe(true)
  })

  it('a shape painted with the slide background reads with that fill', async () => {
    const dir = tempDir()
    const ops = join(dir, 'create.json')
    writeFileSync(
      ops,
      JSON.stringify([
        { op: 'setBackground', target: { slide: 0 }, kind: 'solid', color: '#102030' },
        {
          op: 'addElement',
          target: { slide: 0 },
          kind: 'rect',
          offset: { x: INCH, y: INCH, cx: INCH, cy: INCH },
          fill: '#0F8F80',
        },
      ]),
    )
    const deck = join(dir, 'deck.pptx')
    expect(
      (await run(['create', '--type', 'pptx', '--ops', ops, '--out', deck, '--json'])).code,
    ).toBe(0)
    const zip = await JSZip.loadAsync(readFileSync(deck))
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
    const painted = xml
      .replace('<p:sp>', '<p:sp useBgFill="1">')
      .replace(/<a:solidFill><a:srgbClr val="0F8F80"\/><\/a:solidFill>/, '')
    expect(painted).not.toBe(xml)
    expect(painted).not.toContain('0F8F80')
    zip.file('ppt/slides/slide1.xml', painted)
    writeFileSync(deck, await zip.generateAsync({ type: 'nodebuffer' }))
    const [page] = await pages(deck)
    expect(page!.elements.find((e) => e.type === 'shape')!.fill).toEqual({
      type: 'solid',
      color: '#102030',
    })
  })

  it('--pictures needs a directory', async () => {
    const r = await run(['slides', 'read', await twoSlideDeck(tempDir()), '--pictures', '--json'])
    expect(r.code).toBe(1)
    expect(r.json().message).toContain('--pictures <directory>')
  })

  it('--full lists a table by cell beside the joined text', async () => {
    const deck = await twoSlideDeck(tempDir())
    const full = (await pages(deck, '--full'))[1]!.elements.find((e) => e.type === 'table')!
    expect(full.cells).toEqual([
      ['', ''],
      ['', ''],
    ])
    const preview = (await pages(deck))[1]!.elements.find((e) => e.type === 'table')!
    expect(preview.cells).toBeUndefined()
  })
})

describe('render --el on a deck whose element ids repeat', () => {
  it('finds the element on the page --page names and asks for one when the id is ambiguous', async () => {
    if (process.platform === 'win32') return
    const dir = tempDir()
    const deck = await twoSlideDeck(dir)
    await dropCreationIds(deck)
    const [first, second] = await pages(deck)
    const id = second!.elements.find((e) => e.type === 'picture')!.id
    expect(first!.elements.map((e) => e.id)).toContain(id)
    const pdf = writeMinimalPdf(join(dir, 'export.pdf'), ['one', 'two'])
    const env = { ...process.env, GENOFFICE_APP_BIN: fakeApp(dir, pdf) }
    const shots = join(dir, 'shots')

    const onPage = await run(
      ['render', deck, '--out', shots, '--el', id, '--page', '2', '--json'],
      {
        env,
      },
    )
    expect(onPage.code).toBe(0)
    expect(existsSync(join(shots, `deck-02-${id}.png`))).toBe(true)

    const ambiguous = await run(['render', deck, '--out', shots, '--el', id, '--json'], { env })
    expect(ambiguous.code).toBe(1)
    expect(ambiguous.json().message).toBe(`${id} is on pages 1, 2`)
    expect(ambiguous.json().suggestion).toContain('--page')

    const third = join(dir, 'third.json')
    writeFileSync(third, JSON.stringify([{ op: 'addBlankSlide', target: { slide: 1 } }]))
    expect((await run(['slides', 'apply', deck, '--ops', third, '--json'])).code).toBe(0)
    const wrongPage = await run(
      ['render', deck, '--out', shots, '--el', id, '--page', '3', '--json'],
      { env },
    )
    expect(wrongPage.json().message).toBe(`--page 3 does not hold ${id}`)
    expect(wrongPage.json().suggestion).toBe(`${id} is on pages 1, 2; name one of them with --page`)

    const absent = await run(
      ['render', deck, '--out', shots, '--el', 'e_nope', '--page', '2', '--json'],
      { env },
    )
    expect(absent.json().message).toBe('no element e_nope on page 2')
  })
})
