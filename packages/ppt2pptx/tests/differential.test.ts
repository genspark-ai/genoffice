/**
 * The wasm reader and writer (packages/core-wasm/rust/src/ppt) against the
 * TypeScript they replaced (tests/reference-*.ts): on the real fixture, on
 * synthetic decks covering the model's features, and on many deterministically
 * damaged copies of each, both sides must agree exactly: the same .pptx parts
 * (names, order, bytes), slide count and warnings, the same model from
 * parsePptPresentation (pictures included), or the same error (class, code,
 * message).
 */
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { openOle2Container } from '@genoffice/compound-file'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { convertPptToPptx, parsePptPresentation } from '../src/index'
import { convertPptToPptx as referenceConvert } from './reference-index'
import { parsePptPresentation as referenceParse } from './reference-ppt'
import {
  buildPatternDib,
  buildPicturesStream,
  buildPptContainer,
  buildPptStreams,
  type BuildOptions,
  type SlideSpec,
} from './synthetic-ppt'

interface Streams {
  document: Uint8Array
  currentUser: Uint8Array
  pictures?: Uint8Array
}

type Outcome<T> = { ok: true; value: T } | { ok: false; error: unknown }

async function settle<T>(run: () => T | Promise<T>): Promise<Outcome<T>> {
  try {
    return { ok: true, value: await run() }
  } catch (error) {
    return { ok: false, error }
  }
}

function errorShape(error: unknown): unknown {
  if (!(error instanceof Error)) return { thrown: error }
  return {
    class: error.constructor.name,
    name: error.name,
    message: error.message,
    code: (error as { code?: unknown }).code,
  }
}

/** every entry of a package, in archive order: name, folder or not, bytes */
async function partsOf(bytes: Uint8Array): Promise<Array<[string, boolean, Uint8Array]>> {
  const zip = await JSZip.loadAsync(bytes)
  const out: Array<[string, boolean, Uint8Array]> = []
  for (const [name, entry] of Object.entries(zip.files)) {
    out.push([name, entry.dir, entry.dir ? new Uint8Array(0) : await entry.async('uint8array')])
  }
  return out
}

async function expectSameConversion(bytes: Uint8Array, label: string): Promise<string> {
  const ours = await settle(() => convertPptToPptx(bytes))
  const theirs = await settle(() => referenceConvert(bytes))
  if (!ours.ok || !theirs.ok) {
    expect(ours.ok, label).toBe(theirs.ok)
    expect(errorShape(ours.ok ? null : ours.error), label).toEqual(
      errorShape(theirs.ok ? null : theirs.error),
    )
    return theirs.ok ? 'ok' : String((theirs.error as { code?: string }).code ?? 'error')
  }
  expect(ours.value.slideCount, label).toBe(theirs.value.slideCount)
  expect(ours.value.warnings, label).toEqual(theirs.value.warnings)
  const [mine, reference] = await Promise.all([
    partsOf(ours.value.bytes),
    partsOf(theirs.value.bytes),
  ])
  expect(
    mine.map(([name, dir]) => [name, dir]),
    label,
  ).toEqual(reference.map(([name, dir]) => [name, dir]))
  for (const [index, [name, , data]] of reference.entries()) {
    const own = mine[index]![2]
    if (Buffer.compare(own, data) !== 0) {
      // a readable diff for the XML parts
      expect(Buffer.from(own).toString('utf8'), `${label}: ${name}`).toBe(
        Buffer.from(data).toString('utf8'),
      )
      expect(Buffer.compare(own, data), `${label}: ${name}`).toBe(0)
    }
  }
  return 'ok'
}

function expectSameModel(streams: Streams, label: string): void {
  const args = [streams.document, streams.currentUser, streams.pictures ?? null] as const
  let ours: Outcome<ReturnType<typeof parsePptPresentation>>
  let theirs: Outcome<ReturnType<typeof referenceParse>>
  try {
    ours = { ok: true, value: parsePptPresentation(...args) }
  } catch (error) {
    ours = { ok: false, error }
  }
  try {
    theirs = { ok: true, value: referenceParse(...args) }
  } catch (error) {
    theirs = { ok: false, error }
  }
  if (!ours.ok || !theirs.ok) {
    expect(ours.ok, label).toBe(theirs.ok)
    expect(errorShape(ours.ok ? null : ours.error), label).toEqual(
      errorShape(theirs.ok ? null : theirs.error),
    )
    return
  }
  const { pictures: ownPictures, ...own } = ours.value
  const { pictures: referencePictures, ...reference } = theirs.value
  expect(own, label).toStrictEqual(reference)
  expect(ownPictures.size, label).toBe(referencePictures.size)
  for (let pib = -1; pib <= referencePictures.size + 1; pib++) {
    const mine = ownPictures.get(pib)
    const theirsMedia = referencePictures.get(pib)
    expect(mine === null, `${label}: pib ${pib}`).toBe(theirsMedia === null)
    if (mine && theirsMedia) {
      expect(mine.mediaType, label).toBe(theirsMedia.mediaType)
      expect(mine.extension, label).toBe(theirsMedia.extension)
      expect(Buffer.compare(mine.bytes, theirsMedia.bytes), `${label}: pib ${pib}`).toBe(0)
    }
  }
}

/* ---------- the corpus ---------- */

const LEGACY_SAMPLE = fileURLToPath(new URL('fixtures/legacy-sample.ppt', import.meta.url))

function streamsOfContainer(bytes: Uint8Array): Streams {
  const opened = openOle2Container(bytes, { maxBytes: 2 ** 30, maxStreamBytes: 2 ** 30 })
  if (!opened.ok) throw new Error(opened.detail)
  const stream = (name: string): Uint8Array | undefined => opened.container.stream(name)
  return {
    document: stream('PowerPoint Document')!,
    currentUser: stream('Current User') ?? new Uint8Array(0),
    pictures: stream('Pictures'),
  }
}

/** a stand-in PNG: the reader keeps a PNG blip's bytes as they are */
const PNG = Uint8Array.from([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 1, 2, 3, 4, 5, 6, 7, 8,
])

const OPT = {
  rotation: 0x0004,
  dxTextLeft: 0x0081,
  wrapText: 0x0085,
  anchorText: 0x0087,
  textFlow: 0x0088,
  textBooleans: 0x00bf,
  fillType: 0x0180,
  fillColor: 0x0181,
  fillOpacity: 0x0182,
  fillBackColor: 0x0183,
  fillBlip: 0x0186,
  fillAngle: 0x018b,
  fillFocus: 0x018c,
  fillToLeft: 0x018d,
  fillBooleans: 0x01bf,
  lineColor: 0x01c0,
  lineWidth: 0x01cb,
  lineStyle: 0x01cd,
  lineDashing: 0x01ce,
  lineBooleans: 0x01ff,
}

const SYNTHETIC: Array<{
  name: string
  specs: SlideSpec[]
  options?: BuildOptions
  pictures?: Uint8Array
}> = [
  {
    name: 'two text slides',
    specs: [
      {
        textSequences: [
          { kind: 0, text: 'Quarterly Review' },
          { kind: 1, text: 'Revenue\nUp 12%' },
        ],
      },
      { textSequences: [{ kind: 4, text: 'Next steps' }] },
    ],
  },
  {
    name: 'outline text, a second generation and a wide slide',
    specs: [{ textSequences: [{ kind: 0, text: 'Old title' }] }],
    options: {
      outlineTexts: true,
      slideSize: [7680, 4320],
      secondGeneration: [
        {
          textSequences: [
            { kind: 0, text: 'New title' },
            { kind: 1, text: 'One\rTwo\rThree' },
          ],
        },
        { textSequences: [{ kind: 1, text: 'Second' }] },
      ],
    },
  },
  {
    name: 'styled runs, bullets and characters XML escapes or drops',
    specs: [
      {
        textSequences: [
          {
            kind: 1,
            text: 'Tom & "Jerry" <b>\u000bsoft\u0001break 😀 \ud800 lone \udc00 ￾',
            style: {
              align: 2,
              bold: true,
              shadow: true,
              size: 28,
              colorRgb: 0x3366ff,
              bullet: true,
            },
          },
          {
            kind: 4,
            text: 'Bulleted',
            atom: 'bytes',
            style: { bullet: true, bulletColorRgb: 0x0000ff, bulletHasColor: true },
          },
          { kind: 1, text: 'Numbered\rlist', autoNumber: { scheme: 3, startAt: 4 } },
          { kind: 2, text: 'Slide * of fields', metaChars: [{ type: 0x0fd8, position: 6 }] },
        ],
      },
    ],
  },
  {
    name: 'fills, lines and text-body properties',
    specs: [
      {
        backgroundRgb: 0x204060,
        textSequences: [
          {
            kind: 4,
            text: 'Solid, half transparent',
            shapeType: 1,
            anchor: [100, 100, 2000, 800],
            props: {
              [OPT.fillType]: 0,
              [OPT.fillColor]: 0x00ff00,
              [OPT.fillOpacity]: 0x8000,
              [OPT.fillBooleans]: 0x00100010,
              [OPT.lineColor]: 0x0000ff,
              [OPT.lineWidth]: 25400,
              [OPT.lineDashing]: 6,
              [OPT.lineStyle]: 1,
              [OPT.anchorText]: 4,
              [OPT.textFlow]: 5,
              [OPT.wrapText]: 2,
              [OPT.dxTextLeft]: 0,
              [OPT.textBooleans]: 0x00020002,
              [OPT.rotation]: 90 << 16,
            },
          },
          {
            kind: 4,
            text: 'Linear gradient',
            shapeType: 3,
            anchor: [900, 100, 2000, 1600],
            props: {
              [OPT.fillType]: 7,
              [OPT.fillColor]: 0xff0000,
              [OPT.fillBackColor]: 0x00ffff,
              [OPT.fillAngle]: (-45 << 16) >>> 0,
              [OPT.fillFocus]: 50,
              [OPT.fillBooleans]: 0x00100010,
            },
          },
          {
            kind: 4,
            text: 'Radial gradient',
            shapeType: 1,
            anchor: [1700, 100, 2000, 2400],
            props: {
              [OPT.fillType]: 6,
              [OPT.fillToLeft]: 0x8000,
              [OPT.fillBooleans]: 0x00100010,
              [OPT.lineBooleans]: 0x00080000,
            },
          },
          {
            kind: 4,
            text: 'Arc',
            shapeType: 19,
            anchor: [2500, 100, 1500, 3200],
            props: { [OPT.rotation]: 30 << 16 },
          },
          {
            kind: 4,
            text: 'Picture fill',
            shapeType: 1,
            anchor: [3300, 100, 900, 4000],
            props: { [OPT.fillType]: 2, [OPT.fillBlip]: 1, [OPT.fillBooleans]: 0x00100010 },
          },
          {
            kind: 4,
            text: 'Pattern fill',
            shapeType: 1,
            anchor: [3300, 1000, 1900, 4000],
            props: { [OPT.fillType]: 1, [OPT.fillBlip]: 2, [OPT.fillBooleans]: 0x00100010 },
          },
        ],
        pictures: [
          { anchor: [200, 3000, 4000, 1200], pib: 1 },
          { anchor: [1300, 3000, 4000, 2200], pib: 1, props: { [OPT.rotation]: 270 << 16 } },
          { anchor: [2300, 3000, 4000, 3200], pib: 7 },
        ],
      },
      {
        textSequences: [{ kind: 0, text: 'Grouped' }],
        groups: [
          {
            anchor: [500, 500, 3000, 2500],
            bounds: [0, 0, 1000, 1000],
            rotation: 45,
            flipH: true,
            members: [
              { childAnchor: [0, 0, 500, 500], text: 'top left' },
              { childAnchor: [500, 500, 1000, 1000], text: 'bottom right', rotation: 90 },
            ],
          },
        ],
        pictures: [{ anchor: [3000, 3000, 4000, 4000], pib: 1 }],
      },
    ],
    pictures: buildPicturesStream([
      PNG,
      { dib: buildPatternDib([0x00, 0xff, 0xff, 0xff, 0x00, 0xff, 0xff, 0xff]) },
    ]),
  },
  {
    name: 'an encrypted deck',
    specs: [{ textSequences: [{ kind: 0, text: 'Secret' }] }],
    options: { encrypted: true },
  },
  {
    name: 'outline meta characters and no shapes',
    specs: [
      {
        textSequences: [
          { kind: 0, text: 'Footer *', metaChars: [{ type: 0x0fda, position: 7 }] },
          { kind: 1, text: 'Date *', metaChars: [{ type: 0x0ff7, position: 5 }] },
        ],
      },
    ],
    options: { outlineTexts: true, outlineMetaChars: true },
  },
]

function syntheticStreams(entry: (typeof SYNTHETIC)[number]): Streams {
  const streams = buildPptStreams(entry.specs, entry.options)
  return { ...streams, pictures: entry.pictures }
}

const containerOf = (streams: Streams): Uint8Array =>
  buildPptContainer(streams.document, streams.currentUser, streams.pictures)

/* ---------- seeded damage ---------- */

function mulberry32(seed: number): () => number {
  let a = seed >>> 0
  return () => {
    a = (a + 0x6d2b79f5) >>> 0
    let t = a
    t = Math.imul(t ^ (t >>> 15), t | 1)
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61)
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296
  }
}

/** one damaged copy of a stream: flipped bytes, a smashed u32, a cut, or a copied block */
function damage(bytes: Uint8Array, random: () => number): Uint8Array {
  if (bytes.length === 0) return bytes
  const out = bytes.slice()
  const at = (): number => Math.floor(random() * out.length)
  switch (Math.floor(random() * 5)) {
    case 0: {
      for (let n = 1 + Math.floor(random() * 8); n > 0; n--)
        out[at()]! ^= 1 << Math.floor(random() * 8)
      return out
    }
    case 1: {
      const where = at() & ~3
      const values = [0, 0xffffffff, 0x7fffffff, 0x80000000, Math.floor(random() * 2 ** 32), 1]
      if (where + 4 <= out.length)
        new DataView(out.buffer).setUint32(
          where,
          values[Math.floor(random() * values.length)]!,
          true,
        )
      return out
    }
    case 2:
      return out.subarray(0, at())
    case 3: {
      const from = at()
      const to = at()
      const length = Math.min(Math.floor(random() * 64), out.length - Math.max(from, to))
      out.copyWithin(to, from, from + length)
      return out
    }
    default: {
      // a record header's length field: the reader's favourite target
      const where = at()
      for (let i = where; i + 8 <= out.length && i < where + 4096; i++) {
        if ((out[i]! & 0x0f) === 0x0f && out[i + 3] === 0x0f) {
          new DataView(out.buffer).setUint32(i + 4, Math.floor(random() * 2 ** 20), true)
          break
        }
      }
      return out
    }
  }
}

function damagedCopies(streams: Streams, seed: number, count: number): Streams[] {
  const random = mulberry32(seed)
  const out: Streams[] = []
  for (let n = 0; n < count; n++) {
    const pick = random()
    out.push(
      pick < 0.8
        ? { ...streams, document: damage(streams.document, random) }
        : pick < 0.9
          ? { ...streams, currentUser: damage(streams.currentUser, random) }
          : { ...streams, pictures: streams.pictures && damage(streams.pictures, random) },
    )
  }
  return out
}

/* ---------- a drawing the builder cannot express ---------- */

function recordOf(type: number, payload: Uint8Array, instance = 0, version = 0): Uint8Array {
  const out = new Uint8Array(8 + payload.length)
  const view = new DataView(out.buffer)
  view.setUint16(0, ((instance & 0xfff) << 4) | (version & 0xf), true)
  view.setUint16(2, type, true)
  view.setUint32(4, payload.length, true)
  out.set(payload, 8)
  return out
}

function containerOfRecords(type: number, children: Uint8Array[]): Uint8Array {
  const payload = new Uint8Array(children.reduce((sum, c) => sum + c.length, 0))
  let at = 0
  for (const child of children) {
    payload.set(child, at)
    at += child.length
  }
  return recordOf(type, payload, 0, 0xf)
}

/** `depth` ProgTags containers, each holding the next */
function nestedProgTags(depth: number): Uint8Array {
  const out = new Uint8Array(8 * (depth + 1))
  const view = new DataView(out.buffer)
  for (let i = 0; i <= depth; i++) {
    view.setUint16(i * 8, 0xf, true)
    view.setUint16(i * 8 + 2, i === depth ? 0x1389 : 0x1388, true)
    view.setUint32(i * 8 + 4, 8 * (depth - i), true)
  }
  return out
}

/** one text shape whose client data nests ProgTags `depth` deep */
function deepProgTagsDeck(depth: number): Streams {
  const u32 = (value: number): Uint8Array => new Uint8Array(new Uint32Array([value]).buffer)
  const anchor = new Uint8Array(new Int16Array([0, 0, 2000, 1000]).buffer)
  const fsp = (shapeType: number, flags: number, spid: number): Uint8Array =>
    recordOf(0xf00a, new Uint8Array([...u32(spid), ...u32(flags)]), shapeType, 2)
  const shape = containerOfRecords(0xf004, [
    fsp(202, 0xa00, 2),
    recordOf(0xf010, anchor),
    containerOfRecords(0xf011, [nestedProgTags(depth)]),
    recordOf(
      0xf00d,
      new Uint8Array([...recordOf(0x0f9f, u32(4)), ...recordOf(0x0fa0, new Uint8Array([0x78, 0]))]),
    ),
  ])
  const patriarch = containerOfRecords(0xf004, [fsp(0, 0x5, 1)])
  const rawDrawing = containerOfRecords(0x040c, [
    containerOfRecords(0xf002, [containerOfRecords(0xf003, [patriarch, shape])]),
  ])
  return buildPptStreams([{ textSequences: [], rawDrawing }])
}

/* ---------- the tests ---------- */

describe('ppt2pptx wasm core against the TypeScript reference', () => {
  const sample = new Uint8Array(readFileSync(LEGACY_SAMPLE))
  const sampleStreams = streamsOfContainer(sample)

  it('converts the real fixture to the same parts', async () => {
    expect(await expectSameConversion(sample, 'legacy-sample.ppt')).toBe('ok')
    expectSameModel(sampleStreams, 'legacy-sample.ppt')
  })

  it.each(SYNTHETIC.map((entry) => [entry.name, entry] as const))(
    'agrees on a synthetic deck: %s',
    async (_name, entry) => {
      const streams = syntheticStreams(entry)
      await expectSameConversion(containerOf(streams), entry.name)
      expectSameModel(streams, entry.name)
    },
  )

  it('agrees on damaged copies of the real fixture', async () => {
    const outcomes = new Map<string, number>()
    for (const [index, streams] of damagedCopies(sampleStreams, 0x5eed, 160).entries()) {
      const label = `legacy-sample damage #${index}`
      const result = await expectSameConversion(containerOf(streams), label)
      outcomes.set(result, (outcomes.get(result) ?? 0) + 1)
      expectSameModel(streams, label)
    }
    // the corpus exercises both paths
    expect(outcomes.get('ok')).toBeGreaterThan(0)
    expect(outcomes.size).toBeGreaterThan(1)
  })

  it('agrees on damaged copies of the synthetic decks', async () => {
    for (const [deck, entry] of SYNTHETIC.entries()) {
      for (const [index, streams] of damagedCopies(
        syntheticStreams(entry),
        deck + 1,
        60,
      ).entries()) {
        const label = `${entry.name} damage #${index}`
        await expectSameConversion(containerOf(streams), label)
        expectSameModel(streams, label)
      }
    }
  })

  it('runs out of call stack where the TypeScript did, on ProgTags nested without end', async () => {
    // V8's own depth moves with the engine and how warm the code is (in Node
    // it overflowed anywhere from ~3,700 to ~8,000 levels); the core stops at
    // a fixed 6,000 with the same RangeError
    for (const depth of [1, 1000, 100_000]) {
      const streams = deepProgTagsDeck(depth)
      await expectSameConversion(containerOf(streams), `ProgTags ${depth} deep`)
      expectSameModel(streams, `ProgTags ${depth} deep`)
    }
    await expect(convertPptToPptx(containerOf(deepProgTagsDeck(6000)))).resolves.toBeDefined()
    await expect(convertPptToPptx(containerOf(deepProgTagsDeck(6001)))).rejects.toThrow(
      new RangeError('Maximum call stack size exceeded'),
    )
  })

  it('takes sin and cos from the engine, as the TypeScript did', async () => {
    // V8's Math.sin/cos (glibc's) and the core's own (fdlibm's) part in the
    // last bit now and then; skew the engine's far more than that and the
    // two must still agree, and differ from the unskewed conversion
    const entry = SYNTHETIC.find((e) => e.name.startsWith('fills'))!
    const bytes = containerOf(syntheticStreams(entry))
    const plain = await partsOf((await convertPptToPptx(bytes)).bytes)
    const { sin, cos } = Math
    Math.sin = (x: number): number => sin(x) * 1.25
    Math.cos = (x: number): number => cos(x) * 0.75
    try {
      await expectSameConversion(bytes, 'skewed trig')
      expectSameModel(syntheticStreams(entry), 'skewed trig')
      const skewed = await partsOf((await convertPptToPptx(bytes)).bytes)
      const slide = (parts: typeof plain): string =>
        Buffer.from(parts.find(([name]) => name === 'ppt/slides/slide2.xml')![2]).toString()
      expect(slide(skewed)).not.toBe(slide(plain))
    } finally {
      Math.sin = sin
      Math.cos = cos
    }
  })

  it('counts field ids across conversions as the writer always did', async () => {
    const entry = SYNTHETIC.find((e) => e.name.startsWith('outline meta'))!
    const bytes = containerOf(syntheticStreams(entry))
    for (let n = 0; n < 3; n++) await expectSameConversion(bytes, `field ids, run ${n}`)
  })
})
