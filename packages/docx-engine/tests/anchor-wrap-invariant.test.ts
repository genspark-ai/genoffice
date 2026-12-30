/** every writer that changes a wrap leaves an anchor the parser reads as exactly that wrap */
import { beforeAll, describe, expect, it } from 'vitest'
import {
  anchorWrapOf,
  applyImageWrap,
  parseDocx,
  swapAnchorWrap,
  type Block,
  type ImageWrap,
  type Run,
} from '../src/index'
import { runPictureAnchorOf } from '../src/parse'
import { patchRunPictureXml } from '../src/run-picture'
import {
  ANCHOR_FLAGS,
  ANCHOR_OWN,
  anchorShapes,
  asBlock,
  asRun,
  INLINE_DRAWING,
  PLACE_V,
  WRAP_CHOICES,
} from './helpers/anchor-shapes'
import { buildDocx } from './helpers/build-docx'

const shapes = anchorShapes()
const drawingOf = (xml: string) => /<w:drawing>[\s\S]*<\/w:drawing>/.exec(xml)![0]
const sideOf = (wrap: ImageWrap) => /-(left|right)$/.exec(wrap)?.[1]

function rewrapRun(drawing: string, wrap: ImageWrap): string {
  const cur = runPictureAnchorOf(drawing)
  return patchRunPictureXml(drawing, {
    wrap,
    offsetXEmu: cur.offsetXEmu ?? null,
    offsetYEmu: cur.offsetYEmu ?? null,
    relH: cur.relH ?? null,
    relV: cur.relV ?? null,
    lineCenterV: cur.lineCenterV ?? false,
  })
}

async function parsed(drawings: string[], kind: 'block' | 'run') {
  const bodyXml = drawings.map(kind === 'block' ? asBlock : asRun).join('')
  const doc = await parseDocx(await buildDocx({ bodyXml, withImage: true }))
  if (kind === 'block') {
    // a picture alone in its line is the one run of its paragraph, a floating one a picture block
    const lone = (b: Block) => (b.runs?.length === 1 ? b.runs[0].image : undefined)
    const blocks = doc.blocks.filter((b) => b.type === 'image' || lone(b))
    return { wraps: blocks.map((b) => (b.type === 'image' ? b.imageWrap : lone(b)!.wrap)), blocks }
  }
  const runs = doc.blocks.flatMap((block) => ('runs' in block ? (block.runs ?? []) : []))
  return {
    wraps: runs.filter((run: Run) => run.image).map((run: Run) => run.image!.wrap),
    blocks: [],
  }
}

const all = [INLINE_DRAWING, ...shapes.map((s) => s.drawing)]

describe('the wrap chosen is the wrap read back', () => {
  /** each picture block as the save has it: its paragraph and where the reader placed it */
  let blocks: Array<{ xml: string; xEmu: number | undefined }> = []
  beforeAll(async () => {
    const read = (await parsed(all, 'block')).blocks
    blocks = read.map((b) => ({ xml: b.originalXml!, xEmu: b.imageOffsetXEmu }))
    expect(blocks.length).toBe(all.length)
  })
  const rewrapBlock = (i: number, wrap: ImageWrap) =>
    swapAnchorWrap(blocks[i].xml, wrap, undefined, { xEmu: blocks[i].xEmu })

  it(`covers ${shapes.length} anchors and ${WRAP_CHOICES.length} wraps`, () => {
    expect(shapes.length).toBe(5 * 7 * 15 * 2)
    expect(new Set(shapes.map((s) => s.drawing)).size).toBe(shapes.length)
  })

  it('the parser reads every anchor as anchorWrapOf does', async () => {
    expect((await parsed(all, 'block')).wraps).toEqual(all.map((d) => anchorWrapOf(d, true)))
    expect((await parsed(all, 'run')).wraps).toEqual(all.map((d) => anchorWrapOf(d)))
    expect(anchorWrapOf(INLINE_DRAWING)).toBeUndefined()
  })

  it.each(WRAP_CHOICES)('%s on a picture block, through the parser', async (wrap) => {
    const out = all.map((_, i) => rewrapBlock(i, wrap))
    expect(out.map((xml) => anchorWrapOf(xml, true)).filter((read) => read !== wrap)).toEqual([])
    const read = (await parsed(out.map(drawingOf), 'block')).wraps
    expect(read.length).toBe(out.length)
    expect(read.filter((r) => r !== wrap)).toEqual([])
  })

  it.each(WRAP_CHOICES)('%s on a run picture, through the parser', async (wrap) => {
    const out = all.map((d) => rewrapRun(d, wrap))
    expect(out.map((xml) => anchorWrapOf(xml)).filter((read) => read !== wrap)).toEqual([])
    const read = (await parsed(out, 'run')).wraps
    expect(read.length).toBe(out.length)
    expect(read.filter((r) => r !== wrap)).toEqual([])
  })

  it.each(WRAP_CHOICES)('%s on a rebuilt anchor, wherever it is placed', (wrap) => {
    const places: Array<Parameters<typeof applyImageWrap>> = []
    for (const drawing of all) {
      const xml = asBlock(drawing)
      places.push([xml, wrap])
      for (const x of [476250, 4000000])
        for (const relH of ['page', 'margin', 'column'] as const)
          places.push([xml, wrap, { x, y: 0, relH }])
      for (const h of ['left', 'center', 'right'] as const)
        places.push([xml, wrap, undefined, { h, v: 'top' }])
    }
    const wrong = places.filter((args) => anchorWrapOf(applyImageWrap(...args), true) !== wrap)
    expect(wrong).toEqual([])
  })

  it('a kept anchor changes only its wrap; where it cannot, only its horizontal place', () => {
    const restated: string[] = []
    const rebuilt: string[] = []
    shapes.forEach((shape, at) => {
      for (const wrap of WRAP_CHOICES) {
        const pair = `${shape.name} -> ${wrap}`
        const outs = [
          ['block', rewrapBlock(at + 1, wrap)],
          ['run', rewrapRun(shape.drawing, wrap)],
        ] as const
        for (const [kind, out] of outs) {
          for (const kept of [ANCHOR_OWN, ANCHOR_FLAGS, PLACE_V, 'relativeHeight="251658247"'])
            expect(out, pair).toContain(kept)
          if (out.includes(shape.positionH)) continue
          const was = sideOf(anchorWrapOf(shape.drawing, kind === 'block')!)
          const across = shape.positionH.replace(/>(left|right)</, `>${sideOf(wrap)}<`)
          // across the page in the frame it had: on a flip, and off a right
          // alignment, which reads as the right side whatever wraps it
          const flip = was && sideOf(wrap) && was !== sideOf(wrap)
          const offRight = shape.positionH.includes('>right<') && sideOf(wrap) === 'left'
          if ((flip || offRight) && out.includes(across)) continue
          if (/<wp:positionH relativeFrom="margin"><wp:posOffset>-?\d+</.test(out)) {
            expect(kind).toBe('block')
            restated.push(pair)
          } else {
            expect(out, pair).toContain(
              `<wp:positionH relativeFrom="column"><wp:align>${sideOf(wrap)}</wp:align></wp:positionH>`,
            )
            rebuilt.push(`${kind}: ${pair}`)
          }
        }
      }
    })
    // centred in its column a picture reads as a band, whatever wraps it
    const centred = shapes.filter((s) => s.columnCentre)
    const sided = WRAP_CHOICES.filter(sideOf)
    expect(new Set(rebuilt)).toEqual(
      new Set(
        ['block', 'run'].flatMap((kind) =>
          centred.flatMap((s) => sided.map((wrap) => `${kind}: ${s.name} -> ${wrap}`)),
        ),
      ),
    )
    expect(rebuilt.length).toBe(2 * 15 * 2 * 6)
    // a picture block in the left margin strip reads on the left: for the right it is restated in place
    const strip = shapes.filter((s) =>
      /leftMargin frame, (offset|aligned (left|center|right))/.test(s.name),
    )
    expect(new Set(restated)).toEqual(
      new Set(
        strip.flatMap((s) =>
          sided.filter((w) => sideOf(w) === 'right').map((w) => `${s.name} -> ${w}`),
        ),
      ),
    )
    expect(restated.length).toBe(5 * 15 * 2 * 3)
  })
})
