import { describe, expect, it } from 'vitest'
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { dirname, join } from 'node:path'
import { addPicture, groupElements, openPptx, type GroupElement } from '@genoffice/pptx-engine'
import type { PictureElement } from '@genoffice/pptx-engine'
import { runTxn } from '../src/index'

const here = dirname(fileURLToPath(import.meta.url))
const PNG = Uint8Array.from(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
    'base64',
  ),
)
const BAKED =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='

async function deck() {
  const opened = await openPptx(
    readFileSync(join(here, '../../pptx-engine/tests/fixtures/01_standard_business.pptx')),
  )
  for (let i = 0; i < 3; i++)
    addPicture(opened, opened.deck.slides[0]!, {
      bytes: PNG,
      ext: 'png',
      offset: { x: 914400 * (i + 1), y: 914400, cx: 914400, cy: 914400 },
    })
  const pics = opened.deck.slides[0]!.elements.filter((e) => e.type === 'picture')
  const grouped = groupElements(opened, 0, [pics[1]!.id, pics[2]!.id])!
  return { opened, groupId: grouped.groupId }
}

describe('formatPicture op', () => {
  it('reaches several pictures and a group member in one op, each with its own image and effects', async () => {
    const { opened, groupId } = await deck()
    const slide = opened.deck.slides[0]!
    const top = slide.elements.find((e) => e.type === 'picture')!
    const member = (slide.elements.find((e) => e.id === groupId) as GroupElement).children[0]!
    const r = runTxn(opened, {
      ops: [
        {
          op: 'formatPicture',
          target: { slide: 0, el: top.id },
          targets: [
            { el: top.id, baked: { base64: BAKED, ext: 'png' }, imageEffects: { saturation: 2 } },
            {
              el: member.id,
              group: groupId,
              baked: { base64: BAKED, ext: 'png' },
              imageEffects: { colorTemp: 4700 },
            },
          ],
          patch: { transparent: '#FFFFFF' },
        },
      ],
    })
    expect(r.applied).toBe(true)
    const after = r.records![0]!.after as {
      targets: Array<{ elementId: string; groupId?: string }>
    }
    expect(after.targets).toHaveLength(2)
    const now = opened.deck.slides[0]!
    const first = now.elements.find((e) => e.id === after.targets[0]!.elementId) as PictureElement
    const grp = now.elements.find((e) => e.id === after.targets[1]!.groupId) as GroupElement
    const second = grp.children.find((c) => c.id === after.targets[1]!.elementId) as PictureElement
    expect(first.imgEffects).toEqual({ saturation: 2 })
    expect(second.imgEffects).toEqual({ colorTemp: 4700 })
    expect(first.clrChange?.from).toBe('#FFFFFF')
    expect(second.clrChange?.from).toBe('#FFFFFF')
  })

  it('a dry run leaves no media or relationship behind', async () => {
    const { opened } = await deck()
    const top = opened.deck.slides[0]!.elements.find((e) => e.type === 'picture')!
    const parts = [...opened.archive.entries.keys()].sort()
    const rels = opened.archive.readText('ppt/slides/_rels/slide1.xml.rels')
    const plan = runTxn(opened, {
      dryRun: true,
      ops: [
        {
          op: 'formatPicture',
          target: { slide: 0, el: top.id },
          patch: { imageEffects: { saturation: 0 }, baked: { base64: BAKED, ext: 'png' } },
        },
      ],
    })
    expect(plan.failures ?? []).toEqual([])
    expect([...opened.archive.entries.keys()].sort()).toEqual(parts)
    expect(opened.archive.readText('ppt/slides/_rels/slide1.xml.rels')).toBe(rels)
  })

  it('a crop may reach past the image (Fit), but not swallow it', async () => {
    const { opened } = await deck()
    const top = opened.deck.slides[0]!.elements.find((e) => e.type === 'picture')!
    const crop = (srcRect: object) =>
      runTxn(opened, {
        ops: [{ op: 'setPictureSrcRect', target: { slide: 0, el: top.id }, srcRect }],
      })
    expect(crop({ l: 0, r: 0, t: -0.5, b: -0.5 }).applied).toBe(true)
    expect((top as PictureElement).srcRect).toEqual({ l: 0, r: 0, t: -0.5, b: -0.5 })
    expect(crop({ l: 0.6, r: 0.5 }).applied).toBe(false)
  })
})
