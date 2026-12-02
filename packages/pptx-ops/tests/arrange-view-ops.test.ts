import { describe, it, expect } from 'vitest'
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { dirname, join } from 'node:path'
import {
  createBlankPptx,
  elementNvProps,
  isAspectLockedXml,
  openPptx,
  parseMasterPart,
  parsePartGuides,
  patchSlideXml,
  readViewSettings,
  savePptx,
  type OpenedPptx,
} from '@genoffice/pptx-engine'
import { buildRenderSlide } from '@genoffice/pptx-render'
import { runTxn } from '../src/ops/executor'
import '../src/ops/index'

const here = dirname(fileURLToPath(import.meta.url))
const fixture = () =>
  readFileSync(join(here, '../../pptx-engine/tests/fixtures/01_standard_business.pptx'))

describe('setElementLocked', () => {
  it('locks an object, survives save and reopen, and unlocks again', async () => {
    const opened = await openPptx(fixture())
    const at = opened.deck.slides[0]!.elements.findIndex((el) => el.type !== 'passthrough')
    const id = () => opened.deck.slides[0]!.elements[at]!.id
    const transform = { ...opened.deck.slides[0]!.elements[at]!.transform.offset }

    const lock = runTxn(opened, {
      ops: [{ op: 'setElementLocked', target: { slide: 0, el: id() }, locked: true }],
    })
    expect(lock.applied).toBe(true)
    expect(elementNvProps(opened.deck.slides[0]!.elements[at]!).locked).toBe(true)
    expect(opened.deck.slides[0]!.elements[at]!.transform.offset).toEqual(transform)

    const again = runTxn(opened, {
      ops: [{ op: 'setElementLocked', target: { slide: 0, el: id() }, locked: true }],
    })
    expect(again.applied).toBe(false)

    const reopened = await openPptx(await savePptx(opened))
    const saved = reopened.deck.slides[0]!.elements[at]!
    expect(elementNvProps(saved).locked).toBe(true)
    expect(saved.anchor.originalXml).toMatch(/noMove="1"[^>]*noResize="1"/)

    const unlock = runTxn(reopened, {
      ops: [{ op: 'setElementLocked', target: { slide: 0, el: saved.id }, locked: false }],
    })
    expect(unlock.applied).toBe(true)
    const freed = reopened.deck.slides[0]!.elements[at]!
    expect(elementNvProps(freed).locked).toBe(false)
    expect(freed.anchor.originalXml).not.toMatch(/noMove|noResize|noRot=/)
  })

  it('setElementAspectLock ticks Lock aspect ratio, survives a reopen and reaches the render node', async () => {
    const opened = await openPptx(fixture())
    const slide = () => opened.deck.slides[0]!
    const at = slide().elements.findIndex((el) => el.type === 'shape' || el.type === 'text')
    const set = (o: OpenedPptx, locked: boolean) =>
      runTxn(o, {
        ops: [
          {
            op: 'setElementAspectLock',
            target: { slide: 0, el: o.deck.slides[0]!.elements[at]!.id },
            locked,
          },
        ],
      })
    const kept = () => isAspectLockedXml(slide().elements[at]!.anchor.originalXml)
    expect(kept()).toBe(false)
    expect(set(opened, true).applied).toBe(true)
    expect(set(opened, true).applied).toBe(false)
    expect(kept()).toBe(true)
    expect(elementNvProps(slide().elements[at]!).locked).toBe(false)
    const metrics = { measure: () => ({ width: 10, ascent: 8, descent: 2 }) }
    const render = buildRenderSlide(slide(), opened.deck.size, 1280, metrics as never)
    expect(render.nodes.find((n) => n.sourceId === slide().elements[at]!.id)?.aspectLocked).toBe(
      true,
    )

    const reopened = await openPptx(await savePptx(opened))
    const saved = reopened.deck.slides[0]!.elements[at]!
    expect(saved.anchor.originalXml).toMatch(/<a:spLocks[^>]*noChangeAspect="1"/)
    expect(set(reopened, false).applied).toBe(true)
    expect(reopened.deck.slides[0]!.elements[at]!.anchor.originalXml).not.toContain(
      'noChangeAspect',
    )
  })

  it('marks the render node of a locked object and of nothing else', async () => {
    const opened = await openPptx(fixture())
    const slide = () => opened.deck.slides[0]!
    const at = slide().elements.findIndex((el) => el.type !== 'passthrough')
    runTxn(opened, {
      ops: [
        {
          op: 'setElementLocked',
          target: { slide: 0, el: slide().elements[at]!.id },
          locked: true,
        },
      ],
    })
    const metrics = { measure: () => ({ width: 10, ascent: 8, descent: 2 }) }
    const render = buildRenderSlide(slide(), opened.deck.size, 1280, metrics as never)
    const locked = render.nodes.filter((n) => n.locked).map((n) => n.sourceId)
    expect(locked).toEqual([slide().elements[at]!.id])
  })
})

describe('setViewSettings', () => {
  it("writes guides, snap and spacing, and reads them back after a save; guide visibility is not the file's", async () => {
    const opened = await openPptx(await createBlankPptx())
    const { cx, cy } = opened.deck.size
    const r = runTxn(opened, {
      ops: [
        {
          op: 'setViewSettings',
          snapToGrid: true,
          gridSpacing: 180000,
          guides: [
            { orient: 'vert', pos: cx / 2 },
            { orient: 'horz', pos: cy / 4 },
          ],
        },
      ],
    })
    expect(r.applied).toBe(true)

    const reopened = await openPptx(await savePptx(opened))
    const view = readViewSettings(reopened)
    expect(view.showGuides).toBeNull()
    expect(reopened.archive.readText('ppt/viewProps.xml')).not.toContain('showGuides')
    // the slide view lists the same guides
    expect(reopened.archive.readText('ppt/viewProps.xml')).toMatch(
      /<p:guideLst><p:guide pos="\d+"\/><p:guide orient="horz" pos="\d+"\/><\/p:guideLst>/,
    )
    expect(reopened.archive.readText('ppt/presentation.xml')!.match(/<p15:clr>/g)).toHaveLength(2)
    expect(view.snapToGrid).toBe(true)
    expect(view.gridSpacing).toBe(180000)
    expect(view.guides?.map((g) => g.orient)).toEqual(['vert', 'horz'])
    expect(view.guides![0]!.pos).toBeCloseTo(cx / 2, -4)
    expect(view.guides![1]!.pos).toBeCloseTo(cy / 4, -4)

    const same = runTxn(reopened, { ops: [{ op: 'setViewSettings', snapToGrid: true }] })
    expect(same.applied).toBe(false)
    const flagOnly = runTxn(reopened, { ops: [{ op: 'setViewSettings', showGuides: true }] })
    expect(flagOnly.applied).toBe(false)
    const empty = runTxn(reopened, { ops: [{ op: 'setViewSettings' }] })
    expect(empty.applied).toBe(false)
    const bad = runTxn(reopened, {
      ops: [{ op: 'setViewSettings', guides: [{ orient: 'up', pos: 1 }] }],
    })
    expect(bad.applied).toBe(false)
  })

  it('touches only the presentation and view parts, and rolls back with the transaction', async () => {
    const opened = await openPptx(await createBlankPptx())
    const before = new Map(opened.archive.entries)
    runTxn(opened, { ops: [{ op: 'setViewSettings', guides: [{ orient: 'vert', pos: 0 }] }] })
    const changed = [...opened.archive.entries.keys()].filter(
      (k) => opened.archive.entries.get(k) !== before.get(k),
    )
    // a deck without view properties gets the part, its content type and its relationship
    expect(changed.sort()).toEqual([
      '[Content_Types].xml',
      'ppt/_rels/presentation.xml.rels',
      'ppt/presentation.xml',
      'ppt/viewProps.xml',
    ])

    const failing = runTxn(opened, {
      ops: [
        { op: 'setViewSettings', snapToGrid: true, gridSpacing: 99999 },
        { op: 'setViewSettings', gridSpacing: -1 },
      ],
    })
    expect(failing.applied).toBe(false)
    expect(readViewSettings(opened).gridSpacing).not.toBe(99999)
  })
})

describe('setPartGuides', () => {
  const ext = (xml: string) =>
    /<p:ext uri="\{(?:27BBF7A9|DCECCB84)[^"]*"\}?[^>]*>[\s\S]*?<\/p:ext>/.exec(xml)?.[0]

  it('writes the guides of a master and of a layout into the part, and they are there after a save', async () => {
    const opened = await openPptx(await createBlankPptx())
    const paths = [...opened.archive.entries.keys()]
    const master = paths.find((p) => /slideMasters\/[^/]+\.xml$/.test(p))!
    const layout = paths.find((p) => /slideLayouts\/[^/]+\.xml$/.test(p))!
    const before = opened.archive.readText(master)!
    const r = runTxn(opened, {
      ops: [
        { op: 'setPartGuides', part: master, guides: [{ orient: 'vert', pos: 2880 * 1587.5 }] },
        { op: 'setPartGuides', part: layout, guides: [{ orient: 'horz', pos: 2160 * 1587.5 }] },
      ],
    })
    expect(r.failures ?? []).toEqual([])
    const saved = await openPptx(await savePptx(opened))
    expect(ext(saved.archive.readText(master)!)).toBe(
      '<p:ext uri="{27BBF7A9-308A-43DC-89C8-2F10F3537804}"><p15:sldGuideLst xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main">' +
        '<p15:guide id="1" pos="2880" userDrawn="1"><p15:clr><a:srgbClr val="F26B43"/></p15:clr></p15:guide></p15:sldGuideLst></p:ext>',
    )
    expect(ext(saved.archive.readText(layout)!)).toContain(
      '<p15:guide id="1" orient="horz" pos="2160" userDrawn="1"><p15:clr><a:srgbClr val="FBAE40"/></p15:clr></p15:guide>',
    )
    expect(parsePartGuides(saved.archive.readText(layout), 'layout')).toHaveLength(1)
    // the slide's own guides are another list
    expect(readViewSettings(saved).guides).toBeNull()

    const same = runTxn(saved, {
      ops: [
        { op: 'setPartGuides', part: master, guides: [{ orient: 'vert', pos: 2880 * 1587.5 }] },
      ],
    })
    expect(same.applied).toBe(false)
    const cleared = runTxn(saved, { ops: [{ op: 'setPartGuides', part: master, guides: [] }] })
    expect(cleared.applied).toBe(true)
    expect(saved.archive.readText(master)).toBe(before)
    const wrong = runTxn(saved, {
      ops: [{ op: 'setPartGuides', part: 'ppt/slides/slide1.xml', guides: [] }],
    })
    expect(wrong.applied).toBe(false)
  })

  it('goes into the model of a part that is open, so a later edit of it keeps the guides', async () => {
    const opened = await openPptx(await createBlankPptx())
    const master = [...opened.archive.entries.keys()].find((p) =>
      /slideMasters\/[^/]+\.xml$/.test(p),
    )!
    const model = parseMasterPart(opened.archive, master)!
    const parts = new Map([[master, model]])
    const r = runTxn(opened, {
      ops: [
        { op: 'setPartGuides', part: master, guides: [{ orient: 'horz', pos: 2160 * 1587.5 }] },
      ],
      parts,
    })
    expect(r.failures ?? []).toEqual([])
    expect(patchSlideXml(model)).toBe(opened.archive.readText(master))
    expect(parsePartGuides(patchSlideXml(model), 'master')).toHaveLength(1)
  })
})
