import { describe, expect, it } from 'vitest'
import {
  createBlankPptx,
  openPptx,
  savePptx,
  type GroupElement,
  type OpenedPptx,
  type PassthroughElement,
  type TextElement,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import '../src/ops/index'

const M = 1_000_000
const BOX = { x: M, y: 2 * M, cx: 6 * M, cy: 3 * M }
const ITEMS = [{ text: 'One', children: [{ text: 'A' }] }, 'Two', 'Three']

const frame = (opened: OpenedPptx) =>
  opened.deck.slides[0]!.elements.find(
    (e) => e.type === 'passthrough' && e.kind === 'smartart',
  ) as PassthroughElement

async function deck(layout = 'process'): Promise<OpenedPptx> {
  const opened = await openPptx(await createBlankPptx())
  const r = runTxn(opened, {
    ops: [
      { op: 'addSmartArt', target: { slide: 0 }, layout, items: ITEMS, offset: BOX, real: true },
    ],
  })
  expect(r.failures ?? []).toEqual([])
  return opened
}

const dataOf = (opened: OpenedPptx) => opened.archive.readText('ppt/diagrams/data1.xml')!

const run = (opened: OpenedPptx, op: Record<string, unknown>) =>
  runTxn(opened, { ops: [{ target: { slide: 0, el: frame(opened).id }, ...op } as never] })

describe('the SmartArt Design ops', () => {
  it('editSmartArtNode acts on one item and says where it is afterwards', async () => {
    const opened = await deck()
    const added = run(opened, {
      op: 'editSmartArtNode',
      action: 'addAfter',
      node: [0],
      text: 'New',
    })
    expect(added.failures ?? []).toEqual([])
    expect(added.records![0]!.after).toEqual({ elementId: frame(opened).id, node: [1] })
    expect(run(opened, { op: 'editSmartArtNode', action: 'demote', node: [1] }).applied).toBe(true)
    expect(
      run(opened, { op: 'editSmartArtNode', action: 'moveBefore', node: [0, 1] }).applied,
    ).toBe(true)
    expect(
      run(opened, { op: 'editSmartArtNode', action: 'setText', node: [1], text: 'Second' }).applied,
    ).toBe(true)
    expect(run(opened, { op: 'editSmartArtNode', action: 'delete', node: [2] }).applied).toBe(true)
    // an item named by its point is found wherever it is by then
    const second = frame(opened).diagram!.ids![3]!
    expect(frame(opened).diagram!.ids).toHaveLength(4)
    expect(run(opened, { op: 'editSmartArtNode', action: 'moveBefore', node: [1] }).applied).toBe(
      true,
    )
    const byId = run(opened, {
      op: 'editSmartArtNode',
      action: 'setText',
      id: second,
      text: 'Moved',
    })
    expect(byId.records![0]!.after).toMatchObject({ node: [0] })
    expect(run(opened, { op: 'editSmartArtNode', action: 'moveAfter', node: [0] }).applied).toBe(
      true,
    )
    const gone = run(opened, { op: 'editSmartArtNode', action: 'setText', id: '{NOPE}', text: 'x' })
    expect(gone.failures?.[0]?.error).toContain('has no item with "id"')
    expect(frame(opened).diagram?.items).toEqual([
      { text: 'One', children: [{ text: 'New' }, { text: 'A' }] },
      { text: 'Moved' },
    ])
  })

  it('editSmartArtNode refuses what does not apply, and says how to address an item', async () => {
    const opened = await deck()
    const data = opened.archive.readText('ppt/diagrams/data1.xml')
    const refused = (op: Record<string, unknown>) =>
      run(opened, { op: 'editSmartArtNode', ...op }).failures?.[0]?.error ?? ''
    expect(refused({ action: 'promote', node: [0] })).toContain('does not apply')
    expect(refused({ action: 'moveBefore', node: [0] })).toContain('does not apply')
    expect(refused({ action: 'addAfter', node: [5] })).toContain('3 top-level item(s)')
    expect(refused({ action: 'addAfter', node: 1 })).toContain('"node"')
    expect(refused({ action: 'turn', node: [0] })).toContain('"action"')
    expect(refused({ action: 'setText', node: [0] })).toContain('needs "text"')
    expect(opened.archive.readText('ppt/diagrams/data1.xml')).toBe(data)
    const box = runTxn(opened, {
      ops: [
        {
          op: 'addElement',
          target: { slide: 0 },
          kind: 'rect',
          offset: { x: 0, y: 0, cx: M, cy: M },
        },
      ],
    }).records![0]!.created![0]!
    const notOne = runTxn(opened, {
      ops: [{ op: 'resetSmartArt', target: { slide: 0, el: box } }],
    })
    expect(notOne.failures?.[0]?.error).toContain('is not a diagram')
  })

  it('setFill, setStroke and setFont with "node" reach that item alone', async () => {
    const opened = await deck()
    expect(run(opened, { op: 'setFill', fill: '#FF0000', node: [1] }).failures ?? []).toEqual([])
    expect(
      run(opened, { op: 'setStroke', stroke: { color: '#00FF00', widthEmu: 12700 }, node: [1] })
        .failures ?? [],
    ).toEqual([])
    expect(run(opened, { op: 'setFont', font: { bold: true }, node: [0, 0] }).applied).toBe(true)
    const drawn = frame(opened).diagram!.drawn
    expect(drawn.match(/<a:srgbClr val="FF0000"\/>/g)).toHaveLength(1)
    expect(drawn.match(/<a:srgbClr val="00FF00"\/>/g)).toHaveLength(1)
    expect(drawn.match(/ b="1"/g)).toHaveLength(1)
    expect(opened.archive.readText('ppt/diagrams/colors1.xml')).not.toContain('FF0000')
    expect(
      run(opened, { op: 'setFill', fill: '#FF0000', node: [0, 0] }).failures?.[0]?.error,
    ).toContain('no shape of its own')
    expect(
      run(opened, { op: 'setFill', fill: '#FF0000', node: 'x' }).failures?.[0]?.error,
    ).toContain('"node"')
  })

  it('setSmartArtLayout, setSmartArtColors and resetSmartArt keep the items', async () => {
    const opened = await deck()
    const items = frame(opened).diagram!.items
    const laid = run(opened, { op: 'setSmartArtLayout', layout: 'cycle' })
    expect(laid.failures ?? []).toEqual([])
    expect(laid.records![0]!.before).toEqual({ layout: 'basicProcess' })
    expect(frame(opened).diagram!.layout).toBe('basicCycle')
    expect(
      run(opened, { op: 'setSmartArtLayout', layout: 'cycle' }).failures?.[0]?.error,
    ).toContain('already has this layout')
    expect(
      run(opened, { op: 'setSmartArtLayout', layout: 'spiral' }).failures?.[0]?.error,
    ).toContain('needs "layout"')
    expect(run(opened, { op: 'setSmartArtColors', accent: 4 }).applied).toBe(true)
    expect(frame(opened).diagram!.drawn).toContain('val="accent4"')
    expect(run(opened, { op: 'setSmartArtColors', accent: 9 }).failures?.[0]?.error).toContain(
      '1 to 6',
    )
    expect(run(opened, { op: 'resetSmartArt' }).failures?.[0]?.error).toContain('no formatting')
    run(opened, { op: 'setFont', font: { italic: true } })
    expect(run(opened, { op: 'resetSmartArt' }).applied).toBe(true)
    expect(frame(opened).diagram!.drawn).not.toContain(' i="1"')
    expect(frame(opened).diagram!.items).toEqual(items)
  })

  it('convertSmartArt leaves a group or a text box and no diagram part, and undoing a failed batch leaves the diagram', async () => {
    const opened = await deck('list')
    const failed = runTxn(opened, {
      ops: [
        { op: 'convertSmartArt', target: { slide: 0, el: frame(opened).id }, to: 'shapes' },
        { op: 'deleteElement', target: { slide: 0, el: 'nope' } },
      ],
    })
    expect(failed.applied).toBeFalsy()
    expect(frame(opened)?.diagram?.layout).toBe('verticalBulletList')
    const shapes = run(opened, { op: 'convertSmartArt', to: 'shapes' })
    expect(shapes.failures ?? []).toEqual([])
    const group = opened.deck.slides[0]!.elements.find(
      (e) => e.id === shapes.records![0]!.created![0],
    ) as GroupElement
    expect(group.type).toBe('group')
    const again = await openPptx(await savePptx(opened))
    expect([...again.archive.entries.keys()].filter((p) => p.includes('diagrams'))).toEqual([])

    const second = await deck()
    expect(run(second, { op: 'convertSmartArt', to: 'pdf' }).failures?.length).toBe(1)
    const text = run(second, { op: 'convertSmartArt', to: 'text' })
    const box = second.deck.slides[0]!.elements.find(
      (e) => e.id === text.records![0]!.created![0],
    ) as TextElement
    expect(box.text!.paragraphs.map((p) => p.runs.map((r) => r.text).join(''))).toEqual([
      'One',
      'A',
      'Two',
      'Three',
    ])
  })

  it('setSmartArtDirection turns a layout that differs by direction, and is kept by the others', async () => {
    const opened = await deck()
    const first = () => /<a:off x="(\d+)"/.exec(frame(opened).diagram!.drawn)![1]
    const left = first()
    expect(run(opened, { op: 'setSmartArtDirection', rtl: true }).failures ?? []).toEqual([])
    expect(frame(opened).diagram!.rtl).toBe(true)
    expect(Number(first())).toBeGreaterThan(Number(left))
    expect(run(opened, { op: 'setSmartArtDirection', rtl: true }).failures?.[0]?.error).toContain(
      'already runs that way',
    )
    expect(run(opened, { op: 'setSmartArtDirection', rtl: 'yes' }).failures?.[0]?.error).toContain(
      'needs "rtl"',
    )
    expect(run(opened, { op: 'setSmartArtDirection', rtl: false }).applied).toBe(true)
    expect(first()).toBe(left)
    // as PowerPoint: a list keeps the direction and is drawn as it was
    const list = await deck('list')
    const drawn = frame(list).diagram!.drawn
    expect(run(list, { op: 'setSmartArtDirection', rtl: true }).failures ?? []).toEqual([])
    expect(dataOf(list)).toContain('<dgm:dir val="rev"/>')
    expect(frame(list).diagram!.rtl).toBe(true)
    expect(frame(list).diagram!.drawn).toBe(drawn)
  })

  it('setSmartArtBranch sets how the items under one box of an Organization Chart hang', async () => {
    const chart = await deck('hierarchy')
    const xs = () =>
      [
        ...frame(chart).diagram!.drawn.matchAll(
          /<a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="\d+" cy="\d+"\/><\/a:xfrm><a:prstGeom prst="rect"/g,
        ),
      ].map((m) => [Number(m[1]), Number(m[2])])
    run(chart, { op: 'editSmartArtNode', action: 'addBelow', node: [0], text: 'B' })
    const row = xs()
    // One over A and B, side by side
    expect(row[1]![1]).toBe(row[2]![1])
    const hung = run(chart, { op: 'setSmartArtBranch', node: [0], branch: 'rightHanging' })
    expect(hung.failures ?? []).toEqual([])
    expect(hung.records![0]!.after).toEqual({ elementId: frame(chart).id, node: [0] })
    expect(dataOf(chart)).toContain('<dgm:presLayoutVars><dgm:hierBranch val="r"/>')
    const stacked = xs()
    expect(stacked[1]![0]).toBe(stacked[2]![0])
    expect(stacked[2]![1]).toBeGreaterThan(stacked[1]![1])
    expect(
      run(chart, { op: 'setSmartArtBranch', node: [0], branch: 'rightHanging' }).failures?.[0]
        ?.error,
    ).toContain('already laid out')
    expect(
      run(chart, { op: 'setSmartArtBranch', node: [0], branch: 'hang' }).failures?.[0]?.error,
    ).toContain('standard / both / leftHanging / rightHanging')
    expect(
      run(chart, { op: 'setSmartArtBranch', node: [7], branch: 'both' }).failures?.[0]?.error,
    ).toContain('needs "node"')
    expect(run(chart, { op: 'setSmartArtBranch', node: [0], branch: 'standard' }).applied).toBe(
      true,
    )
    expect(dataOf(chart)).toContain('<dgm:presLayoutVars><dgm:hierBranch/>')
    expect(xs()).toEqual(row)
    const other = await deck()
    expect(
      run(other, { op: 'setSmartArtBranch', node: [0], branch: 'both' }).failures?.[0]?.error,
    ).toContain('Organization Chart')
  })

  it('addAssistant is for an Organization Chart', async () => {
    const chart = await deck('hierarchy')
    const added = run(chart, {
      op: 'editSmartArtNode',
      action: 'addAssistant',
      node: [0],
      text: 'Aide',
    })
    expect(added.failures ?? []).toEqual([])
    expect(dataOf(chart)).toContain('type="asst"')
    // from the assistant, the op adds an assistant under it, and a shape after it is an assistant
    const aide = (added.records![0]!.after as { node: number[] }).node
    expect(aide).toEqual([0, 1])
    const second = run(chart, { op: 'editSmartArtNode', action: 'addAssistant', node: aide })
    expect((second.records![0]!.after as { node: number[] }).node).toEqual([0, 1, 0])
    const third = run(chart, { op: 'editSmartArtNode', action: 'addAfter', node: aide })
    expect((third.records![0]!.after as { node: number[] }).node).toEqual([0, 2])
    expect(frame(chart).diagram!.items[0]!.children).toHaveLength(3)
    expect(dataOf(chart).match(/type="asst"/g)).toHaveLength(3)
    const other = await deck()
    expect(
      run(other, { op: 'editSmartArtNode', action: 'addAssistant', node: [0] }).failures?.[0]
        ?.error,
    ).toContain('Organization Chart')
  })
})

describe('setSmartArtPicture', () => {
  // a 1x1 PNG
  const PNG =
    'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='

  it('puts a picture in an item, keeps it through an edit, and takes it out', async () => {
    const opened = await deck('continuousPictureList')
    const set = run(opened, { op: 'setSmartArtPicture', node: [1], bytes: PNG })
    expect(set.failures ?? []).toEqual([])
    expect(set.records![0]!.after).toEqual({ elementId: frame(opened).id })
    expect(frame(opened).diagram?.slots?.map((s) => s.filled)).toEqual([false, true, false])
    expect(run(opened, { op: 'editSmartArtNode', action: 'moveBefore', node: [1] }).applied).toBe(
      true,
    )
    expect(frame(opened).diagram?.slots?.map((s) => s.filled)).toEqual([true, false, false])
    const again = await openPptx(await savePptx(opened))
    expect(frame(again).diagram?.slots?.map((s) => s.filled)).toEqual([true, false, false])
    expect(run(again, { op: 'setSmartArtPicture', node: [0], remove: true }).applied).toBe(true)
    expect(frame(again).diagram?.slots?.some((s) => s.filled)).toBe(false)
    const none = run(again, { op: 'setSmartArtPicture', node: [0], remove: true })
    expect(none.applied).toBe(false)
    expect(none.failures![0]!.error).toMatch(/has no picture to take out/)
  })

  it('names the place: an item for the lists, none for Radial List; refuses the rest by name', async () => {
    const radial = await deck('radialList')
    expect(run(radial, { op: 'setSmartArtPicture', bytes: PNG }).applied).toBe(true)
    expect(frame(radial).diagram?.slots).toMatchObject([{ filled: true }])
    const item = run(radial, { op: 'setSmartArtPicture', node: [0], bytes: PNG })
    expect(item.applied).toBe(false)
    expect(item.failures![0]!.error).toMatch(/no place for a picture in item \[0\]/)

    const list = await deck('verticalPictureAccentList')
    for (const [op, error] of [
      [{ bytes: PNG }, /no place for a picture of its own; name an item with "node"/],
      [{ node: [0, 0], bytes: PNG }, /no place for a picture in item \[0, 0\]/],
      [{ node: [0] }, /needs "bytes"|bytes/],
      [{ node: [0], bytes: 'AAAA', ext: 'exe' }, /not one this app embeds/],
    ] as const) {
      const r = run(list, { op: 'setSmartArtPicture', ...op })
      expect(r.applied, JSON.stringify(op).slice(0, 40)).toBe(false)
      expect(r.failures![0]!.error).toMatch(error)
    }
    expect(frame(list).diagram?.slots?.some((s) => s.filled)).toBe(false)
    const plain = await deck('process')
    const r = run(plain, { op: 'setSmartArtPicture', node: [0], bytes: PNG })
    expect(r.failures![0]!.error).toMatch(/no place for a picture/)
  })

  it('setSmartArtColors recolours the pictures with the diagram, alone or with a choice', async () => {
    const opened = await deck('continuousPictureList')
    const none = run(opened, { op: 'setSmartArtColors', recolorPictures: true })
    expect(none.failures![0]!.error).toMatch(/no picture to recolour/)
    run(opened, { op: 'setSmartArtPicture', node: [1], bytes: PNG })
    expect(
      run(opened, { op: 'setSmartArtColors', recolorPictures: 'yes' }).failures![0]!.error,
    ).toMatch(/"recolorPictures" is true or false/)
    const on = run(opened, { op: 'setSmartArtColors', accent: 2, recolorPictures: true })
    expect(on.failures ?? []).toEqual([])
    expect(frame(opened).diagram).toMatchObject({ colors: 'accent2', recolor: true })
    expect(dataOf(opened)).toContain('<a:duotone><a:schemeClr val="accent2">')
    expect(
      run(opened, { op: 'setSmartArtColors', recolorPictures: true }).failures![0]!.error,
    ).toMatch(/that way already/)
    // text typed into an item leaves the pictures as they are
    run(opened, { op: 'editSmartArtNode', action: 'setText', node: [0], text: 'First\nline' })
    expect(dataOf(opened)).toContain('<a:duotone><a:schemeClr val="accent2">')
    expect(run(opened, { op: 'setSmartArtColors', recolorPictures: false }).applied).toBe(true)
    expect(frame(opened).diagram?.recolor).toBeUndefined()
    expect(dataOf(opened)).not.toContain('duotone')
    expect(dataOf(opened)).not.toContain('recolorImg')
  })

  it('setSmartArtColors takes any choice of the gallery by name, and setSmartArtStyle any style', async () => {
    const opened = await deck()
    expect(run(opened, { op: 'setSmartArtColors', colors: 'colorful' }).failures ?? []).toEqual([])
    expect(frame(opened).diagram!.colors).toBe('colorful')
    expect(
      run(opened, { op: 'setSmartArtColors', colors: 'colorful' }).failures?.[0]?.error,
    ).toContain('already has these colours')
    expect(
      run(opened, { op: 'setSmartArtColors', colors: 'rainbow' }).failures?.[0]?.error,
    ).toContain('needs "colors"')
    expect(run(opened, { op: 'setSmartArtColors', accent: 2 }).applied).toBe(true)
    expect(frame(opened).diagram!.colors).toBe('accent2')
    expect(run(opened, { op: 'setSmartArtStyle', style: 'moderate' }).failures ?? []).toEqual([])
    expect(frame(opened).diagram!.style).toBe('moderate')
    expect(
      run(opened, { op: 'setSmartArtStyle', style: 'moderate' }).failures?.[0]?.error,
    ).toContain('already has this style')
    expect(run(opened, { op: 'setSmartArtStyle', style: 'shiny' }).failures?.[0]?.error).toContain(
      'needs "style"',
    )
  })
})
