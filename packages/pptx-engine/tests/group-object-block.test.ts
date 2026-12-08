/** Ink, an extended chart and a 3D model in a group: the member is the markup-compatibility block PowerPoint writes there. */
import { describe, it, expect } from 'vitest'
import JSZip from 'jszip'
import {
  addChart,
  addElement,
  addInk,
  addModel3d,
  canGroupElement,
  copyGroupMemberData,
  createBlankPptx,
  deleteElement,
  deleteGroupMember,
  dissolveLoneMemberGroup,
  editChartElement,
  editGroupChildTransform,
  getChartElementData,
  groupElements,
  groupMemberRows,
  markChartEditable,
  openPptx,
  pasteElements,
  pasteGroupMembers,
  reassembleSlideXml,
  savePptx,
  solidPng,
  ungroupElement,
  type ChartElement,
  type GroupElement,
  type OpenedPptx,
  type PictureElement,
  type SlideElement,
} from '../src/index'

const SLIDE = 'ppt/slides/slide1.xml'
const M = 914400
const DATA = { categories: ['A', 'B', 'C'], series: [{ name: 'East', values: [3, 2, 1] }] }
const BLOCK = /<mc:AlternateContent\b[\s\S]*?<\/mc:AlternateContent>/
const PNG = solidPng(4, 4, [200, 0, 0])

type Kind = 'ink' | 'funnel' | 'model'
const memberType = (kind: Kind) => (kind === 'funnel' ? 'chart' : 'picture')

async function deck(kind: Kind): Promise<OpenedPptx> {
  const opened = await openPptx(await createBlankPptx())
  addElement(opened.deck.slides[0]!, { kind: 'rect', offset: { x: 0, y: 0, cx: M, cy: M } })
  if (kind === 'ink') {
    addInk(opened, 0, {
      tool: 'pen',
      color: 'ff0000',
      picture: PNG,
      points: [3 * M, 2 * M, 4 * M, 3 * M, 5 * M, 2 * M],
    })
  } else if (kind === 'model') {
    addModel3d(opened, 0, {
      bytes: new Uint8Array([1, 2, 3]),
      ext: 'glb',
      offset: { x: 2 * M, y: M, cx: 4 * M, cy: 3 * M },
    })
  } else {
    addChart(opened, 0, {
      kind: 'funnel',
      ...DATA,
      offset: { x: 2 * M, y: M, cx: 4 * M, cy: 3 * M },
    })
  }
  return openPptx(await savePptx(opened))
}

const els = (opened: OpenedPptx) => opened.deck.slides[0]!.elements
const isBlock = (e: SlideElement) =>
  e.type === 'chart' || (e.type === 'picture' && (!!e.ink || !!e.model3d))
const top = (opened: OpenedPptx) => els(opened).find((e) => e.type === 'group') as GroupElement
const member = (opened: OpenedPptx) => top(opened).children.find(isBlock)!
const blockOf = (xml: string) => BLOCK.exec(xml)![0]
const parts = (opened: OpenedPptx) =>
  [...opened.archive.entries.keys()].filter((p) => /\/(charts|ink|media|model3d)\//.test(p)).sort()
const frames = (xml: string) =>
  [...xml.matchAll(/<(a|p|p14):xfrm\b[^>]*>(.*?)<\/\1:xfrm>/g)].map((m) => `${m[1]} ${m[2]}`)

function grouped(opened: OpenedPptx): GroupElement {
  const rect = els(opened).find((e) => e.type === 'shape')!
  const block = els(opened).find(isBlock)!
  expect(groupElements(opened, 0, [rect.id, block.id])).not.toBeNull()
  return top(opened)
}

for (const kind of ['ink', 'funnel', 'model'] as const) {
  describe(`${kind} grouped with a shape`, () => {
    it('is written inside the group as the block it was, and comes back out as it', async () => {
      const opened = await deck(kind)
      const before = blockOf(els(opened).find(isBlock)!.anchor.originalXml)
      const partsBefore = parts(opened)
      expect(canGroupElement(els(opened).find(isBlock)!)).toBe(true)
      const grp = grouped(opened)
      expect(grp.children.map((c) => c.type)).toEqual(['shape', memberType(kind)])
      expect(grp.anchor.originalXml).toContain(before)

      const again = await openPptx(await savePptx(opened))
      const xml = again.archive.readText(SLIDE)!
      expect(xml).toMatch(/<p:grpSp>[\s\S]*<mc:AlternateContent\b[\s\S]*<\/p:grpSp>/)
      expect(blockOf(xml)).toBe(before)
      expect(reassembleSlideXml(again.deck.slides[0]!)).toBe(xml)
      expect(top(again).children.map(isBlock)).toEqual([false, true])
      expect(member(again).transform).toEqual(member(opened).transform)
      expect(parts(again)).toEqual(partsBefore)

      expect(ungroupElement(again, 0, top(again).id)).not.toBeNull()
      expect(els(again).map((e) => e.type)).toEqual(['shape', memberType(kind)])
      expect(els(again).find(isBlock)!.anchor.originalXml).toBe(before)
      const flat = await openPptx(await savePptx(again))
      expect(blockOf(flat.archive.readText(SLIDE)!)).toBe(before)
      expect(parts(flat)).toEqual(partsBefore)
    })

    it('moves with every frame it holds, and the group is drawn around it again', async () => {
      const opened = await deck(kind)
      const grp = grouped(opened)
      const m = member(opened)
      const was = frames(blockOf(grp.anchor.originalXml))
      const o = m.transform.offset
      expect(
        editGroupChildTransform(opened.deck.slides[0]!, grp.id, m.id, { ...o, x: o.x + M }, 0),
      ).toBe(true)
      const now = frames(blockOf(grp.anchor.originalXml))
      expect(now).toHaveLength(was.length)
      const x = (f: string) => Number(/<a:off x="(-?\d+)"/.exec(f)![1])
      // the model's own am3d:spPr box stays at 0,0
      expect(now.map((f, i) => x(f) - x(was[i]!))).toEqual(
        kind === 'model' ? [M, 0, M] : was.map(() => M),
      )
      expect(grp.transform.offset.cx).toBe(o.x + M + o.cx - (kind === 'ink' ? inkOf(m).pad.x : 0))
      const again = await openPptx(await savePptx(opened))
      expect(member(again).transform.offset).toEqual({ ...o, x: o.x + M })
    })

    it('is listed, copied out with its parts and removed with them', async () => {
      const opened = await deck(kind)
      const grp = grouped(opened)
      const rows = groupMemberRows(grp.anchor.originalXml)
      expect(rows.map((r) => r.kind)).toEqual(['shape', kind === 'ink' ? 'picture' : 'frame'])
      expect(rows[1]!.nvId).toBe(member(opened).nvId)
      const reads = (e: SlideElement) =>
        e.type === 'chart' ? e.chart.series[0]!.values.length : isBlock(e) ? 3 : 0

      const item = copyGroupMemberData(opened, opened.deck.slides[0]!, grp.id, member(opened).id)!
      const { member: _in, ...topLevel } = item
      expect(pasteElements(opened, 0, [topLevel], { dx: M / 4, dy: M / 4 })).not.toBeNull()
      const landed = els(opened).filter(isBlock)
      expect(landed.map(reads)).toEqual([3])
      expect(landed[0]!.transform.offset.x).toBe(member(opened).transform.offset.x + M / 4)
      const inside = pasteGroupMembers(opened, 0, top(opened).id, [item], { dx: M / 4, dy: 0 })!
      expect(inside.elementIds).toHaveLength(1)
      const twins = top(opened).children.filter(isBlock)
      expect(twins.map(reads)).toEqual([3, 3])
      expect(twins[1]!.transform.offset.x - twins[0]!.transform.offset.x).toBe(M / 4)
      expect(new Set(twins.map((t) => t.nvId)).size).toBe(2)

      const saved = await openPptx(await savePptx(opened))
      const slide = () => saved.deck.slides[0]!
      expect(top(saved).children.filter(isBlock).map(reads)).toEqual([3, 3])
      for (const m of top(saved).children.filter(isBlock))
        expect(deleteGroupMember(saved, slide(), top(saved).id, m.id)).toBe(true)
      expect(top(saved).children.map((c) => c.type)).toEqual(['shape'])
      expect(dissolveLoneMemberGroup(saved, 0, top(saved).id)).not.toBeNull()
      expect(deleteElement(saved, slide(), els(saved).find(isBlock)!.id)).toBe(true)
      const after = await openPptx(await savePptx(saved))
      expect(els(after).map((e) => e.type)).toEqual(['shape'])
      expect(parts(after)).toEqual([])
    })

    it('stays, byte for byte, when the shape beside it is deleted and the group dissolves', async () => {
      const opened = await deck(kind)
      const before = blockOf(els(opened).find(isBlock)!.anchor.originalXml)
      const grp = grouped(opened)
      const rect = grp.children.find((c) => c.type === 'shape')!
      expect(deleteGroupMember(opened, opened.deck.slides[0]!, grp.id, rect.id)).toBe(true)
      expect(dissolveLoneMemberGroup(opened, 0, grp.id)).not.toBeNull()
      expect(els(opened).map(isBlock)).toEqual([true])
      expect(els(opened)[0]!.anchor.originalXml).toBe(before)
    })
  })
}

/** The group as another application writes it: scaled, and the fallback picture in a box of its own. */
async function foreign(kind: Kind): Promise<OpenedPptx> {
  const opened = await deck(kind)
  const zip = await JSZip.loadAsync(await savePptx(opened))
  const xml = await zip.file(SLIDE)!.async('string')
  const from = xml.indexOf('<p:sp>')
  const to = xml.lastIndexOf('</p:spTree>')
  const block =
    kind === 'ink'
      ? blockOf(xml).replace(
          /(<mc:Fallback>[\s\S]*?)<a:xfrm>[\s\S]*?<\/a:xfrm>/,
          `$1<a:xfrm><a:off x="${3 * M - 9}" y="${2 * M - 9}"/><a:ext cx="${2 * M + 18}" cy="${M + 18}"/></a:xfrm>`,
        )
      : blockOf(xml)
  const group =
    '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="90" name="Group 1"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    `<p:grpSpPr><a:xfrm><a:off x="${M}" y="${M}"/><a:ext cx="${3 * M}" cy="${2 * M}"/>` +
    `<a:chOff x="0" y="0"/><a:chExt cx="${6 * M}" cy="${4 * M}"/></a:xfrm></p:grpSpPr>` +
    xml.slice(from, to).replace(BLOCK, () => block) +
    '</p:grpSp>'
  zip.file(SLIDE, xml.slice(0, from) + group + xml.slice(to))
  return openPptx(await zip.generateAsync({ type: 'uint8array' }))
}

const inkOf = (el: SlideElement) => (el as PictureElement).ink!

describe('a group read from a file', () => {
  it('holds ink as a member where its strokes are, and saves the block as it was', async () => {
    const opened = await foreign('ink')
    const source = opened.archive.readText(SLIDE)!
    expect(top(opened).children.map(isBlock)).toEqual([false, true])
    const m = member(opened)
    expect(inkOf(m).frame).toEqual({ x: 3 * M, y: 2 * M, cx: 2 * M + 360, cy: M + 360 })
    expect((await openPptx(await savePptx(opened))).archive.readText(SLIDE)).toBe(source)

    // out of a group at half size: both frames are carried to the slide
    expect(ungroupElement(opened, 0, top(opened).id)).not.toBeNull()
    const lifted = els(opened).find(isBlock)!
    const half = (v: number) => Math.round(v / 2) + M
    expect(lifted.transform.offset.x).toBe(half(m.transform.offset.x))
    const [choice, fallback] = frames(lifted.anchor.originalXml)
    expect(fallback).toContain(`<a:off x="${lifted.transform.offset.x}"`)
    expect(choice).toMatch(/^p14 <a:off x="\d+" y="\d+"\/><a:ext cx="\d+" cy="\d+"\/>$/)
    expect(Number(/cx="(\d+)"/.exec(choice!)![1])).toBeLessThan(M + 400)
  })

  it('holds an extended chart as a chart member', async () => {
    const opened = await foreign('funnel')
    const source = opened.archive.readText(SLIDE)!
    const m = member(opened) as ChartElement
    expect(m.chart.series[0]!.values).toEqual(DATA.series[0]!.values)
    expect(m.transform.offset).toEqual({ x: 2 * M, y: M, cx: 4 * M, cy: 3 * M })
    expect((await openPptx(await savePptx(opened))).archive.readText(SLIDE)).toBe(source)
    expect(ungroupElement(opened, 0, top(opened).id)).not.toBeNull()
    const lifted = els(opened).find(isBlock)!
    expect(lifted.type).toBe('chart')
    expect(lifted.transform.offset).toEqual({ x: 2 * M, y: 1.5 * M, cx: 2 * M, cy: 1.5 * M })
  })
})

describe('an ink member turned in its group', () => {
  it('has the angle on the content part PowerPoint shows, and reads back turned', async () => {
    const opened = await deck('ink')
    const grp = grouped(opened)
    const m = member(opened)
    expect(
      editGroupChildTransform(opened.deck.slides[0]!, grp.id, m.id, m.transform.offset, 30),
    ).toBe(true)
    const block = blockOf(grp.anchor.originalXml)
    expect(block).toContain('<p14:xfrm rot="1800000">')
    expect(block).toMatch(/<a:xfrm rot="1800000">/)
    const again = await openPptx(await savePptx(opened))
    expect(member(again).transform.rot).toBe(1800000)
    expect(member(again).transform.offset).toEqual(m.transform.offset)

    expect(
      editGroupChildTransform(
        again.deck.slides[0]!,
        top(again).id,
        member(again).id,
        m.transform.offset,
        0,
      ),
    ).toBe(true)
    expect(blockOf(top(again).anchor.originalXml)).toContain('<p14:xfrm><a:off')
  })
})

describe('a chart inside a group', () => {
  async function chartDeck(): Promise<OpenedPptx> {
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    for (const x of [0, M]) addElement(slide, { kind: 'rect', offset: { x, y: 0, cx: M, cy: M } })
    addChart(opened, 0, { kind: 'bar', ...DATA, offset: { x: 2 * M, y: M, cx: 4 * M, cy: 3 * M } })
    const [a, b] = els(opened).filter((e) => e.type === 'shape')
    const chart = els(opened).find((e) => e.type === 'chart')!
    expect(groupElements(opened, 0, [b!.id, chart.id])).not.toBeNull()
    void a
    // as a chart from another application: not yet marked as one this app rebuilds
    const zip = await JSZip.loadAsync(await savePptx(opened))
    const xml = await zip.file(SLIDE)!.async('string')
    zip.file(SLIDE, xml.replace(' descr="aislides-chart"', ''))
    return openPptx(await zip.generateAsync({ type: 'uint8array' }))
  }

  it('is edited where it is: the chart part changes, the group does not', async () => {
    const opened = await chartDeck()
    const slide = opened.deck.slides[0]!
    const grp = top(opened)
    const chart = grp.children.find((c) => c.type === 'chart') as ChartElement
    const groupXml = grp.anchor.originalXml
    const source = opened.archive.readText(SLIDE)!
    const path = parts(opened).find((p) => /charts\/chart\d+\.xml$/.test(p))!
    const before = opened.archive.readText(path)!

    expect(getChartElementData(slide, chart.id, opened)).toBeNull()
    expect(getChartElementData(slide, chart.id, opened, grp.id)!.series).toEqual(DATA.series)
    expect(editChartElement(opened, 0, chart.id, { title: 'Sales' }, grp.id)).toBe(false)
    expect(markChartEditable(slide, chart.id)).toBe(false)
    expect(markChartEditable(slide, chart.id, grp.id)).toBe(true)
    expect(editChartElement(opened, 0, chart.id, { title: 'Sales' })).toBe(false)
    expect(
      editChartElement(opened, 0, chart.id, { title: 'Sales', legendPos: 'none' }, grp.id),
    ).toBe(true)
    // the mark is on the chart's own name, nothing else of the group moved
    expect(grp.anchor.originalXml).toBe(
      groupXml.replace(/(<p:cNvPr id="\d+" name="Chart[^"]*")/, '$1 descr="aislides-chart"'),
    )
    const after = opened.archive.readText(path)!
    expect(after).not.toBe(before)
    expect(after).toContain('Sales')

    const again = await openPptx(await savePptx(opened))
    const member = top(again).children.find((c) => c.type === 'chart') as ChartElement
    expect(member.chart.title).toBe('Sales')
    expect(member.chart.legendPos).toBeUndefined()
    expect(again.archive.readText(SLIDE)!.replace(' descr="aislides-chart"', '')).toBe(source)
    expect(parts(again)).toEqual(parts(opened))
  })
})
