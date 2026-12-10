/** Group takes a chart or an embedded object with a shape; the member keeps its part through every member operation. */
import { describe, it, expect } from 'vitest'
import JSZip from 'jszip'
import {
  addChart,
  addElement,
  addOleObject,
  addTable,
  canGroupElement,
  copyGroupMemberData,
  createBlankPptx,
  deleteGroupMember,
  dissolveLoneMemberGroup,
  editGroupChildTransform,
  groupElements,
  openPptx,
  pasteElements,
  pasteGroupMembers,
  readOlePackage,
  savePptx,
  solidPng,
  ungroupElement,
  type ChartElement,
  type GroupElement,
  type OpenedPptx,
  type SlideElement,
} from '../src/index'

const SLIDE = 'ppt/slides/slide1.xml'
const M = 914400
const DATA = {
  categories: ['A', 'B', 'C'],
  series: [{ name: 'East', values: [1, 2, 3] }],
}
const FILE = new Uint8Array([0x50, 0x4b, 3, 4, 1, 2, 3])
const FRAME = /<p:graphicFrame>[\s\S]*?<\/p:graphicFrame>/

type Kind = 'chart' | 'object'

/** A saved and reopened deck with a rectangle and a chart or an embedded object. */
async function deck(kind: Kind): Promise<OpenedPptx> {
  const opened = await openPptx(await createBlankPptx())
  addElement(opened.deck.slides[0]!, {
    kind: 'rect',
    offset: { x: 0, y: 0, cx: M, cy: M },
  })
  if (kind === 'chart') {
    addChart(opened, 0, { kind: 'bar', ...DATA, offset: { x: 2 * M, y: M, cx: 4 * M, cy: 3 * M } })
  } else {
    addOleObject(opened, 0, {
      bytes: FILE,
      ext: 'docx',
      icon: solidPng(8, 4, [10, 20, 30]),
      offset: { x: 2 * M, y: M, cx: 2 * M, cy: M },
    })
  }
  return openPptx(await savePptx(opened))
}

const els = (opened: OpenedPptx) => opened.deck.slides[0]!.elements
const isFrame = (kind: Kind) => (e: SlideElement) =>
  kind === 'chart' ? e.type === 'chart' : e.type === 'passthrough' && e.kind === 'ole'
const frameOf = (opened: OpenedPptx, kind: Kind) => els(opened).find(isFrame(kind))!
const top = (opened: OpenedPptx) => els(opened).find((e) => e.type === 'group') as GroupElement
const memberOf = (opened: OpenedPptx, kind: Kind) => top(opened).children.find(isFrame(kind))!
const frameXml = (xml: string) => FRAME.exec(xml)![0]
const partNames = (opened: OpenedPptx) =>
  [...opened.archive.entries.keys()].filter((p) => /\/(charts|embeddings)\//.test(p)).sort()
const partBytes = async (saved: Uint8Array) => {
  const zip = await JSZip.loadAsync(saved)
  const out: Record<string, string> = {}
  for (const name of Object.keys(zip.files).sort()) {
    if (!zip.files[name]!.dir && /\/(charts|embeddings)\/|slide1\.xml\.rels$/.test(name))
      out[name] = await zip.file(name)!.async('base64')
  }
  return out
}

function grouped(opened: OpenedPptx, kind: Kind): GroupElement {
  const rect = els(opened).find((e) => e.type === 'shape')!
  const r = groupElements(opened, 0, [rect.id, frameOf(opened, kind).id])
  expect(r).not.toBeNull()
  return top(opened)
}

describe.each<Kind>(['chart', 'object'])('Group with a %s and a shape', (kind) => {
  it('makes a group whose member keeps its bytes, its relationships and its parts over a save', async () => {
    const opened = await deck(kind)
    const before = await partBytes(await savePptx(opened))
    const own = frameXml(frameOf(opened, kind).anchor.originalXml)
    const grp = grouped(opened, kind)
    expect(grp.children.map((c) => c.type)).toEqual([
      'shape',
      kind === 'chart' ? 'chart' : 'passthrough',
    ])
    expect(frameXml(grp.anchor.originalXml)).toBe(own)

    const saved = await savePptx(opened)
    expect(await partBytes(saved)).toEqual(before)
    const again = await openPptx(saved)
    expect(frameXml(top(again).anchor.originalXml)).toBe(own)
    const member = memberOf(again, kind)
    if (kind === 'chart') {
      expect((member as ChartElement).chart.series.map((s) => s.values)).toEqual([[1, 2, 3]])
    } else {
      expect(readOlePackage(again, again.deck.slides[0]!, member)?.bytes).toEqual(FILE)
    }
  })

  it('ungrouped after a save and a reopen it is the same top-level object', async () => {
    const opened = await deck(kind)
    const own = frameOf(opened, kind)
    const { transform } = own
    const xml = frameXml(own.anchor.originalXml)
    const before = await partBytes(await savePptx(opened))
    grouped(opened, kind)
    const again = await openPptx(await savePptx(opened))
    expect(ungroupElement(again, 0, top(again).id)).not.toBeNull()
    expect(els(again).some((e) => e.type === 'group')).toBe(false)
    const back = frameOf(again, kind)
    expect(back.transform).toEqual(transform)
    expect(frameXml(back.anchor.originalXml)).toBe(xml)
    expect(await partBytes(await savePptx(again))).toEqual(before)
    if (kind === 'chart') expect((back as ChartElement).chart.kind).toBe('bar')
  })

  it('moves and is sized as a member; only its frame changes', async () => {
    const opened = await deck(kind)
    const grp = grouped(opened, kind)
    const member = memberOf(opened, kind)
    const before = await partBytes(await savePptx(opened))
    const to = { x: 3 * M, y: 2 * M, cx: 3 * M, cy: 2 * M }
    expect(editGroupChildTransform(opened.deck.slides[0]!, grp.id, member.id, to, 0)).toBe(true)
    const again = await openPptx(await savePptx(opened))
    expect(memberOf(again, kind).transform.offset).toEqual(to)
    expect(top(again).transform.offset).toEqual({ x: 0, y: 0, cx: 6 * M, cy: 4 * M })
    expect(await partBytes(await savePptx(again))).toEqual(before)
  })

  it('copied out of the group it lands on the slide and still reads its part', async () => {
    const opened = await deck(kind)
    const grp = grouped(opened, kind)
    const item = copyGroupMemberData(
      opened,
      opened.deck.slides[0]!,
      grp.id,
      memberOf(opened, kind).id,
    )!
    const { member: _member, ...onSlide } = item
    const r = pasteElements(opened, 0, [onSlide], { dx: 152400, dy: 152400 })
    expect(r).not.toBeNull()
    const copy = frameOf(opened, kind)
    expect(copy.transform.offset).toMatchObject({ x: 2 * M + 152400, y: M + 152400 })
    const again = await openPptx(await savePptx(opened))
    expect(top(again).children.filter(isFrame(kind))).toHaveLength(1)
    const landed = els(again).filter(isFrame(kind))
    expect(landed).toHaveLength(1)
    if (kind === 'chart') {
      expect((landed[0] as ChartElement).chart.series.map((x) => x.values)).toEqual([[1, 2, 3]])
    } else {
      expect(readOlePackage(again, again.deck.slides[0]!, landed[0]!)?.bytes).toEqual(FILE)
    }
  })

  it('duplicated it is a second member of the group', async () => {
    const opened = await deck(kind)
    const grp = grouped(opened, kind)
    const item = copyGroupMemberData(
      opened,
      opened.deck.slides[0]!,
      grp.id,
      memberOf(opened, kind).id,
    )!
    expect(pasteGroupMembers(opened, 0, grp.id, [item], { dx: 152400, dy: 152400 })).not.toBeNull()
    const again = await openPptx(await savePptx(opened))
    const twins = top(again).children.filter(isFrame(kind))
    expect(twins.map((t) => t.transform.offset.x)).toEqual([2 * M, 2 * M + 152400])
    expect(new Set(twins.map((t) => t.nvId)).size).toBe(2)
    if (kind === 'chart') {
      expect(twins.map((t) => (t as ChartElement).chart.series[0]!.values)).toEqual([
        [1, 2, 3],
        [1, 2, 3],
      ])
    } else {
      for (const t of twins)
        expect(readOlePackage(again, again.deck.slides[0]!, t)?.bytes).toEqual(FILE)
    }
  })

  it('deleted as a member it takes its parts along, and the shape left alone leaves the group', async () => {
    const opened = await deck(kind)
    const grp = grouped(opened, kind)
    const slide = opened.deck.slides[0]!
    expect(deleteGroupMember(opened, slide, grp.id, memberOf(opened, kind).id)).toBe(true)
    expect(dissolveLoneMemberGroup(opened, 0, grp.id)).not.toBeNull()
    expect(els(opened).map((e) => e.type)).toEqual(['shape'])
    expect(els(opened)[0]!.transform.offset).toEqual({ x: 0, y: 0, cx: M, cy: M })
    const again = await openPptx(await savePptx(opened))
    expect(partNames(again)).toEqual([])
    expect(again.archive.readText(SLIDE)).not.toContain('<p:grpSp>')
  })
})

describe('what Group takes', () => {
  it('not a table or a group', async () => {
    const opened = await openPptx(await createBlankPptx())
    const slide = () => opened.deck.slides[0]!
    addElement(slide(), { kind: 'rect', offset: { x: 0, y: 0, cx: M, cy: M } })
    addElement(slide(), { kind: 'rect', offset: { x: M, y: 0, cx: M, cy: M } })
    addElement(slide(), { kind: 'rect', offset: { x: 2 * M, y: 0, cx: M, cy: M } })
    addTable(opened, 0, { rows: 2, cols: 2, offset: { x: 0, y: 2 * M, cx: 2 * M, cy: M } })
    const [a, b, c] = slide().elements.filter((e) => e.type === 'shape')
    const table = slide().elements.find((e) => e.type === 'table')!
    expect([a!, table].map(canGroupElement)).toEqual([true, false])
    const before = slide().elements.map((e) => e.id)
    expect(groupElements(opened, 0, [a!.id, table.id])).toBeNull()
    expect(slide().elements.map((e) => e.id)).toEqual(before)
    const g = groupElements(opened, 0, [a!.id, b!.id])!
    expect(
      groupElements(opened, 0, [
        g.groupId,
        slide().elements.find((e) => e.name === c!.name && e.type === 'shape')!.id,
      ]),
    ).toBeNull()
  })
})
