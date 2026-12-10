import { describe, it, expect } from 'vitest'
import {
  addPicture,
  appendRawElements,
  copyGroupMemberData,
  createBlankPptx,
  groupChildSlices,
  groupElements,
  openPptx,
  savePptx,
  type ElementClipboardItem,
  type GroupElement,
  type OpenedPptx,
  type SlideElement,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/index'

const sp = (id: number, x: number, y: number, extra = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}">${extra}</p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="1000000" cy="1000000"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr>' +
  '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>t</a:t></a:r></a:p></p:txBody></p:sp>'
const grp = (id: number, xfrm: string, inner: string) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="G${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
  `<p:grpSpPr>${xfrm}</p:grpSpPr>${inner}</p:grpSp>`
const CREATION =
  '<a:extLst><a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}">' +
  '<a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="{11111111-2222-3333-4444-555555555555}"/>' +
  '</a:ext></a:extLst>'

// outer: shown at half the size of its child space, turned 90°; inner: child space shifted
const OUTER =
  '<a:xfrm rot="5400000"><a:off x="2000000" y="1000000"/><a:ext cx="2000000" cy="1000000"/>' +
  '<a:chOff x="0" y="0"/><a:chExt cx="4000000" cy="2000000"/></a:xfrm>'
const INNER =
  '<a:xfrm><a:off x="2000000" y="0"/><a:ext cx="2000000" cy="2000000"/>' +
  '<a:chOff x="5000000" y="5000000"/><a:chExt cx="2000000" cy="2000000"/></a:xfrm>'

/** G20 [S21, G23 [S24, S25]] */
async function deck(): Promise<OpenedPptx> {
  const opened = await openPptx(await createBlankPptx())
  appendRawElements(opened, 0, [
    grp(
      20,
      OUTER,
      sp(21, 0, 0) + grp(23, INNER, sp(24, 5000000, 5000000, CREATION) + sp(25, 6000000, 6000000)),
    ),
  ])
  return opened
}

const top = (opened: OpenedPptx) =>
  opened.deck.slides[0]!.elements.find((e) => e.type === 'group') as GroupElement
const inner = (opened: OpenedPptx) =>
  top(opened).children.find((c) => c.nvId === '23') as GroupElement
const slice = (opened: OpenedPptx, id: string): string => {
  const find = (grpXml: string): string | undefined => {
    for (const s of groupChildSlices(grpXml)) {
      if (s.nvId === id) return s.xml
      const below = s.xml.startsWith('<p:grpSp') ? find(s.xml) : undefined
      if (below) return below
    }
    return undefined
  }
  return find(top(opened).anchor.originalXml)!
}
const member = (opened: OpenedPptx, nvId: string): SlideElement => {
  const walk = (g: GroupElement): SlideElement | undefined => {
    for (const c of g.children) {
      if (c.nvId === nvId) return c
      const below = c.type === 'group' ? walk(c as GroupElement) : undefined
      if (below) return below
    }
    return undefined
  }
  return walk(top(opened))!
}
const copy = (opened: OpenedPptx, nvId: string): ElementClipboardItem =>
  copyGroupMemberData(opened, opened.deck.slides[0]!, top(opened).id, member(opened, nvId).id)!
const paste = (
  opened: OpenedPptx,
  items: ElementClipboardItem[],
  more: Record<string, unknown> = {},
) =>
  runTxn(opened, {
    ops: [{ op: 'pasteElements', target: { slide: 0 }, items, dx: 0, dy: 0, ...more } as never],
  })

describe('a copy of a member of a group inside a group', () => {
  it('pasted on the slide stands where the member stood, turned with its groups', async () => {
    const opened = await deck()
    const groupXml = top(opened).anchor.originalXml
    const r = paste(opened, [copy(opened, '24')])
    expect(r.applied).toBe(true)
    const slide = opened.deck.slides[0]!
    expect(slide.elements).toHaveLength(2)
    const pasted = slide.elements.find((e) => e.id === r.records![0]!.created![0])!
    expect(pasted.transform).toEqual({
      offset: { x: 3000000, y: 1500000, cx: 500000, cy: 500000 },
      rot: 5400000,
      flipH: false,
      flipV: false,
    })
    expect(pasted.anchor.originalXml).toContain('<p:cNvPr id="26" name="S24">')
    expect(pasted.anchor.originalXml).not.toContain('11111111-2222-3333-4444-555555555555')
    expect(top(opened).anchor.originalXml).toBe(groupXml)
  })

  it('pasted in the group becomes a member of the same group, moved by a step on the slide', async () => {
    const opened = await deck()
    const kept = [slice(opened, '21'), slice(opened, '24'), slice(opened, '25')]
    // 100000 to the right on the slide is 200000 up in the turned, half-size outer group
    const r = paste(opened, [copy(opened, '24')], { group: top(opened).id, dx: 100000 })
    expect(r.applied).toBe(true)
    expect(opened.deck.slides[0]!.elements).toHaveLength(1)
    expect(inner(opened).children.map((c) => c.nvId)).toEqual(['24', '25', '26'])
    expect((r.records![0]!.after as { group: string }).group).toBe(top(opened).id)
    expect(r.records![0]!.created).toEqual([member(opened, '26').id])
    const mine = slice(opened, '26')
    expect(mine).toContain('<a:off x="5000000" y="4800000"/>')
    expect(mine).not.toContain('11111111-2222-3333-4444-555555555555')
    expect(mine).toMatch(/<a16:creationId[^>]*id="\{[0-9A-F-]{36}\}"/)
    expect([slice(opened, '21'), slice(opened, '24'), slice(opened, '25')]).toEqual(kept)
    // the inner frame is drawn around its three members again
    expect(inner(opened).childOffset).toEqual({ x: 5000000, y: 4800000, cx: 2000000, cy: 2200000 })

    const again = await openPptx(await savePptx(opened))
    expect(inner(again).children.map((c) => c.nvId)).toEqual(['24', '25', '26'])
    expect(slice(again, '26')).toBe(mine)
    expect([slice(again, '21'), slice(again, '24'), slice(again, '25')]).toEqual(kept)
  })

  it('a group among the members is copied whole, every id new', async () => {
    const opened = await deck()
    const r = paste(opened, [copy(opened, '23')], { group: top(opened).id })
    expect(r.applied).toBe(true)
    expect(top(opened).children.map((c) => c.nvId)).toEqual(['21', '23', '26'])
    const twin = member(opened, '26') as GroupElement
    expect(twin.children.map((c) => c.nvId)).toEqual(['27', '28'])
    expect(twin.childOffset).toEqual(inner(opened).childOffset)
  })

  it('members copied from two groups each go back into their own', async () => {
    const opened = await deck()
    const r = paste(opened, [copy(opened, '21'), copy(opened, '25')], { group: top(opened).id })
    expect(r.applied).toBe(true)
    expect(top(opened).children.map((c) => c.nvId)).toEqual(['21', '23', '26'])
    expect(inner(opened).children.map((c) => c.nvId)).toEqual(['24', '25', '27'])
    expect(r.records![0]!.created).toEqual([member(opened, '26').id, member(opened, '27').id])
  })

  it('is not pasted in a group it was not copied from', async () => {
    const opened = await deck()
    const item = copy(opened, '24')
    appendRawElements(opened, 0, [
      grp(40, OUTER.replace('rot="5400000"', ''), sp(41, 0, 0) + sp(42, 2000000, 0)),
    ])
    const other = opened.deck.slides[0]!.elements.find(
      (e) => e.type === 'group' && e.anchor.originalXml.includes('name="G40"'),
    )!
    expect(paste(opened, [item], { group: other.id }).applied).toBe(false)
    const { member: _member, ...plain } = item
    expect(paste(opened, [plain], { group: top(opened).id }).applied).toBe(false)
    expect(paste(opened, [item], { group: top(opened).id }).applied).toBe(true)
  })

  it('a connector copied with both its shapes is glued to the copies; copied alone it is not glued', async () => {
    const opened = await openPptx(await createBlankPptx())
    const cxn =
      '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="33" name="C33"/><p:cNvCxnSpPr>' +
      '<a:stCxn id="31" idx="3"/><a:endCxn id="32" idx="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>' +
      '<p:spPr><a:xfrm><a:off x="1000000" y="500000"/><a:ext cx="1000000" cy="0"/></a:xfrm>' +
      '<a:prstGeom prst="line"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>'
    const frame =
      '<a:xfrm><a:off x="0" y="0"/><a:ext cx="3000000" cy="1000000"/>' +
      '<a:chOff x="0" y="0"/><a:chExt cx="3000000" cy="1000000"/></a:xfrm>'
    appendRawElements(opened, 0, [grp(30, frame, sp(31, 0, 0) + sp(32, 2000000, 0) + cxn)])
    const all = ['31', '32', '33'].map((id) => copy(opened, id))
    expect(paste(opened, all, { group: top(opened).id, dy: 1500000 }).applied).toBe(true)
    expect(top(opened).children.map((c) => c.nvId)).toEqual(['31', '32', '33', '34', '35', '36'])
    expect(slice(opened, '36')).toContain('<a:stCxn id="34" idx="3"/><a:endCxn id="35" idx="1"/>')
    expect(slice(opened, '33')).toContain('<a:stCxn id="31" idx="3"/><a:endCxn id="32" idx="1"/>')

    expect(paste(opened, [copy(opened, '33')], { group: top(opened).id, dy: 500000 }).applied).toBe(
      true,
    )
    expect(slice(opened, '37')).not.toMatch(/<a:(st|end)Cxn/)
  })

  it('a picture keeps its image in the group and on the slide', async () => {
    const opened = await openPptx(await createBlankPptx())
    const PNG = Uint8Array.from(
      Buffer.from(
        'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
        'base64',
      ),
    )
    for (let i = 0; i < 2; i++)
      addPicture(opened, opened.deck.slides[0]!, {
        bytes: PNG,
        ext: 'png',
        offset: { x: 914400 * (i + 1), y: 914400, cx: 914400, cy: 914400 },
      })
    const pics = opened.deck.slides[0]!.elements.filter((e) => e.type === 'picture')
    groupElements(opened, 0, [pics[0]!.id, pics[1]!.id])
    const g = top(opened)
    const item = copyGroupMemberData(opened, opened.deck.slides[0]!, g.id, g.children[0]!.id)!
    expect(item.rels).toHaveLength(1)
    expect(paste(opened, [item], { group: g.id, dx: 100000, dy: 100000 }).applied).toBe(true)
    expect(paste(opened, [item]).applied).toBe(true)

    const again = await openPptx(await savePptx(opened))
    const slide = again.deck.slides[0]!
    const group = slide.elements.find((e) => e.type === 'group') as GroupElement
    expect(group.children.map((c) => c.type)).toEqual(['picture', 'picture', 'picture'])
    expect(group.children[2]!.transform.offset).toMatchObject({ x: 1014400, y: 1014400 })
    const lone = slide.elements.find((e) => e.type === 'picture')!
    expect(lone.transform.offset).toEqual(g.children[0]!.transform.offset)
    const embed = (xml: string) => /r:embed="(rId\d+)"/.exec(xml)![1]!
    const rels = again.archive.readRels(slide.path)
    const first = groupChildSlices(group.anchor.originalXml)
    expect(rels.get(embed(first[2]!.xml))?.target).toBe(rels.get(embed(first[0]!.xml))?.target)
    expect(rels.get(embed(lone.anchor.originalXml))?.target).toBe(
      rels.get(embed(first[0]!.xml))?.target,
    )
  })
})

describe("a member that takes its group's fill, outside the group", () => {
  const RED = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>'
  const GREEN = '<a:solidFill><a:srgbClr val="00FF00"/></a:solidFill>'
  const PLAIN = '<a:xfrm><a:off x="0" y="0"/><a:ext cx="4000000" cy="4000000"/></a:xfrm>'
  const filled = (id: number, x: number) =>
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="${x}" y="0"/><a:ext cx="500000" cy="500000"/></a:xfrm>` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:grpFill/><a:ln w="12700"><a:grpFill/></a:ln></p:spPr>' +
    '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"><a:grpFill/></a:rPr><a:t>t</a:t></a:r></a:p></p:txBody></p:sp>'
  const count = (xml: string, what: string) => xml.split(what).length - 1

  /** G40 red [S41, G42 no fill [S43], G44 green [S45]] */
  async function fills(outer = RED): Promise<OpenedPptx> {
    const opened = await openPptx(await createBlankPptx())
    appendRawElements(opened, 0, [
      grp(
        40,
        PLAIN + outer,
        filled(41, 0) +
          grp(42, PLAIN, filled(43, 1000000)) +
          grp(44, PLAIN + GREEN, filled(45, 2000000)),
      ),
    ])
    return opened
  }
  const landed = (opened: OpenedPptx, nvId: string): SlideElement => {
    const r = paste(opened, [copy(opened, nvId)])
    expect(r.applied).toBe(true)
    return opened.deck.slides[0]!.elements.find((e) => e.id === r.records![0]!.created![0])!
  }

  it('pasted on the slide has that fill as its own: shape, line and text', async () => {
    const opened = await fills()
    const xml = landed(opened, '41').anchor.originalXml
    expect(xml).not.toContain('a:grpFill')
    expect(count(xml, RED)).toBe(3)
    expect(xml).toContain(`<a:ln w="12700">${RED}</a:ln>`)
  })

  it('takes the fill of the nearest group that has one', async () => {
    const opened = await fills()
    expect(count(landed(opened, '43').anchor.originalXml, RED)).toBe(3)
    const green = landed(opened, '45').anchor.originalXml
    expect(count(green, GREEN)).toBe(3)
    expect(green).not.toContain('a:grpFill')
  })

  it('a group copied out gives its members the fill it had from above; one with a fill keeps giving its own', async () => {
    const opened = await fills()
    const bare = landed(opened, '42').anchor.originalXml
    expect(bare).not.toContain('a:grpFill')
    expect(count(bare, RED)).toBe(3)
    const own = landed(opened, '44').anchor.originalXml
    expect(count(own, '<a:grpFill/>')).toBe(3)
    expect(count(own, GREEN)).toBe(1)
  })

  it("pasted back into its group still takes the group's fill", async () => {
    const opened = await fills()
    const r = paste(opened, [copy(opened, '41')], { group: top(opened).id })
    expect(r.applied).toBe(true)
    expect(count(slice(opened, '46'), '<a:grpFill/>')).toBe(3)
  })

  it('is left as written when no group above has a fill', async () => {
    const opened = await fills('')
    expect(count(landed(opened, '41').anchor.originalXml, '<a:grpFill/>')).toBe(3)
  })

  it('Ungroup gives each member the fill the group gave it', async () => {
    const opened = await fills()
    const r = runTxn(opened, {
      ops: [{ op: 'ungroupElement', target: { slide: 0, el: top(opened).id } } as never],
    })
    expect(r.applied).toBe(true)
    const byName = (name: string) =>
      opened.deck.slides[0]!.elements.find((e) => e.anchor.originalXml.includes(`name="${name}"`))!
        .anchor.originalXml
    expect(count(byName('S41'), RED)).toBe(3)
    expect(byName('S41')).not.toContain('a:grpFill')
    expect(count(byName('G42'), RED)).toBe(3)
    expect(count(byName('G44'), '<a:grpFill/>')).toBe(3)

    const again = await openPptx(await savePptx(opened))
    const shape = again.deck.slides[0]!.elements.find((e) =>
      e.anchor.originalXml.startsWith('<p:sp>'),
    ) as SlideElement & { fill?: { type: string; color?: string } }
    expect(shape.fill).toMatchObject({ type: 'solid' })
  })
})
