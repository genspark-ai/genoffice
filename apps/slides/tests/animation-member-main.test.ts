import {
  appendRawElements,
  createBlankPptx,
  openPptx,
  type GroupElement,
  type OpenedPptx,
  type Slide,
} from '@genoffice/pptx-engine'
import { buildRenderSlide } from '@genoffice/pptx-render'
import { describe, expect, it } from 'vitest'
import { animBuildOf } from '../src/main/anim-text'
import { animRefs } from '../src/main/anim-targets'

const sp = (id: number, x: number, y: number, text: string, hidden = false) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"${hidden ? ' hidden="1"' : ''}/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="3000000" cy="1000000"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
  `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`
const grp = (id: number, xfrm: string, inner: string) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="G${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
  `<p:grpSpPr>${xfrm}</p:grpSpPr>${inner}</p:grpSp>`
const xfrm = (attrs: string) =>
  `<a:xfrm${attrs}><a:off x="1000000" y="1000000"/><a:ext cx="6000000" cy="3000000"/>` +
  '<a:chOff x="0" y="0"/><a:chExt cx="6000000" cy="3000000"/></a:xfrm>'

/** G20 [S21, G23 [S24, S26 (hidden)]] */
async function deck(outer = ''): Promise<OpenedPptx> {
  const opened = await openPptx(await createBlankPptx())
  appendRawElements(opened, 0, [
    grp(
      20,
      xfrm(outer),
      sp(21, 0, 0, 'one') +
        grp(
          23,
          xfrm(' rot="5400000"'),
          sp(24, 0, 1000000, 'two words') + sp(26, 0, 2000000, 'x', true),
        ),
    ),
  ])
  return opened
}

describe('what the main process tells the window about an effect on a member', () => {
  it('names it by its id and its top-level group, a hidden one as the Selection Pane does', async () => {
    const opened = await deck()
    const slide = opened.deck.slides[0]!
    const top = slide.elements.find((e) => e.type === 'group') as GroupElement
    const deep = (top.children[1] as GroupElement).children[0]!
    const refOf = animRefs(slide, (el) => el.name ?? '')
    expect(refOf(24)).toMatchObject({ id: deep.id, groupId: top.id, name: 'S24' })
    expect(refOf(23)).toMatchObject({ id: top.children[1]!.id, groupId: top.id, name: 'G23' })
    expect(refOf(20)).toMatchObject({ id: top.id, name: 'G20' })
    expect(refOf(20)).not.toHaveProperty('groupId')
    expect(refOf(26)).toEqual({ id: 'nv:26', groupId: top.id, name: 'S26' })
    expect(refOf(99)).toBeUndefined()
  })

  it('counts the words of its text as it is laid out inside its groups', async () => {
    const build = async (outer: string) => {
      const opened = await deck(outer)
      const slide = opened.deck.slides[0]!
      const { target } = animRefs(slide, () => '')(24)!
      const render = (alone: Slide) =>
        buildRenderSlide(alone, opened.deck.size, { fitWidthPx: 960 })
      return animBuildOf(slide, target!.el, undefined, 'word', render, target!.groups[0]).units
    }
    expect(await build('')).toBe(2)
    // under a flipped group the player draws its text whole: nothing is timed as a build
    expect(await build(' flipH="1"')).toBe(0)
  })
})
