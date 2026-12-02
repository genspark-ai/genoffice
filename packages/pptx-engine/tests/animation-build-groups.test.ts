import { existsSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import {
  patchSlideTimingIncrementalXml,
  patchSlideTimingXml,
  readSlideTimingXml,
  type SlideAnimation,
} from '../src/index'

/** every effect node's build group in file order ('-' for none), and the build list as written */
const builds = (xml: string) => ({
  groups: [...xml.matchAll(/<p:cTn id="\d+" presetID="\d+"[^>]*>/g)].map(
    (m) => /\bgrpId="(\d+)"/.exec(m[0])?.[1] ?? '-',
  ),
  list: /<p:bldLst>[\s\S]*<\/p:bldLst>/.exec(xml)?.[0] ?? '',
})

const kept = (id: number, spid: number, grp: string, extra = '') =>
  `<p:par><p:cTn id="${id}" presetID="4" presetClass="entr" presetSubtype="16" fill="hold"${grp} nodeType="clickEffect">` +
  '<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>' +
  `<p:animEffect transition="in" filter="box(in)"><p:cBhvr><p:cTn id="${id + 1}" dur="500"/><p:tgtEl><p:spTgt spid="${spid}">${extra}</p:spTgt></p:tgtEl></p:cBhvr></p:animEffect>` +
  '</p:childTnLst></p:cTn></p:par>'

const click = (id: number, effects: string) =>
  `<p:par><p:cTn id="${id}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>` +
  `<p:par><p:cTn id="${id + 1}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>${effects}</p:childTnLst></p:cTn></p:par>` +
  '</p:childTnLst></p:cTn></p:par>'

const sld = (groups: string, bld: string) =>
  '<p:sld><p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>' +
  `<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${groups}</p:childTnLst></p:cTn>` +
  '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>' +
  '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>' +
  `</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst>${bld}</p:bldLst></p:timing></p:sld>`

const para = (n: number) => `<p:txEl><p:pRg st="${n}" end="${n}"/></p:txEl>`
const own = (spid: number, effect: SlideAnimation['effect']): SlideAnimation => ({
  spid,
  effect,
  trigger: 'onClick',
  durationMs: 500,
  delayMs: 0,
})

describe('build groups of effects kept from a file', () => {
  // shape 2: a kept effect with a group, one without, another with; shape 3: a text build of two paragraphs
  const file = sld(
    click(3, kept(5, 2, ' grpId="0"')) +
      click(7, kept(9, 2, '')) +
      click(11, kept(13, 2, ' grpId="1"')) +
      click(15, kept(17, 3, ' grpId="0"', para(0))) +
      click(19, kept(21, 3, ' grpId="0"', para(1))),
    '<p:bldP spid="2" grpId="0" animBg="1"/><p:bldP spid="2" grpId="1"/><p:bldP spid="3" grpId="0" uiExpand="1" build="p"/>',
  )
  const read = readSlideTimingXml(file)

  it('a whole rewrite of the untouched list gives every effect the group it had, and the same build list', () => {
    expect(read).toHaveLength(5)
    expect(builds(patchSlideTimingXml(file, read))).toEqual(builds(file))
    expect(builds(file).groups).toEqual(['0', '-', '1', '0', '0'])
  })

  it('reordered, the entries follow their effects and the effect without a group stays without', () => {
    const out = builds(
      patchSlideTimingXml(file, [read[2]!, read[1]!, read[0]!, read[4]!, read[3]!]),
    )
    expect(out.groups).toEqual(['0', '-', '1', '0', '0'])
    expect(out.list).toBe(
      '<p:bldLst><p:bldP spid="2" grpId="0"/><p:bldP spid="2" grpId="1" animBg="1"/><p:bldP spid="3" grpId="0" uiExpand="1" build="p"/></p:bldLst>',
    )
  })

  it('with an effect removed or added on the same shape, groups and entries still pair up', () => {
    const removed = builds(patchSlideTimingXml(file, read.slice(1)))
    expect(removed.groups).toEqual(['-', '0', '0', '0'])
    expect(removed.list).toBe(
      '<p:bldLst><p:bldP spid="2" grpId="0"/><p:bldP spid="3" grpId="0" uiExpand="1" build="p"/></p:bldLst>',
    )
    const added = builds(patchSlideTimingXml(file, [own(2, 'fade'), ...read, own(3, 'spin')]))
    expect(added.groups).toEqual(['0', '1', '-', '2', '0', '0', '1'])
    expect(added.list).toBe(
      '<p:bldLst><p:bldP spid="2" grpId="0"/><p:bldP spid="2" grpId="1" animBg="1"/><p:bldP spid="2" grpId="2"/>' +
        '<p:bldP spid="3" grpId="0" uiExpand="1" build="p"/><p:bldP spid="3" grpId="1"/></p:bldLst>',
    )
  })

  it('an effect appended by the incremental patch numbers on from the groups in the file', () => {
    const out = patchSlideTimingIncrementalXml(file, [...read, own(2, 'fade'), own(9, 'fade')])!
    expect(builds(out).groups).toEqual(['0', '-', '1', '0', '0', '2', '0'])
    expect(builds(out).list).toBe(
      builds(file).list.replace(
        '</p:bldLst>',
        '<p:bldP spid="2" grpId="2"/><p:bldP spid="9" grpId="0"/></p:bldLst>',
      ),
    )
    expect(readSlideTimingXml(out).slice(0, 5)).toEqual(read)
  })
})

// PowerPoint's own files, kept outside the repository: one folder per unpacked deck
const captures = process.env.GENOFFICE_PPT_ANIM_CAPTURES
describe.skipIf(!captures)('captured PowerPoint timings', () => {
  for (const deck of ['shape-entr', 'text-entr']) {
    const part = join(captures ?? '', deck, 'ppt/slides/slide1.xml')
    it.skipIf(!existsSync(part))(
      `${deck}: a whole rewrite keeps every build group and the build list`,
      () => {
        const xml = readFileSync(part, 'utf8')
        const body = xml.slice(xml.indexOf('<p:timing>'))
        const read = readSlideTimingXml(body)
        expect(read).toHaveLength(147)
        const out = patchSlideTimingXml(body, read)
        expect(builds(out)).toEqual(builds(body))
        // touched: the first effect goes last, and each entry still sits with its effect
        const moved = patchSlideTimingXml(body, [...read.slice(1), read[0]!])
        expect(builds(moved).groups.filter((g) => g !== '-')).toEqual(
          builds(body).groups.filter((g) => g !== '-'),
        )
        expect(readSlideTimingXml(moved).map((a) => a.effect)).toEqual(
          [...read.slice(1), read[0]!].map((a) => a.effect),
        )
      },
    )
  }
})
