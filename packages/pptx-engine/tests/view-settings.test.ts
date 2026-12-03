import { describe, expect, it } from 'vitest'
import {
  DEFAULT_GRID_SPACING,
  guideColour,
  guideColourXml,
  guidePartKind,
  parsePartGuides,
  parseViewSettings,
  writeGuidesXml,
  writePartGuidesXml,
  writeViewPropsXml,
} from '../src/view-settings'
import {
  isAspectLockedXml,
  isLockedXml,
  patchAspectLockXml,
  patchLockXml,
} from '../src/object-lock'

const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const PRES = `<p:presentation ${NS}><p:sldSz cx="12192000" cy="6858000"/></p:presentation>`
const VIEW =
  `<p:viewPr ${NS}><p:normalViewPr/><p:slideViewPr><p:cSldViewPr snapToGrid="0">` +
  '<p:cViewPr varScale="1"><p:scale><a:sx n="1" d="1"/><a:sy n="1" d="1"/></p:scale><p:origin x="0" y="0"/></p:cViewPr>' +
  '<p:guideLst><p:guide orient="horz" pos="2160"/><p:guide pos="3840"/></p:guideLst>' +
  '</p:cSldViewPr></p:slideViewPr><p:notesTextViewPr/><p:gridSpacing cx="72008" cy="72008"/></p:viewPr>'

describe('view settings', () => {
  it('reads the slide view flags, the spacing and the older guide list', () => {
    const s = parseViewSettings(PRES, VIEW)
    expect(s.snapToGrid).toBe(false)
    expect(s.showGuides).toBeNull()
    expect(s.gridSpacing).toBe(72008)
    expect(s.guides).toEqual([
      { orient: 'horz', pos: 2160 * 1587.5 },
      { orient: 'vert', pos: 3840 * 1587.5 },
    ])
  })

  it('a deck with no view properties does not snap and lists no guides', () => {
    const s = parseViewSettings(PRES, null)
    expect(s).toEqual({
      showGuides: null,
      snapToGrid: false,
      gridSpacing: DEFAULT_GRID_SPACING,
      guides: null,
    })
  })

  it('a slide view that does not say so snaps to the grid', () => {
    const xml = VIEW.replace(' snapToGrid="0"', '')
    expect(parseViewSettings(PRES, xml).snapToGrid).toBe(true)
  })

  it('writes each guide as PowerPoint does: its colour inside, drawn by hand unless the file says not', () => {
    const inner = '<p15:clr><a:srgbClr val="FF0000"/></p15:clr>'
    const once = writeGuidesXml(PRES, [
      { orient: 'horz', pos: 2160 * 1587.5, userDrawn: false },
      { orient: 'vert', pos: 2880 * 1587.5, inner },
      { orient: 'vert', pos: 100 * 1587.5 },
    ])
    expect(once).toContain(
      '<p:extLst><p:ext uri="{EFAFB233-063F-42B5-8137-9DF3F51BA10A}">' +
        '<p15:sldGuideLst xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main">' +
        '<p15:guide id="1" orient="horz" pos="2160"><p15:clr><a:srgbClr val="A4A3A4"/></p15:clr></p15:guide>' +
        '<p15:guide id="2" pos="2880" userDrawn="1"><p15:clr><a:srgbClr val="FF0000"/></p15:clr></p15:guide>' +
        '<p15:guide id="3" pos="100" userDrawn="1"><p15:clr><a:srgbClr val="A4A3A4"/></p15:clr></p15:guide>' +
        '</p15:sldGuideLst></p:ext></p:extLst></p:presentation>',
    )
    // no guide is ever written without a colour: PowerPoint asks to repair such a file
    expect(once).not.toMatch(/<p15:guide\b[^>]*\/>/)
    const twice = writeGuidesXml(once, [])
    expect(twice.match(/<p:ext /g)).toHaveLength(1)
    expect(parseViewSettings(twice, VIEW).guides).toEqual([])
    // read back: the colour and the hand-drawn mark as the file has them
    expect(parseViewSettings(once, VIEW).guides).toEqual([
      {
        orient: 'horz',
        pos: 2160 * 1587.5,
        inner: '<p15:clr><a:srgbClr val="A4A3A4"/></p15:clr>',
        userDrawn: false,
      },
      { orient: 'vert', pos: 2880 * 1587.5, inner },
      { orient: 'vert', pos: 100 * 1587.5, inner: '<p15:clr><a:srgbClr val="A4A3A4"/></p15:clr>' },
    ])
    expect(writeGuidesXml(once, parseViewSettings(once, VIEW).guides!)).toBe(once)
  })

  it('declares the drawing namespace on the list when the presentation root lacks it', () => {
    const bare =
      '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>'
    expect(
      writeGuidesXml(bare.replace('/>', '></p:presentation>'), [{ orient: 'vert', pos: 0 }]),
    ).toContain(
      '<p15:sldGuideLst xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">',
    )
  })

  it('keeps the other extensions of the presentation', () => {
    const withExt = PRES.replace(
      '</p:presentation>',
      '<p:extLst><p:ext uri="{X}"><x/></p:ext></p:extLst></p:presentation>',
    )
    const out = writeGuidesXml(withExt, [{ orient: 'vert', pos: 0 }])
    expect(out).toContain('<p:ext uri="{X}"><x/></p:ext><p:ext uri="{EFAFB233')
  })

  it('writes snap and spacing in place, and never the Guides flag', () => {
    const out = writeViewPropsXml(VIEW, { snapToGrid: true, gridSpacing: 76200 })
    expect(out).toContain('<p:cSldViewPr snapToGrid="1">')
    expect(out).toContain('<p:gridSpacing cx="76200" cy="76200"/>')
    expect(out.match(/<p:gridSpacing/g)).toHaveLength(1)
    expect(out).not.toContain('showGuides')
    // a flag a file already carries is read and left where it is
    const flagged = VIEW.replace('snapToGrid="0"', 'snapToGrid="0" showGuides="1"')
    expect(parseViewSettings(PRES, flagged).showGuides).toBe(true)
    expect(writeViewPropsXml(flagged, { snapToGrid: true })).toContain(
      '<p:cSldViewPr snapToGrid="1" showGuides="1">',
    )
  })

  it("mirrors the guides into the slide view's own list, as PowerPoint keeps the two in step", () => {
    const guides = [
      { orient: 'horz' as const, pos: 2160 * 1587.5 },
      { orient: 'vert' as const, pos: 2880 * 1587.5 },
      { orient: 'vert' as const, pos: 2980 * 1587.5 },
    ]
    const list =
      '<p:guideLst><p:guide orient="horz" pos="2160"/><p:guide pos="2880"/><p:guide pos="2980"/></p:guideLst>'
    const out = writeViewPropsXml(VIEW, {}, guides)
    expect(out).toBe(
      VIEW.replace(
        '<p:guideLst><p:guide orient="horz" pos="2160"/><p:guide pos="3840"/></p:guideLst>',
        list,
      ),
    )
    // a slide view without a list gets one after the view, before its extensions
    const noList = VIEW.replace(/<p:guideLst>.*?<\/p:guideLst>/, '')
    expect(writeViewPropsXml(noList, {}, guides)).toBe(out)
    const withExt = noList.replace('</p:cSldViewPr>', '<p:extLst/></p:cSldViewPr>')
    expect(writeViewPropsXml(withExt, {}, guides)).toContain(`${list}<p:extLst/></p:cSldViewPr>`)
    expect(writeViewPropsXml(VIEW, {}, [])).toContain('<p:guideLst></p:guideLst>')
  })

  it('builds the slide view and spacing a bare part lacks, in schema order', () => {
    const out = writeViewPropsXml(`<p:viewPr ${NS}/>`, { snapToGrid: true, gridSpacing: 1000 })
    expect(out).toMatch(
      /<p:slideViewPr><p:cSldViewPr snapToGrid="1"><p:cViewPr[\s\S]*<\/p:slideViewPr><p:gridSpacing cx="1000" cy="1000"\/><\/p:viewPr>$/,
    )
    const mid = writeViewPropsXml(
      `<p:viewPr ${NS}><p:normalViewPr/><p:notesTextViewPr/></p:viewPr>`,
      {},
      [{ orient: 'vert', pos: 2880 * 1587.5 }],
    )
    expect(mid).toMatch(
      /<p:normalViewPr\/><p:slideViewPr>[\s\S]*<p:guideLst><p:guide pos="2880"\/><\/p:guideLst><\/p:cSldViewPr><\/p:slideViewPr><p:notesTextViewPr\/>/,
    )
  })

  it('a slide view built for the guides keeps a deck that did not snap from snapping', () => {
    const out = writeViewPropsXml(`<p:viewPr ${NS}/>`, {}, [])
    expect(parseViewSettings(PRES, out)).toMatchObject({ showGuides: null, snapToGrid: false })
  })
})

describe('object lock', () => {
  const sp = (nv: string) =>
    `<p:sp><p:nvSpPr><p:cNvPr id="2" name="A"/>${nv}<p:nvPr/></p:nvSpPr><p:spPr/></p:sp>`

  it('locks a shape that has no lock list and unlocks it back to the same bytes', () => {
    const plain = sp('<p:cNvSpPr/>')
    const locked = patchLockXml(plain, true)
    expect(locked).toContain(
      '<p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noMove="1" noResize="1" noEditPoints="1" noAdjustHandles="1" noChangeArrowheads="1" noChangeShapeType="1"/></p:cNvSpPr>',
    )
    expect(isLockedXml(locked)).toBe(true)
    expect(isLockedXml(plain)).toBe(false)
    expect(patchLockXml(locked, false)).toBe(sp('<p:cNvSpPr></p:cNvSpPr>'))
  })

  it('Lock aspect ratio is noChangeAspect on the lock list, apart from Lock', () => {
    const plain = sp('<p:cNvSpPr/>')
    const kept = patchAspectLockXml(plain, true)
    expect(kept).toBe(sp('<p:cNvSpPr><a:spLocks noChangeAspect="1"/></p:cNvSpPr>'))
    expect(isAspectLockedXml(kept)).toBe(true)
    expect(isAspectLockedXml(plain)).toBe(false)
    expect(isLockedXml(kept)).toBe(false)
    expect(patchAspectLockXml(kept, false)).toBe(sp('<p:cNvSpPr></p:cNvSpPr>'))
    expect(patchAspectLockXml(plain, false)).toBe(plain)

    // where PowerPoint puts it on a locked shape, and Unlock leaves it
    const locked = patchAspectLockXml(patchLockXml(plain, true), true)
    expect(locked).toContain('<a:spLocks noGrp="1" noRot="1" noChangeAspect="1" noMove="1"')
    expect(patchLockXml(locked, false)).toBe(kept)
    expect(patchAspectLockXml(locked, false)).toBe(patchLockXml(plain, true))

    const ph = sp('<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>')
    expect(patchAspectLockXml(ph, true)).toBe(
      sp('<p:cNvSpPr><a:spLocks noGrp="1" noChangeAspect="1"/></p:cNvSpPr>'),
    )
    expect(patchAspectLockXml(patchAspectLockXml(ph, true), false)).toBe(ph)

    const pic =
      '<p:pic><p:nvPicPr><p:cNvPr id="3" name="P"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr></p:pic>'
    expect(isAspectLockedXml(pic)).toBe(true)
    expect(isAspectLockedXml(patchAspectLockXml(pic, false))).toBe(false)
    // a member's lock list is not its group's
    const grp =
      '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="4" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
      pic +
      '</p:grpSp>'
    expect(isAspectLockedXml(grp)).toBe(false)
    expect(patchAspectLockXml(grp, true)).toContain(
      '<p:cNvGrpSpPr><a:grpSpLocks noChangeAspect="1"/></p:cNvGrpSpPr>',
    )
  })

  it('a placeholder stays out of groups when unlocked, and a text box keeps its flag', () => {
    const ph =
      '<p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr txBox="1"><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr></p:sp>'
    const locked = patchLockXml(ph, true)
    expect(locked).toContain('<p:cNvSpPr txBox="1"><a:spLocks noGrp="1" noRot="1" noMove="1"')
    expect(patchLockXml(locked, false)).toBe(ph)
  })

  it('a picture keeps its aspect lock, a group and a table use their own lists', () => {
    const pic =
      '<p:pic><p:nvPicPr><p:cNvPr id="3" name="P"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr></p:pic>'
    const lockedPic = patchLockXml(pic, true)
    expect(lockedPic).toContain('noChangeAspect="1"')
    expect(lockedPic).toContain('noCrop="1"')
    expect(patchLockXml(lockedPic, false)).toBe(pic)

    const grp =
      '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="4" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
      '<p:sp><p:nvSpPr><p:cNvPr id="5" name="c"/><p:cNvSpPr><a:spLocks noMove="1"/></p:cNvSpPr><p:nvPr/></p:nvSpPr></p:sp></p:grpSp>'
    expect(isLockedXml(grp)).toBe(false)
    const lockedGrp = patchLockXml(grp, true)
    expect(lockedGrp).toContain(
      '<p:cNvGrpSpPr><a:grpSpLocks noGrp="1" noUngrp="1" noRot="1" noMove="1" noResize="1"/></p:cNvGrpSpPr>',
    )
    expect(isLockedXml(lockedGrp)).toBe(true)

    const frame =
      '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="6" name="T"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr></p:graphicFrame>'
    const lockedFrame = patchLockXml(frame, true)
    expect(lockedFrame).toContain(
      '<a:graphicFrameLocks noGrp="1" noDrilldown="1" noMove="1" noResize="1"/>',
    )
    expect(isLockedXml(lockedFrame)).toBe(true)
    expect(patchLockXml(lockedFrame, false)).toBe(frame)
  })
})

describe('guides of a slide master and a slide layout', () => {
  const P15 = 'xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main"'
  const U = 1587.5
  // as PowerPoint wrote them after Add Vertical Guide and Add Horizontal Guide on the master
  const MASTER_EXT =
    `<p:ext uri="{27BBF7A9-308A-43DC-89C8-2F10F3537804}"><p15:sldGuideLst ${P15}>` +
    '<p15:guide id="1" pos="2880" userDrawn="1"><p15:clr><a:srgbClr val="F26B43"/></p15:clr></p15:guide>' +
    '<p15:guide id="2" orient="horz" pos="2160" userDrawn="1"><p15:clr><a:srgbClr val="F26B43"/></p15:clr></p15:guide>' +
    '</p15:sldGuideLst></p:ext>'
  // and on a layout, three of each
  const LAYOUT_EXT =
    `<p:ext uri="{DCECCB84-F9BA-43D5-87BE-67443E8EF086}"><p15:sldGuideLst ${P15}>` +
    '<p15:guide id="1" orient="horz" pos="2160" userDrawn="1"><p15:clr><a:srgbClr val="FBAE40"/></p15:clr></p15:guide>' +
    '<p15:guide id="2" pos="2880" userDrawn="1"><p15:clr><a:srgbClr val="FBAE40"/></p15:clr></p15:guide>' +
    '<p15:guide id="3" pos="2980" userDrawn="1"><p15:clr><a:srgbClr val="FBAE40"/></p15:clr></p15:guide>' +
    '<p15:guide id="4" orient="horz" pos="2260" userDrawn="1"><p15:clr><a:srgbClr val="FBAE40"/></p15:clr></p15:guide>' +
    '<p15:guide id="5" pos="3080" userDrawn="1"><p15:clr><a:srgbClr val="FBAE40"/></p15:clr></p15:guide>' +
    '<p15:guide id="6" orient="horz" pos="2360" userDrawn="1"><p15:clr><a:srgbClr val="FBAE40"/></p15:clr></p15:guide>' +
    '</p15:sldGuideLst></p:ext>'
  const part = (root: string, tail = '') =>
    `<${root} xmlns:a="a" xmlns:p="p"><p:cSld><p:spTree/><p:extLst><p:ext uri="{C}"><c/></p:ext></p:extLst></p:cSld><p:clrMap/>${tail}</${root}>`

  it('writes a master list byte for byte as PowerPoint does, into a list of its own', () => {
    const out = writePartGuidesXml(part('p:sldMaster'), 'master', [
      { orient: 'vert', pos: 2880 * U },
      { orient: 'horz', pos: 2160 * U },
    ])
    expect(out).toBe(part('p:sldMaster', `<p:extLst>${MASTER_EXT}</p:extLst>`))
    expect(parsePartGuides(out, 'master').map((g) => [g.orient, g.pos / U])).toEqual([
      ['vert', 2880],
      ['horz', 2160],
    ])
    expect(guideColour(parsePartGuides(out, 'master')[0]!.inner)).toBe('F26B43')
    // only what follows the shape tree, as the master view's model holds it
    const tail = '</p:spTree></p:cSld><p:clrMap/></p:sldMaster>'
    expect(writePartGuidesXml(tail, 'master', [{ orient: 'vert', pos: 2880 * U }])).toContain(
      '<p:clrMap/><p:extLst><p:ext uri="{27BBF7A9-308A-43DC-89C8-2F10F3537804}">',
    )
  })

  it('writes a layout list byte for byte, beside the extensions the part already has', () => {
    const other = '<p:ext uri="{X}"><x/></p:ext>'
    const guides = [2160, 2880, 2980, 2260, 3080, 2360].map((pos, i) => ({
      orient: i === 0 || i === 3 || i === 5 ? ('horz' as const) : ('vert' as const),
      pos: pos * U,
    }))
    const out = writePartGuidesXml(
      part('p:sldLayout', `<p:extLst>${other}</p:extLst>`),
      'layout',
      guides,
    )
    expect(out).toBe(part('p:sldLayout', `<p:extLst>${other}${LAYOUT_EXT}</p:extLst>`))
    // the shape tree's own list is not the part's
    expect(out).toContain('<p:ext uri="{C}"><c/></p:ext></p:extLst></p:cSld>')
    expect(parsePartGuides(out, 'master')).toEqual([])
    expect(writePartGuidesXml(part('p:sldLayout', '<p:extLst/>'), 'layout', guides)).toBe(
      part('p:sldLayout', `<p:extLst>${LAYOUT_EXT}</p:extLst>`),
    )
  })

  it('keeps a colour of its own, replaces the list in place and takes an emptied one away', () => {
    const red = { orient: 'vert' as const, pos: 100 * U, inner: guideColourXml('#ff0000') }
    const start = part(
      'p:sldMaster',
      `<p:extLst>${MASTER_EXT}<p:ext uri="{X}"><x/></p:ext></p:extLst>`,
    )
    const one = writePartGuidesXml(start, 'master', [red])
    expect(one).toContain(
      '<p:extLst><p:ext uri="{27BBF7A9-308A-43DC-89C8-2F10F3537804}">' +
        `<p15:sldGuideLst ${P15}><p15:guide id="1" pos="100" userDrawn="1"><p15:clr><a:srgbClr val="FF0000"/></p15:clr></p15:guide>` +
        '</p15:sldGuideLst></p:ext><p:ext uri="{X}"><x/></p:ext></p:extLst></p:sldMaster>',
    )
    expect(writePartGuidesXml(one, 'master', [])).toBe(
      part('p:sldMaster', '<p:extLst><p:ext uri="{X}"><x/></p:ext></p:extLst>'),
    )
    const only = part('p:sldMaster', `<p:extLst>${MASTER_EXT}</p:extLst>`)
    expect(writePartGuidesXml(only, 'master', [])).toBe(part('p:sldMaster'))
    expect(writePartGuidesXml(part('p:sldMaster'), 'master', [])).toBe(part('p:sldMaster'))
    expect(guidePartKind('ppt/slideMasters/slideMaster1.xml')).toBe('master')
    expect(guidePartKind('ppt/slideLayouts/slideLayout7.xml')).toBe('layout')
    expect(guidePartKind('ppt/notesMasters/notesMaster1.xml')).toBeNull()
    expect(guideColour('<p15:clr><a:schemeClr val="accent1"/></p15:clr>')).toBeNull()
  })
})
