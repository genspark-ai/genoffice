import { describe, it, expect } from 'vitest'
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { dirname, join } from 'node:path'
import {
  addPicture,
  appendRawElements,
  elementAltText,
  formatPicture,
  openPptx,
  patchPictureXml,
  savePptx,
  setElementNvProps,
  setPictureOpacity,
} from '../src/index'
import type { PictureElement } from '../src/types'

const here = dirname(fileURLToPath(import.meta.url))
const PNG_1PX = Uint8Array.from(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
    'base64',
  ),
)

const pic = (blip: string, spPr = '') =>
  '<p:pic><p:nvPicPr><p:cNvPr id="7" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
  `<p:blipFill>${blip}<a:srcRect l="10000"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
  `<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm>${spPr}</p:spPr></p:pic>`

async function deckWithPicture() {
  const opened = await openPptx(readFileSync(join(here, 'fixtures', '01_standard_business.pptx')))
  const added = addPicture(opened, opened.deck.slides[0]!, {
    bytes: PNG_1PX,
    ext: 'png',
    offset: { x: 914400, y: 914400, cx: 1828800, cy: 1371600 },
  })!
  return { opened, id: added.id }
}
const picture = (slide: { elements: unknown[] }, id: string) =>
  (slide.elements as PictureElement[]).find((e) => e.id === id)!

describe('picture adjustments in the fragment', () => {
  it('writes brightness and contrast ahead of the blip extensions, and drops them at zero', () => {
    const src = pic('<a:blip r:embed="rId2"><a:extLst><a:ext uri="x"/></a:extLst></a:blip>')
    const lit = patchPictureXml(src, { lum: { bright: 0.2, contrast: -0.4 } })!
    expect(lit).toContain(
      '<a:blip r:embed="rId2"><a:lum bright="20000" contrast="-40000"/><a:extLst>',
    )
    expect(patchPictureXml(lit, { lum: { bright: 0, contrast: 0 } })).toBe(src)
    expect(patchPictureXml(lit, { lum: null })).toBe(src)
  })

  const IMG_PROPS = (effect: string) =>
    '<a:extLst><a:ext uri="{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}">' +
    '<a14:imgProps xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">' +
    `<a14:imgLayer r:embed="rId3">${effect}</a14:imgLayer></a14:imgProps></a:ext></a:extLst>`
  const BC =
    '<a14:imgEffect><a14:brightnessContrast bright="20000" contrast="-20000"/></a14:imgEffect>'

  it('a correction kept in the imgProps extension is changed there, with no a:lum beside it', () => {
    const src = pic(`<a:blip r:embed="rId2">${IMG_PROPS(BC)}</a:blip>`)
    const lit = patchPictureXml(src, { lum: { bright: 0.4, contrast: 0 } })!
    expect(lit).toContain('<a14:brightnessContrast bright="40000" contrast="0"/>')
    expect(lit).not.toContain('<a:lum')

    const off = patchPictureXml(lit, { lum: null })!
    expect(off).toContain(`<a:blip r:embed="rId2">${IMG_PROPS('')}</a:blip>`)
    // with the extension's value gone, the next correction is the plain one
    expect(patchPictureXml(off, { lum: { bright: 0.2, contrast: 0 } })).toContain(
      '<a:lum bright="20000"/><a:extLst>',
    )
  })

  it('finds the imgProps correction written as a paired tag too', () => {
    const paired =
      '<a14:imgEffect><a14:brightnessContrast contrast="-20000" bright="20000">' +
      '</a14:brightnessContrast></a14:imgEffect>'
    const src = pic(`<a:blip r:embed="rId2">${IMG_PROPS(paired)}</a:blip>`)
    const lit = patchPictureXml(src, { lum: { bright: 0.4, contrast: 0.2 } })!
    expect(lit).toContain('<a14:brightnessContrast bright="40000" contrast="20000"/>')
    expect(lit.match(/brightnessContrast/g)).toHaveLength(1)
    expect(lit).not.toContain('<a:lum')
    expect(patchPictureXml(src, { reset: true })).not.toContain('brightnessContrast')
  })

  it('a reset and a washout take the imgProps correction out; other image effects stay', () => {
    const sharpen = '<a14:imgEffect><a14:sharpenSoften amount="25000"/></a14:imgEffect>'
    const src = pic(`<a:blip r:embed="rId2">${IMG_PROPS(sharpen + BC)}</a:blip>`)
    for (const patch of [{ reset: true as const }, { recolor: { kind: 'washout' as const } }]) {
      const out = patchPictureXml(src, patch)!
      expect(out).not.toContain('a14:brightnessContrast')
      expect(out).toContain(sharpen)
    }
    // a recolor that is not a correction leaves it where it is
    expect(patchPictureXml(src, { recolor: { kind: 'grayscale' } })).toContain(BC)
  })

  it('one recolor replaces another; No Recolor leaves a correction alone', () => {
    const src = pic('<a:blip r:embed="rId2"/>')
    const gray = patchPictureXml(src, { recolor: { kind: 'grayscale' } })!
    expect(gray).toContain('<a:blip r:embed="rId2"><a:grayscl/></a:blip>')
    const bw = patchPictureXml(gray, { recolor: { kind: 'blackWhite', thresh: 0.25 } })!
    expect(bw).toContain('<a:biLevel thresh="25000"/>')
    expect(bw).not.toContain('grayscl')
    const dark = patchPictureXml(bw, { recolor: { kind: 'dark', accent: 2 } })!
    expect(dark).toContain('<a:prstClr val="black"/><a:schemeClr val="accent2">')
    // the lead cell of each row: the theme's second text / background colour
    expect(patchPictureXml(bw, { recolor: { kind: 'dark', accent: 0 } })).toContain(
      '<a:prstClr val="black"/><a:schemeClr val="tx2">',
    )
    expect(patchPictureXml(bw, { recolor: { kind: 'light', accent: 0 } })).toContain(
      '<a:schemeClr val="bg2"><a:shade val="45000"/>',
    )
    expect(dark).not.toContain('biLevel')
    const corrected = patchPictureXml(dark, { lum: { bright: 0.4, contrast: 0 } })!
    const plain = patchPictureXml(corrected, { recolor: null })!
    expect(plain).toContain('<a:blip r:embed="rId2"><a:lum bright="40000"/></a:blip>')
  })

  it('Washout is a brightness/contrast pair that No Recolor takes back', () => {
    const src = pic('<a:blip r:embed="rId2"/>')
    const washed = patchPictureXml(src, { recolor: { kind: 'washout' } })!
    expect(washed).toContain('<a:lum bright="70000" contrast="-70000"/>')
    expect(patchPictureXml(washed, { recolor: null })).toBe(src)
    expect(patchPictureXml(washed, { recolor: { kind: 'sepia' } })).not.toContain('a:lum')
  })

  it('reset drops the adjustments, the outline and 3-D, and with a size the crop too', () => {
    const src = pic(
      '<a:blip r:embed="rId2"><a:alphaModFix amt="50000"/><a:grayscl/><a:lum bright="1"/></a:blip>',
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:ln w="9525"><a:noFill/></a:ln><a:scene3d><a:camera prst="x"/></a:scene3d>',
    )
    const reset = patchPictureXml(src, { reset: true })!
    expect(reset).toContain('<a:blip r:embed="rId2"/><a:srcRect l="10000"/>')
    expect(reset).not.toMatch(/a:ln|scene3d/)
    const sized = patchPictureXml(src, { reset: true, size: { cx: 300, cy: 200 } })!
    expect(sized).not.toContain('srcRect')
    expect(sized).toContain('<a:off x="0" y="0"/><a:ext cx="300" cy="200"/>')
  })

  it('an outline goes in after the geometry and ahead of the effects', () => {
    const src = pic(
      '<a:blip r:embed="rId2"/>',
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:effectLst><a:softEdge rad="1"/></a:effectLst>',
    )
    const out = patchPictureXml(src, { outline: { w: 88900, color: '#ffffff', cap: 'sq' } })!
    expect(out).toContain(
      '</a:prstGeom><a:ln w="88900" cap="sq"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:miter lim="800000"/></a:ln><a:effectLst>',
    )
    expect(patchPictureXml(out, { outline: null })).toBe(src)
  })
})

describe('a picture outline', () => {
  it('states a solid dash on request and can leave the miter out', () => {
    const src = pic('<a:blip r:embed="rId2"/>')
    const framed = patchPictureXml(src, {
      outline: { w: 38100, color: '#000000', cap: 'sq', dash: 'solid' },
    })!
    expect(framed).toContain(
      '<a:ln w="38100" cap="sq"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>',
    )
    const round = patchPictureXml(src, {
      outline: { w: 127000, color: '#FFFFFF', cap: 'rnd', miter: false },
    })!
    expect(round).toContain(
      '<a:ln w="127000" cap="rnd"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln>',
    )
  })
})

describe('a picture with no frame, and the mat behind one', () => {
  const src = pic('<a:blip r:embed="rId2"/>', '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>')
  const tail = (xml: string) => /<\/a:prstGeom>(.*)<\/p:spPr>/s.exec(xml)?.[1]

  it("'none' states that there is no line; null takes the line away", () => {
    const none = patchPictureXml(src, { outline: 'none' })!
    expect(tail(none)).toBe('<a:ln><a:noFill/></a:ln>')
    expect(tail(patchPictureXml(none, { outline: null })!)).toBe('')
  })

  it('the mat goes ahead of the outline, replaces one already there, and leaves the outline fill alone', () => {
    const framed = patchPictureXml(src, { outline: { w: 88900, color: '#FFFFFF', cap: 'sq' } })!
    const matted = patchPictureXml(framed, { backFill: { color: '#FFFFFF', shade: 0.85 } })!
    expect(tail(matted)).toBe(
      '<a:solidFill><a:srgbClr val="FFFFFF"><a:shade val="85000"/></a:srgbClr></a:solidFill>' +
        '<a:ln w="88900" cap="sq"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:miter lim="800000"/></a:ln>',
    )
    const darker = patchPictureXml(matted, { backFill: { color: '#000000', shade: 0.95 } })!
    expect(tail(darker)).toContain('<a:srgbClr val="000000"><a:shade val="95000"/>')
    expect(darker.match(/<a:shade /g)).toHaveLength(1)
    const bare = patchPictureXml(darker, { backFill: null })!
    expect(tail(bare)).toBe(
      '<a:ln w="88900" cap="sq"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:miter lim="800000"/></a:ln>',
    )
  })
})

describe('formatPicture on a deck', () => {
  it('a recolor in a theme accent resolves, and reads the same after a save', async () => {
    const { opened, id } = await deckWithPicture()
    const r = formatPicture(opened, 0, id, { recolor: { kind: 'dark', accent: 1 } })!
    const now = picture(r.slide, r.elementId)
    expect(now.duotone?.[0]).toBe('#000000')
    expect(now.duotone?.[1]).toMatch(/^#[0-9A-F]{6}$/i)
    const again = await openPptx(await savePptx(opened))
    const saved = (again.deck.slides[0]!.elements as PictureElement[]).find((e) => e.duotone)!
    expect(saved.duotone).toEqual(now.duotone)
  })

  it('brightness/contrast, grayscale and black-and-white land in the model the renderer reads', async () => {
    const { opened, id } = await deckWithPicture()
    let r = formatPicture(opened, 0, id, { lum: { bright: 0.2, contrast: -0.2 } })!
    expect(picture(r.slide, r.elementId).lum).toEqual({ bright: 0.2, contrast: -0.2 })
    r = formatPicture(opened, 0, r.elementId, { recolor: { kind: 'grayscale' } })!
    expect(picture(r.slide, r.elementId).duotone).toEqual(['#000000', '#FFFFFF'])
    r = formatPicture(opened, 0, r.elementId, { recolor: { kind: 'blackWhite', thresh: 0.75 } })!
    expect(picture(r.slide, r.elementId).biLevel).toBe(0.75)
    expect(picture(r.slide, r.elementId).duotone).toBeUndefined()
    expect(
      formatPicture(opened, 0, r.elementId, { recolor: { kind: 'blackWhite', thresh: 0.75 } }),
    ).toBeNull()
  })

  it('a picture style sets frame shape, outline and effects together; reset takes all of it back', async () => {
    const { opened, id } = await deckWithPicture()
    const slide = opened.deck.slides[0]!
    setPictureOpacity(slide, id, 0.5)
    const styled = formatPicture(opened, 0, id, {
      style: {
        prst: 'roundRect',
        adjust: { adj: 8594 },
        outline: { w: 88900, color: '#FFFFFF', cap: 'sq' },
        reflection: { blurRad: 12700, startA: 0.38, endPos: 0.28, dist: 5000 },
      },
    })!
    const now = picture(styled.slide, styled.elementId)
    expect(now.presetGeometry).toBe('roundRect')
    expect(now.adjust).toEqual({ adj: 8594 })
    expect(now.stroke?.width).toBe(88900)
    expect(now.reflection).toMatchObject({ startA: 0.38, endPos: 0.28 })
    expect(now.opacity).toBe(0.5)

    const reset = formatPicture(opened, 0, styled.elementId, { reset: true })!
    const plain = picture(reset.slide, reset.elementId)
    expect(plain.presetGeometry ?? 'rect').toBe('rect')
    expect(plain.stroke).toBeUndefined()
    expect(plain.reflection).toBeUndefined()
    expect(plain.opacity).toBeUndefined()
    expect(plain.transform.offset).toMatchObject({ cx: 1828800, cy: 1371600 })

    const sized = formatPicture(opened, 0, reset.elementId, {
      reset: true,
      size: { cx: 1828800, cy: 1828800 },
    })!
    expect(picture(sized.slide, sized.elementId).transform.offset.cy).toBe(1828800)
  })

  it('a pick that changes nothing leaves the picture byte for byte as it was, and not dirty', async () => {
    const { opened, id } = await deckWithPicture()
    const first = formatPicture(opened, 0, id, { lum: { bright: 0.2, contrast: 0 } })!
    const saved = await openPptx(await savePptx(opened))
    const slide = saved.deck.slides[0]!
    const el = (slide.elements as PictureElement[]).find((e) => e.lum)!
    const before = JSON.stringify(el)
    expect(first.elementId).toBeTruthy()

    expect(formatPicture(saved, 0, el.id, { lum: { bright: 0.2, contrast: 0 } })).toBeNull()
    expect(formatPicture(saved, 0, el.id, { recolor: null })).toBeNull()
    expect(
      formatPicture(saved, 0, el.id, { reset: true, lum: { bright: 0.2, contrast: 0 } }),
    ).toBeNull()
    expect(saved.deck.slides[0]).toBe(slide)
    expect(JSON.stringify(el)).toBe(before)
    expect(slide.structureDirty).toBeFalsy()
  })

  it('a picture inside AlternateContent is patched in the Fallback it is modelled from, and its Choice picture with it', async () => {
    const { opened, id } = await deckWithPicture()
    const own = picture(opened.deck.slides[0]!, id).anchor.originalXml
    const wrapped =
      '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
      `<mc:Choice Requires="p14">${own.replace('name="', 'name="Choice ')}</mc:Choice>` +
      `<mc:Fallback>${own}</mc:Fallback></mc:AlternateContent>`
    const added = appendRawElements(opened, 0, [wrapped])!
    const alt = picture(added.slide, added.elementIds[0]!)
    expect(alt.type).toBe('picture')

    const lit = formatPicture(opened, 0, alt.id, { lum: { bright: 0.2, contrast: 0 } })!
    const now = picture(lit.slide, lit.elementId)
    expect(now.lum).toEqual({ bright: 0.2, contrast: 0 })
    const [choice, fallback] = now.anchor.originalXml.split('<mc:Fallback>')
    expect(fallback).toContain('<a:lum bright="20000"/>')
    expect(choice).toContain('<a:lum bright="20000"/>')

    const styled = formatPicture(opened, 0, lit.elementId, {
      style: { prst: 'ellipse', softEdge: 112500 },
    })!
    const oval = picture(styled.slide, styled.elementId)
    expect(oval.presetGeometry).toBe('ellipse')
    expect(oval.softEdge).toBe(112500)
    expect(oval.anchor.originalXml.match(/<a:softEdge rad="112500"\/>/g)).toHaveLength(2)

    const before = oval.anchor.originalXml
    expect(formatPicture(opened, 0, oval.id, { lum: { bright: 0.2, contrast: 0 } })).toBeNull()
    expect(oval.anchor.originalXml).toBe(before)
  })

  it('reads the correction PowerPoint writes into imgProps, over an a:lum beside it', async () => {
    const { opened, id } = await deckWithPicture()
    const own = picture(opened.deck.slides[0]!, id).anchor.originalXml
    const ext =
      '<a:extLst><a:ext uri="{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}">' +
      '<a14:imgProps xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">' +
      '<a14:imgLayer><a14:imgEffect><a14:brightnessContrast bright="20000" contrast="-20000"/>' +
      '</a14:imgEffect></a14:imgLayer></a14:imgProps></a:ext></a:extLst>'
    const withBlip = (inner: string) =>
      own.replace(/<a:blip\b([^>]*?)(?:\/>|>[\s\S]*?<\/a:blip>)/, `<a:blip$1>${inner}</a:blip>`)
    const added = appendRawElements(opened, 0, [
      withBlip(ext),
      withBlip('<a:lum bright="-40000"/>' + ext),
      withBlip(ext.replace('/></a14:imgEffect>', '></a14:brightnessContrast></a14:imgEffect>')),
    ])!
    for (const elId of added.elementIds)
      expect(picture(added.slide, elId).lum).toEqual({ bright: 0.2, contrast: -0.2 })

    const lit = formatPicture(opened, 0, added.elementIds[0]!, {
      lum: { bright: -0.2, contrast: 0.4 },
    })!
    const now = picture(lit.slide, lit.elementId)
    expect(now.lum).toEqual({ bright: -0.2, contrast: 0.4 })
    expect(now.anchor.originalXml).toContain(
      '<a14:brightnessContrast bright="-20000" contrast="40000"/>',
    )
    expect(now.anchor.originalXml).not.toContain('<a:lum')

    // the paired form: corrected, reparsed, the value is the new one
    const pairedId = (lit.slide.elements as PictureElement[]).find((e) =>
      e.anchor?.originalXml.includes('</a14:brightnessContrast>'),
    )!.id
    const paired = formatPicture(opened, 0, pairedId, {
      lum: { bright: 0.4, contrast: 0 },
    })!
    const after = picture(paired.slide, paired.elementId)
    expect(after.lum).toEqual({ bright: 0.4, contrast: 0 })
    expect(after.anchor.originalXml).not.toContain('<a:lum')
  })

  it('a Choice that is not a picture is left alone', async () => {
    const { opened, id } = await deckWithPicture()
    const own = picture(opened.deck.slides[0]!, id).anchor.originalXml
    const choice =
      '<p:sp><p:nvSpPr><p:cNvPr id="90" name="Other"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm></p:spPr></p:sp>'
    const wrapped =
      '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
      `<mc:Choice Requires="p14">${choice}</mc:Choice><mc:Fallback>${own}</mc:Fallback></mc:AlternateContent>`
    const added = appendRawElements(opened, 0, [wrapped])!
    const r = formatPicture(opened, 0, added.elementIds[0]!, { recolor: { kind: 'grayscale' } })!
    const xml = picture(r.slide, r.elementId).anchor.originalXml
    expect(xml).toContain(`<mc:Choice Requires="p14">${choice}</mc:Choice>`)
    expect(xml.split('<mc:Fallback>')[1]).toContain('<a:grayscl/>')
  })

  it('refuses what is not a picture', async () => {
    const { opened } = await deckWithPicture()
    const other = opened.deck.slides[0]!.elements.find((e) => e.type !== 'picture')!
    expect(formatPicture(opened, 0, other.id, { recolor: { kind: 'sepia' } })).toBeNull()
  })
})

describe('alt text (<p:cNvPr descr>)', () => {
  it('is written, escaped, read back after a save, and removed when emptied', async () => {
    const { opened, id } = await deckWithPicture()
    const set = setElementNvProps(opened, 0, id, { descr: 'A "red" block & more' })!
    expect(elementAltText(picture(set.slide, set.elementId))).toBe('A "red" block & more')
    const again = await openPptx(await savePptx(opened))
    const saved = again.deck.slides[0]!.elements.find((e) => elementAltText(e))!
    expect(elementAltText(saved)).toBe('A "red" block & more')
    const cleared = setElementNvProps(again, 0, saved.id, { descr: '' })!
    expect(picture(cleared.slide, cleared.elementId).anchor.originalXml).not.toContain('descr=')
  })
})
