import { describe, it, expect } from 'vitest'
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { dirname, join } from 'node:path'
import {
  addPicture,
  formatPicture,
  formatPictures,
  groupElements,
  openPptx,
  originalPictureRid,
  patchPictureXml,
  pictureEffectBase,
  readImageEffects,
  savePptx,
} from '../src/index'
import type { GroupElement, PictureElement } from '../src/types'
import {
  validatePptx,
  newProblems,
  xmllintAvailable,
} from '../../../tools/ooxml-validate/validate-pptx.mjs'
import { editPictureSrcRect, replacePictureBytes } from '../src/index'

const here = dirname(fileURLToPath(import.meta.url))
const png = (b64: string) => Uint8Array.from(Buffer.from(b64, 'base64'))
const PNG_A = png(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
)
const BAKED =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='
const BAKED_2 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII='

const pic = (blip: string) =>
  '<p:pic><p:nvPicPr><p:cNvPr id="7" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
  `<p:blipFill>${blip}<a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
  '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm></p:spPr></p:pic>'

const LAYER = (effects: string) =>
  '<a:extLst><a:ext uri="{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}">' +
  '<a14:imgProps xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">' +
  `<a14:imgLayer r:embed="rId9">${effects}</a14:imgLayer></a14:imgProps></a:ext></a:extLst>`

async function deck(count = 1) {
  const opened = await openPptx(readFileSync(join(here, 'fixtures', '01_standard_business.pptx')))
  const ids = Array.from(
    { length: count },
    (_, i) =>
      addPicture(opened, opened.deck.slides[0]!, {
        bytes: PNG_A,
        ext: 'png',
        offset: { x: 914400 * (i + 1), y: 914400, cx: 1828800, cy: 1371600 },
      })!.id,
  )
  return { opened, ids }
}
const find = (slide: { elements: unknown[] }, id: string) =>
  (slide.elements as PictureElement[]).find((e) => e.id === id)!

describe('image effects in the fragment', () => {
  it('writes each effect in its own imgEffect, in the layer, and re-points the blip', () => {
    const out = patchPictureXml(pic('<a:blip r:embed="rId2"/>'), {
      imgEffects: {
        effects: { saturation: 2, colorTemp: 4700, artistic: { name: 'artisticBlur' } },
        blipRid: 'rId5',
        layerRid: 'rId6',
      },
    })!
    // the layer carries the effects and no image: PowerPoint removes a layer that is not JPEG XR.
    // The unchanged picture is named by this app's own extension, which PowerPoint keeps.
    expect(out).toContain(
      '<a:blip r:embed="rId5"><a:extLst><a:ext uri="{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}">' +
        '<a14:imgProps xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">' +
        '<a14:imgLayer><a14:imgEffect><a14:artisticBlur/></a14:imgEffect>' +
        '<a14:imgEffect><a14:colorTemperature colorTemp="4700"/></a14:imgEffect>' +
        '<a14:imgEffect><a14:saturation sat="200000"/></a14:imgEffect></a14:imgLayer></a14:imgProps></a:ext>' +
        '<a:ext uri="{6F8B7C1E-52D4-4B0A-9C3E-1D2F3A4B5C6D}">' +
        '<go:original xmlns:go="http://genspark.ai/office/drawing/2026/main" r:embed="rId6"/></a:ext></a:extLst></a:blip>',
    )
    expect(out).not.toMatch(/<a14:imgLayer\b[^>]*r:embed/)
    expect(originalPictureRid(out)).toBe('rId6')
    // a second pick keeps naming the same unchanged picture, and writes the pair once
    const again = patchPictureXml(out, {
      imgEffects: { effects: { saturation: 3 }, blipRid: 'rId7' },
    })!
    expect(again).toContain('<a14:imgLayer><a14:imgEffect><a14:saturation sat="300000"/>')
    expect(again.match(/<go:original\b/g)).toHaveLength(1)
    expect(originalPictureRid(again)).toBe('rId6')
    // PowerPoint re-saves the extension with an empty default namespace on the element
    const resaved = out.replace('<go:original xmlns:go=', '<go:original xmlns="" xmlns:go=')
    expect(originalPictureRid(resaved)).toBe('rId6')
    // taking the effects back takes both extensions away
    expect(patchPictureXml(out, { imgEffects: { effects: null, blipRid: 'rId6' } })).toBe(
      pic('<a:blip r:embed="rId6"/>'),
    )
    expect(readImageEffects(out)).toEqual({
      saturation: 2,
      colorTemp: 4700,
      artistic: { name: 'artisticBlur' },
    })
  })

  it('keeps the effects it does not set, and the other extensions of the blip', () => {
    const src = pic(
      `<a:blip r:embed="rId2">${LAYER(
        '<a14:imgEffect><a14:sharpenSoften amount="25000"/></a14:imgEffect>' +
          '<a14:imgEffect><a14:saturation sat="33000"/></a14:imgEffect>',
      ).replace(
        '</a:extLst>',
        '<a:ext uri="{28A0092B-C50C-407E-A947-70E740481C1C}"><a14:useLocalDpi xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" val="0"/></a:ext></a:extLst>',
      )}</a:blip>`,
    )
    const out = patchPictureXml(src, { imgEffects: { effects: { saturation: 4 } } })!
    expect(out).toContain('<a14:sharpenSoften amount="25000"/>')
    expect(out).toContain('<a14:saturation sat="400000"/>')
    expect(out).not.toContain('sat="33000"')
    // an older file of this app named the unchanged picture on the layer: it moves to the extension
    expect(out).toContain('<a14:imgLayer><a14:imgEffect><a14:sharpenSoften')
    expect(originalPictureRid(out)).toBe('rId9')
    expect(out).toContain('useLocalDpi')
  })

  it('a layer that takes over what the blip shows drops the effects burnt into it', () => {
    const src = pic(
      `<a:blip r:embed="rId2">${LAYER(
        '<a14:imgEffect><a14:artisticCement/></a14:imgEffect>' +
          '<a14:imgEffect><a14:brightnessContrast bright="20000"/></a14:imgEffect>',
      )}</a:blip>`,
    )
    const out = patchPictureXml(src, {
      imgEffects: { effects: { colorTemp: 8800 }, layerRid: 'rId12', burnIn: true },
    })!
    expect(out).not.toContain('artisticCement')
    expect(out).toContain('<a14:brightnessContrast bright="20000"/>')
    expect(out).toContain('<a14:imgLayer><a14:imgEffect><a14:colorTemperature colorTemp="8800"/>')
    expect(originalPictureRid(out)).toBe('rId12')
  })

  it('taking the last effect back removes the extension and its list', () => {
    const src = pic(
      `<a:blip r:embed="rId2">${LAYER('<a14:imgEffect><a14:saturation sat="0"/></a14:imgEffect>')}</a:blip>`,
    )
    expect(patchPictureXml(src, { imgEffects: { effects: null, blipRid: 'rId9' } })).toBe(
      pic('<a:blip r:embed="rId9"/>'),
    )
  })

  it('Set Transparent Color is a colour change to the same colour at no opacity', () => {
    const src = pic('<a:blip r:embed="rId2"/>')
    const out = patchPictureXml(src, { transparent: '#ffffff' })!
    expect(out).toContain(
      '<a:clrChange><a:clrFrom><a:srgbClr val="FFFFFF"/></a:clrFrom>' +
        '<a:clrTo><a:srgbClr val="FFFFFF"><a:alpha val="0"/></a:srgbClr></a:clrTo></a:clrChange>',
    )
    expect(patchPictureXml(out, { transparent: null })).toBe(src)
  })
})

describe('image effects on a deck', () => {
  it('the baked image becomes the blip, the first image the layer; both survive a save', async () => {
    const { opened, ids } = await deck()
    const before = find(opened.deck.slides[0]!, ids[0]!).mediaRef
    const r = formatPicture(opened, 0, ids[0]!, {
      imageEffects: { saturation: 2 },
      baked: { base64: BAKED, ext: 'png' },
    })!
    const now = find(r.slide, r.elementId)
    expect(now.imgEffects).toEqual({ saturation: 2 })
    expect(now.layerRef).toBe(before)
    expect(now.mediaRef).not.toBe(before)
    expect(pictureEffectBase(now)).toEqual({ path: before, burnIn: false })
    const again = await openPptx(await savePptx(opened))
    const saved = (again.deck.slides[0]!.elements as PictureElement[]).find((e) => e.imgEffects)!
    expect(saved.layerRef).toBe(before)
    expect(Buffer.from(again.archive.readBytes(saved.mediaRef)!).toString('base64')).toBe(BAKED)
    // both images are ordinary image parts: PowerPoint reads a layer relationship as JPEG XR
    const rels = again.archive.readText('ppt/slides/_rels/slide1.xml.rels')!
    expect(rels).not.toContain('relationships/hdphoto')
    const slideXml = again.archive.readText('ppt/slides/slide1.xml')!
    const rid = originalPictureRid(slideXml)!
    expect(rels).toMatch(
      new RegExp(
        `<Relationship Id="${rid}" Type="[^"]*/relationships/image" Target="\\.\\./media/`,
      ),
    )
    expect(slideXml).toContain('<a14:imgLayer><a14:imgEffect><a14:saturation sat="200000"/>')
    expect(saved.layerBurnt).toBeUndefined()
  })

  it('an older file of this app, its layer naming a PNG, is read and rewritten in the new form', async () => {
    const { opened, ids } = await deck()
    const slide = opened.deck.slides[0]!
    const el = find(slide, ids[0]!)
    const original = el.mediaRef
    opened.archive.entries.set('ppt/media/k-baked.png', Buffer.from(BAKED, 'base64'))
    const relsPath = 'ppt/slides/_rels/slide1.xml.rels'
    opened.archive.entries.set(
      relsPath,
      Buffer.from(
        opened.archive
          .readText(relsPath)!
          .replace(
            '</Relationships>',
            '<Relationship Id="rId900" Type="http://schemas.microsoft.com/office/2007/relationships/hdphoto" Target="../media/' +
              original.slice('ppt/media/'.length) +
              '"/><Relationship Id="rId901" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/k-baked.png"/></Relationships>',
          ),
      ),
    )
    el.anchor.originalXml = el.anchor.originalXml.replace(
      /<a:blip\b[^>]*\/>/,
      `<a:blip r:embed="rId901">${LAYER('<a14:imgEffect><a14:saturation sat="200000"/></a14:imgEffect>').replace('rId9', 'rId900')}</a:blip>`,
    )
    slide.structureDirty = true
    const reopened = await openPptx(await savePptx(opened))
    const old = (reopened.deck.slides[0]!.elements as PictureElement[]).find((e) => e.imgEffects)!
    expect(old.layerRef).toBe(original)
    expect(pictureEffectBase(old)).toEqual({ path: original, burnIn: false })

    const r = formatPicture(reopened, 0, old.id, {
      imageEffects: { saturation: 3 },
      baked: { base64: BAKED_2, ext: 'png' },
    })!
    const now = find(r.slide, r.elementId)
    expect(now.layerRef).toBe(original)
    expect(now.anchor.originalXml).not.toMatch(/<a14:imgLayer\b[^>]*r:embed/)
    const saved = await openPptx(await savePptx(reopened))
    expect(saved.archive.readText(relsPath)).not.toContain('relationships/hdphoto')
    expect(saved.archive.entries.has('ppt/media/k-baked.png')).toBe(false)
  })

  it('a layer that names no image, and no unchanged picture beside it: the effects are in the picture', async () => {
    const { opened, ids } = await deck()
    const slide = opened.deck.slides[0]!
    const el = find(slide, ids[0]!)
    el.anchor.originalXml = el.anchor.originalXml.replace(
      /<a:blip\b([^>]*)\/>/,
      (_m, attrs: string) =>
        `<a:blip${attrs}>${LAYER('<a14:imgEffect><a14:saturation sat="200000"/></a14:imgEffect>').replace(' r:embed="rId9"', '')}</a:blip>`,
    )
    slide.structureDirty = true
    const reopened = await openPptx(await savePptx(opened))
    const burnt = (reopened.deck.slides[0]!.elements as PictureElement[]).find((e) => e.layerBurnt)!
    expect(burnt.layerRef).toBeUndefined()
    // nothing to go back to: the next effect starts from the picture as it shows
    expect(pictureEffectBase(burnt)).toEqual({ path: burnt.mediaRef, burnIn: true })
    const shown = burnt.mediaRef
    const r = formatPicture(reopened, 0, burnt.id, {
      imageEffects: { colorTemp: 8800 },
      baked: { base64: BAKED_2, ext: 'png' },
    })!
    const now = find(r.slide, r.elementId)
    expect(now.layerRef).toBe(shown)
    expect(now.layerBurnt).toBeUndefined()
    expect(now.imgEffects).toEqual({ colorTemp: 8800 })
  })

  it('a second pick works from the layer again, and the superseded image leaves the package', async () => {
    const { opened, ids } = await deck()
    let r = formatPicture(opened, 0, ids[0]!, {
      imageEffects: { saturation: 2 },
      baked: { base64: BAKED, ext: 'png' },
    })!
    const first = find(r.slide, r.elementId)
    r = formatPicture(opened, 0, r.elementId, {
      imageEffects: { saturation: 2, colorTemp: 5300 },
      baked: { base64: BAKED_2, ext: 'png' },
    })!
    const second = find(r.slide, r.elementId)
    expect(second.layerRef).toBe(first.layerRef)
    expect(second.imgEffects).toEqual({ saturation: 2, colorTemp: 5300 })
    expect(opened.archive.entries.has(first.mediaRef)).toBe(false)
  })

  it('taking the effects back shows the layer image again and drops the baked one', async () => {
    const { opened, ids } = await deck()
    const before = find(opened.deck.slides[0]!, ids[0]!).mediaRef
    let r = formatPicture(opened, 0, ids[0]!, {
      imageEffects: { artistic: { name: 'artisticPhotocopy' } },
      baked: { base64: BAKED, ext: 'png' },
    })!
    const baked = find(r.slide, r.elementId).mediaRef
    r = formatPicture(opened, 0, r.elementId, { imageEffects: null })!
    const now = find(r.slide, r.elementId)
    expect(now.mediaRef).toBe(before)
    expect(now.layerRef).toBeUndefined()
    expect(now.imgEffects).toBeUndefined()
    expect(now.anchor.originalXml).not.toContain('imgProps')
    expect(now.anchor.originalXml).not.toContain('go:original')
    expect(now.anchor.originalXml).toMatch(/<a:blip r:embed="rId\d+"\/>/)
    expect(opened.archive.entries.has(baked)).toBe(false)
  })

  it('Reset Picture takes the image effects and the transparent colour back', async () => {
    const { opened, ids } = await deck()
    const before = find(opened.deck.slides[0]!, ids[0]!).mediaRef
    let r = formatPicture(opened, 0, ids[0]!, {
      imageEffects: { saturation: 0 },
      baked: { base64: BAKED, ext: 'png' },
      transparent: '#FFFFFF',
    })!
    expect(find(r.slide, r.elementId).clrChange).toEqual({ from: '#FFFFFF', to: '#FFFFFF00' })
    r = formatPicture(opened, 0, r.elementId, { reset: true })!
    const now = find(r.slide, r.elementId)
    expect(now.mediaRef).toBe(before)
    expect(now.imgEffects).toBeUndefined()
    expect(now.clrChange).toBeUndefined()
  })

  it('a layer this app cannot decode is replaced by the picture as it shows', async () => {
    const { opened, ids } = await deck()
    const slide = opened.deck.slides[0]!
    const el = find(slide, ids[0]!)
    opened.archive.entries.set('ppt/media/hdphoto1.wdp', Buffer.from('not decodable'))
    const rels = opened.archive.readText('ppt/slides/_rels/slide1.xml.rels')!
    opened.archive.entries.set(
      'ppt/slides/_rels/slide1.xml.rels',
      Buffer.from(
        rels.replace(
          '</Relationships>',
          '<Relationship Id="rId900" Type="http://schemas.microsoft.com/office/2007/relationships/hdphoto" Target="../media/hdphoto1.wdp"/></Relationships>',
        ),
      ),
    )
    el.anchor.originalXml = el.anchor.originalXml.replace(
      /<a:blip\b([^>]*)\/>/,
      (_m, attrs: string) =>
        `<a:blip${attrs}>${LAYER('<a14:imgEffect><a14:artisticCement/></a14:imgEffect>').replace('rId9', 'rId900')}</a:blip>`,
    )
    slide.structureDirty = true
    const shown = el.mediaRef
    const r = formatPictures(opened, 0, [{ elementId: el.id }], {
      imageEffects: { saturation: 3 },
      baked: { base64: BAKED, ext: 'png' },
    })!
    const now = find(r.slide, r.targets[0]!.elementId)
    expect(now.layerRef).toBe(shown)
    expect(now.imgEffects).toEqual({ saturation: 3 })
    expect(opened.archive.entries.has('ppt/media/hdphoto1.wdp')).toBe(false)
  })

  it('several pictures and a picture inside a group take one pick, each with its own image', async () => {
    const { opened, ids } = await deck(3)
    const grouped = groupElements(opened, 0, [ids[1]!, ids[2]!])!
    const slide = opened.deck.slides[0]!
    const grp = slide.elements.find((e) => e.id === grouped.groupId) as GroupElement
    const member = grp.children.find((c) => c.type === 'picture')!
    // grouping reparsed the slide: the lone picture has a new id
    const single = slide.elements.find((e) => e.type === 'picture')!
    const r = formatPictures(
      opened,
      0,
      [
        { elementId: single.id, baked: { base64: BAKED, ext: 'png' } },
        { elementId: member.id, groupId: grp.id, baked: { base64: BAKED_2, ext: 'png' } },
      ],
      { imageEffects: { colorTemp: 11200 }, recolor: { kind: 'grayscale' } },
    )!
    expect(r.targets).toHaveLength(2)
    expect(r.targets[1]!.groupId).toBeDefined()
    const top = find(r.slide, r.targets[0]!.elementId)
    const newGrp = r.slide.elements.find((e) => e.id === r.targets[1]!.groupId) as GroupElement
    const inner = newGrp.children.find((c) => c.id === r.targets[1]!.elementId) as PictureElement
    for (const p of [top, inner]) {
      expect(p.imgEffects).toEqual({ colorTemp: 11200 })
      expect(p.duotone).toEqual(['#000000', '#FFFFFF'])
    }
    expect(top.mediaRef).not.toBe(inner.mediaRef)
    const again = await openPptx(await savePptx(opened))
    expect(JSON.stringify(again.deck.slides[0]!.elements).match(/"colorTemp":11200/g)).toHaveLength(
      2,
    )
  })

  it('Crop to Shape changes the frame alone', async () => {
    const { opened, ids } = await deck()
    const r = formatPicture(opened, 0, ids[0]!, { geometry: 'ellipse' })!
    expect(find(r.slide, r.elementId).presetGeometry).toBe('ellipse')
    expect(formatPicture(opened, 0, r.elementId, { geometry: 'no-such-shape' })).toBeNull()
  })
})

describe('what the picture edits leave in the file', () => {
  it.skipIf(!xmllintAvailable() && !process.env.CI)(
    'image effects, a transparent colour, a style and a crop past the image add no schema violation',
    async () => {
      const { opened, ids } = await deck()
      const base = await savePptx(opened)
      let r = formatPicture(opened, 0, ids[0]!, {
        imageEffects: {
          saturation: 3,
          colorTemp: 8800,
          artistic: { name: 'artisticGlass', trans: 0.2 },
        },
        baked: { base64: BAKED, ext: 'png' },
        transparent: '#00FF00',
        recolor: { kind: 'custom', color: '#336699' },
        lum: { bright: 0.2, contrast: 0 },
      })!
      r = formatPicture(opened, 0, r.elementId, {
        style: {
          prst: 'rect',
          outline: { w: 88900, color: '#000000', cap: 'sq', cmpd: 'thickThin' },
          shadow: { color: '#000000', blurRad: 76200, dist: 0, dirDeg: 0, inner: true },
        },
      })!
      editPictureSrcRect(r.slide, r.elementId, { l: 0, r: 0, t: -0.5, b: -0.5 })
      const saved = await savePptx(opened)
      const xml = (await openPptx(saved)).archive.readText('ppt/slides/slide1.xml')!
      expect(xml).toContain('<a:srcRect t="-50000" b="-50000"/>')
      expect(xml).toContain('<a14:artisticGlass trans="20000"/>')
      expect(newProblems(await validatePptx(base), await validatePptx(saved))).toEqual([])
    },
  )

  it("a new image takes the old one's layer and effects away with it", async () => {
    const { opened, ids } = await deck()
    const r = formatPicture(opened, 0, ids[0]!, {
      imageEffects: { saturation: 2 },
      baked: { base64: BAKED, ext: 'png' },
    })!
    const el = find(r.slide, r.elementId)
    const layer = el.layerRef!
    expect(replacePictureBytes(opened, r.slide, el.id, png(BAKED_2), 'png')).toBe(true)
    expect(el.anchor.originalXml).not.toContain('imgProps')
    expect(el.layerRef).toBeUndefined()
    expect(el.imgEffects).toBeUndefined()
    expect(opened.archive.entries.has(layer)).toBe(false)
  })

  it('a resampled picture keeps its effects, with the layer kept or swapped', async () => {
    const { opened, ids } = await deck()
    const r = formatPicture(opened, 0, ids[0]!, {
      imageEffects: { saturation: 2 },
      baked: { base64: BAKED, ext: 'png' },
    })!
    const el = find(r.slide, r.elementId)
    const layer = el.layerRef!
    expect(
      replacePictureBytes(opened, r.slide, el.id, png(BAKED_2), 'png', {
        keepSrcRect: true,
        layer: 'keep',
      }),
    ).toBe(true)
    expect(el.layerRef).toBe(layer)
    expect(el.imgEffects).toEqual({ saturation: 2 })
    expect(readImageEffects(el.anchor.originalXml)).toEqual({ saturation: 2 })
    expect(opened.archive.entries.has(layer)).toBe(true)

    const small = png(BAKED)
    expect(
      replacePictureBytes(opened, r.slide, el.id, png(BAKED_2), 'png', {
        layer: { bytes: small, ext: 'png' },
      }),
    ).toBe(true)
    expect(el.layerRef).not.toBe(layer)
    expect(opened.archive.entries.has(layer)).toBe(false)
    const again = await openPptx(await savePptx(opened))
    const back = again.deck.slides[0]!.elements.find(
      (e) => e.type === 'picture' && (e as PictureElement).imgEffects,
    ) as PictureElement
    expect(back.imgEffects).toEqual({ saturation: 2 })
    expect([...again.archive.readBytes(back.layerRef!)!]).toEqual([...small])
    expect(pictureEffectBase(back)).toEqual({ path: back.layerRef, burnIn: false })
  })
})

describe('More Variations custom recolor (#3520)', () => {
  it('maps dark pixels to the chosen colour so black icons are recoloured', async () => {
    const { opened, ids } = await deck()
    const r = formatPicture(opened, 0, ids[0]!, {
      recolor: { kind: 'custom', color: '#336699' },
    })!
    expect(find(r.slide, r.elementId).duotone).toEqual(['#336699', '#FFFFFF'])
    const saved = await savePptx(opened)
    const xml = (await openPptx(saved)).archive.readText('ppt/slides/slide1.xml')!
    expect(xml).toContain(
      '<a:duotone><a:srgbClr val="336699"/><a:srgbClr val="FFFFFF"/></a:duotone>',
    )
    const again = await openPptx(saved)
    expect(
      (again.deck.slides[0]!.elements.find((e) => e.type === 'picture') as PictureElement).duotone,
    ).toEqual(['#336699', '#FFFFFF'])
  })
})
