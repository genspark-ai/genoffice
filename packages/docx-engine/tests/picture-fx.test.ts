import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { NEW_PICTURE_TOKEN_PREFIX, parseDocx, patchImageParagraphXml, saveDocx } from '../src/index'
import {
  applyPictureOps,
  buildSpec,
  EMPTY_PICTURE_FORMAT,
  formatKey,
  Img,
  needsEffectRendering,
  pictureEffectExtent,
  PICTURE_STYLE_PRESETS,
  pictureFormatOf,
  pictureFormatState,
  renderPicture,
  schemeColors,
  writePictureFormat,
  type PictureFormat,
} from '../src/picture-fx'
import { buildDocx, TINY_PNG_BASE64 } from './helpers/build-docx'
import { xmlProblem } from './helpers/strict-xml'

const NS =
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'

const EXT_W = 1524000
const EXT_H = 1143000

function drawing(spPr = '', blip = ''): string {
  return (
    `<wp:inline ${NS}><wp:extent cx="${EXT_W}" cy="${EXT_H}"/><wp:docPr id="1" name="Picture 1"/>` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="p.png"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="rId5">${blip}</a:blip><a:srcRect/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${EXT_W}" cy="${EXT_H}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${spPr}</pic:spPr>` +
    `</pic:pic></a:graphicData></a:graphic></wp:inline>`
  )
}

const apply = (xml: string, ...ops: Parameters<typeof applyPictureOps>[1]): string => {
  const f = applyPictureOps(pictureFormatOf(xml) ?? EMPTY_PICTURE_FORMAT, ops)
  return writePictureFormat(xml, f)
}

const spPrOf = (xml: string) => /<pic:spPr>([\s\S]*?)<\/pic:spPr>/.exec(xml)![1]!
const tagOrder = (xml: string) => [...xml.matchAll(/<(a:[A-Za-z0-9]+)/g)].map((m) => m[1])

/** a 40 × 30 picture: left half red, right half white */
function testImage(): Img {
  const w = 40
  const h = 30
  const data = new Uint8ClampedArray(w * h * 4)
  for (let i = 0; i < w * h; i++) {
    const red = i % w < w / 2
    data.set(red ? [220, 30, 30, 255] : [255, 255, 255, 255], i * 4)
  }
  return Img.fromRgba8(w, h, data)
}

function render(f: PictureFormat, frame: Partial<Parameters<typeof buildSpec>[2]> = {}) {
  const spec = buildSpec(
    testImage(),
    f,
    { extW: 381000, extH: 285750, ...frame },
    schemeColors(null),
    { withImgEffects: true },
  )
  return renderPicture(spec, 96 / 914400)
}

const pixel = (img: Img, x: number, y: number) => {
  const i = (y * img.w + x) * 4
  const a = img.pix[i + 3]!
  return a > 0 ? [img.pix[i]! / a, img.pix[i + 1]! / a, img.pix[i + 2]! / a, a] : [0, 0, 0, 0]
}

describe('picture format model', () => {
  it('reads picture formatting and writes it back unchanged', () => {
    const xml = drawing(
      '<a:ln w="88900" cap="sq"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:miter lim="800000"/></a:ln>' +
        '<a:effectLst><a:outerShdw blurRad="55000" dist="18000" dir="5400000" algn="tl" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw></a:effectLst>',
      '<a:grayscl/>',
    )
    const f = pictureFormatOf(xml)!
    expect(f.ln).not.toBeNull()
    expect(f.effectLst?.c.map((e) => e.n)).toEqual(['a:outerShdw'])
    expect(f.blipFx.map((e) => e.n)).toEqual(['a:grayscl'])
    const again = pictureFormatOf(writePictureFormat(xml, f))!
    expect(formatKey(again)).toBe(formatKey(f))
  })

  it('keeps the transform and fills, and writes spPr children in schema order', () => {
    const xml = apply(
      drawing(),
      { op: 'bevel', index: 2 },
      { op: 'reflection', index: 0 },
      { op: 'shadow', kind: 'outer', index: 1 },
      { op: 'lineColor', color: '2F5597' },
    )
    const sp = spPrOf(xml)
    expect(sp.startsWith('<a:xfrm>')).toBe(true)
    const top = tagOrder(sp).filter((t) =>
      ['a:xfrm', 'a:prstGeom', 'a:ln', 'a:effectLst', 'a:scene3d', 'a:sp3d'].includes(t!),
    )
    expect(top).toEqual(['a:xfrm', 'a:prstGeom', 'a:ln', 'a:effectLst', 'a:scene3d', 'a:sp3d'])
    // inside the effect list the shadow comes before the reflection
    const effects = /<a:effectLst>([\s\S]*?)<\/a:effectLst>/.exec(sp)![1]!
    expect(effects.indexOf('<a:outerShdw')).toBeLessThan(effects.indexOf('<a:reflection'))
    expect(xmlProblem(xml)).toBeNull()
  })

  it('applies every picture style as well-formed XML', () => {
    for (let i = 0; i < PICTURE_STYLE_PRESETS.length; i++) {
      const xml = apply(drawing(), { op: 'style', index: i })
      expect(xmlProblem(xml), `style ${i}`).toBeNull()
      expect(pictureFormatOf(xml)!.ln, `style ${i}`).not.toBeNull()
    }
  })

  it('replaces one effect of a kind and removes it with none', () => {
    let xml = apply(drawing(), { op: 'shadow', kind: 'outer', index: 0 })
    xml = apply(xml, { op: 'shadow', kind: 'inner', index: 0 })
    expect(spPrOf(xml)).not.toContain('outerShdw')
    expect(spPrOf(xml)).toContain('innerShdw')
    xml = apply(xml, { op: 'shadow', kind: 'none' })
    expect(spPrOf(xml)).not.toContain('Shdw')
    expect(spPrOf(xml)).not.toContain('<a:effectLst')
  })

  it('writes corrections and artistic effects as an a14 picture layer', () => {
    const f = applyPictureOps(EMPTY_PICTURE_FORMAT, [
      { op: 'brightContrast', bright: 0.2, contrast: -0.4 },
      { op: 'artistic', kind: 'artisticPencilSketch' },
    ])
    f.layerEmbed = 'rId9'
    const xml = writePictureFormat(drawing(), f)
    expect(xml).toContain('<a14:imgLayer r:embed="rId9">')
    // artistic effects come first, in schema order
    expect(xml.indexOf('artisticPencilSketch')).toBeLessThan(xml.indexOf('brightnessContrast'))
    expect(xml).toContain('bright="20000" contrast="-40000"')
    expect(xmlProblem(xml)).toBeNull()
    const st = pictureFormatState(pictureFormatOf(xml))
    expect(st.bright).toBeCloseTo(0.2)
    expect(st.contrast).toBeCloseTo(-0.4)
    expect(st.artistic).toBe('artisticPencilSketch')
  })

  it('reports the state the galleries highlight', () => {
    const st = pictureFormatState(
      applyPictureOps(EMPTY_PICTURE_FORMAT, [
        { op: 'sharpen', value: 0.25 },
        { op: 'saturation', value: 2 },
        { op: 'temperature', value: 8800 },
        { op: 'transparency', value: 0.3 },
        { op: 'recolor', kind: 'sepia' },
        { op: 'glow', index: 1, slot: 'accent2' },
        { op: 'camera', preset: 'perspectiveLeft' },
      ]),
    )
    expect(st).toMatchObject({
      sharpen: 0.25,
      saturation: 2,
      temperature: 8800,
      recolor: 'sepia',
      hasGlow: true,
      camera: 'perspectiveLeft',
    })
    expect(st.transparency).toBeCloseTo(0.3)
  })

  it('resets the formatting but keeps a removed background', () => {
    const f = applyPictureOps(EMPTY_PICTURE_FORMAT, [
      { op: 'style', index: 4 },
      { op: 'recolor', kind: 'grayscale' },
      { op: 'saturation', value: 0 },
    ])
    f.imgEffects.push({ n: 'a14:backgroundRemoval', a: [['t', '0']], c: [] })
    const r = applyPictureOps(f, [{ op: 'reset' }])
    expect(r.ln).toBeNull()
    expect(r.effectLst).toBeNull()
    expect(r.blipFx).toEqual([])
    expect(r.imgEffects.map((e) => e.n)).toEqual(['a14:backgroundRemoval'])
  })

  it('tells when the plain picture path cannot show the formatting', () => {
    expect(needsEffectRendering(EMPTY_PICTURE_FORMAT)).toBe(false)
    expect(
      needsEffectRendering(
        applyPictureOps(EMPTY_PICTURE_FORMAT, [{ op: 'recolor', kind: 'grayscale' }]),
      ),
    ).toBe(false)
    expect(
      needsEffectRendering(applyPictureOps(EMPTY_PICTURE_FORMAT, [{ op: 'softEdge', index: 1 }])),
    ).toBe(true)
    expect(
      needsEffectRendering(
        applyPictureOps(EMPTY_PICTURE_FORMAT, [{ op: 'geometry', prst: 'ellipse' }]),
      ),
    ).toBe(true)
  })
})

describe('picture renderer', () => {
  it('draws a plain picture at its extent, centred', () => {
    const r = render(EMPTY_PICTURE_FORMAT)
    // 40 × 30 px at 96 dpi, plus the padding round the box
    expect(r.img.w).toBe(40)
    expect(r.img.h).toBe(30)
    expect(r.offX).toBeCloseTo(-20)
    expect(r.offY).toBeCloseTo(-15)
    const [red, g, b] = pixel(r.img, 5, 15)
    expect(red).toBeGreaterThan(0.8)
    expect(g).toBeLessThan(0.2)
    expect(b).toBeLessThan(0.2)
  })

  it('applies colour effects', () => {
    const r = render(applyPictureOps(EMPTY_PICTURE_FORMAT, [{ op: 'recolor', kind: 'grayscale' }]))
    const [red, g, b] = pixel(r.img, 5, 15)
    expect(Math.abs(red! - g!)).toBeLessThan(0.01)
    expect(Math.abs(g! - b!)).toBeLessThan(0.01)
    const t = render(applyPictureOps(EMPTY_PICTURE_FORMAT, [{ op: 'transparency', value: 0.5 }]))
    expect(pixel(t.img, 5, 15)[3]).toBeCloseTo(0.5, 2)
  })

  it('grows the bitmap for a shadow below and to the right', () => {
    const r = render(
      applyPictureOps(EMPTY_PICTURE_FORMAT, [{ op: 'shadow', kind: 'outer', index: 0 }]),
    )
    expect(r.offX + r.img.w).toBeGreaterThan(21)
    expect(r.offY + r.img.h).toBeGreaterThan(16)
  })

  it('draws a reflection under the picture', () => {
    const r = render(applyPictureOps(EMPTY_PICTURE_FORMAT, [{ op: 'reflection', index: 4 }]))
    expect(r.offY + r.img.h).toBeGreaterThan(20)
  })

  it('crops to an ellipse', () => {
    const r = render(applyPictureOps(EMPTY_PICTURE_FORMAT, [{ op: 'geometry', prst: 'ellipse' }]))
    expect(pixel(r.img, 0, 0)[3]).toBe(0)
    expect(pixel(r.img, 20, 15)[3]).toBeCloseTo(1)
  })

  it('turns the picture with a 3-D camera', () => {
    const flat = render(EMPTY_PICTURE_FORMAT)
    const r = render(
      applyPictureOps(EMPTY_PICTURE_FORMAT, [
        { op: 'cameraRotation', x: 60, y: 0, z: 0, perspective: 0 },
      ]),
    )
    // seen at 60° the picture is half as wide
    expect(r.img.w).toBeLessThan(flat.img.w * 0.6)
    expect(r.img.h).toBe(flat.img.h)
  })

  it('applies an artistic effect', () => {
    const r = render(
      applyPictureOps(EMPTY_PICTURE_FORMAT, [{ op: 'artistic', kind: 'artisticPencilGrayscale' }]),
    )
    const [red, g] = pixel(r.img, 5, 15)
    expect(Math.abs(red! - g!)).toBeLessThan(0.02)
  })
})

describe('saving picture formatting', () => {
  const PICTURE =
    '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="685800"/><wp:docPr id="1" name="Picture 1"/>' +
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill><a:blip r:embed="rId10"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
    '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="685800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>' +
    '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'

  it('reads no formatting from a plain picture', async () => {
    const doc = await parseDocx(await buildDocx({ bodyXml: PICTURE, withImage: true }))
    expect(doc.blocks[0]!.type).toBe('image')
    expect(doc.blocks[0]!.pictureFormat).toBeUndefined()
  })

  it('reads a legacy effectDag as the effect list and writes only effectLst after an edit', () => {
    const xml = drawing(
      '<a:effectDag><a:outerShdw blurRad="50800" dist="38100" dir="2700000"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw></a:effectDag>',
    )
    const f = pictureFormatOf(xml)!
    expect(f.effectLst?.c.map((e) => e.n)).toEqual(['a:outerShdw'])
    const out = apply(xml, { op: 'glow', index: 2 })
    expect(out).toContain('<a:effectLst>')
    expect(out).not.toContain('a:effectDag')
    expect(spPrOf(out).indexOf('<a:effectLst>')).toBeGreaterThan(-1)
  })

  it('keeps the rest of a:sp3d when the top bevel changes', () => {
    const xml = drawing(
      '<a:sp3d contourW="6350" prstMaterial="metal"><a:bevelT w="101600" h="50800" prst="hardEdge"/><a:bevelB w="25400" h="12700" prst="circle"/><a:contourClr><a:srgbClr val="FF0000"/></a:contourClr></a:sp3d>',
    )
    const out = apply(xml, { op: 'bevel', index: 2 })
    expect(spPrOf(out)).toContain('<a:sp3d contourW="6350" prstMaterial="metal">')
    expect(spPrOf(out)).toContain('<a:bevelB w="25400" h="12700" prst="circle"/>')
    expect(spPrOf(out)).toContain('<a:contourClr><a:srgbClr val="FF0000"/></a:contourClr>')
    expect(spPrOf(out)).toContain('<a:bevelT prst="cross"/>')
    expect(spPrOf(out)).not.toContain('prst="hardEdge"')
  })

  it('writes styles, effect extent, corrected bytes and the original layer, and reads them back', async () => {
    const parsed = await parseDocx(await buildDocx({ bodyXml: PICTURE, withImage: true }))
    const image = parsed.blocks[0]!
    const blipToken = `${NEW_PICTURE_TOKEN_PREFIX}901`
    const layerToken = `${NEW_PICTURE_TOKEN_PREFIX}902`
    const format = applyPictureOps(EMPTY_PICTURE_FORMAT, [
      { op: 'style', index: 3 },
      { op: 'brightContrast', bright: 0.2, contrast: 0 },
    ])
    format.layerEmbed = layerToken
    const effectExtent = pictureEffectExtent(format, { extW: 914400, extH: 685800 })
    const saved = await saveDocx(
      parsed,
      [
        {
          kind: 'xml',
          docxIndex: image.docxIndex!,
          xml: patchImageParagraphXml(image.originalXml!, {
            pictureFormat: format,
            blipRId: blipToken,
            effectExtent,
          }),
        },
      ],
      {
        newPictures: {
          [blipToken]: { base64: TINY_PNG_BASE64, mime: 'image/png' },
          [layerToken]: { base64: TINY_PNG_BASE64, mime: 'image/png' },
        },
      },
    )
    const zip = await JSZip.loadAsync(saved)
    const docXml = await zip.file('word/document.xml')!.async('string')
    const rels = await zip.file('word/_rels/document.xml.rels')!.async('string')
    expect(docXml).not.toContain(NEW_PICTURE_TOKEN_PREFIX)
    expect(xmlProblem(docXml)).toBeNull()
    const layerRId = /<a14:imgLayer r:embed="([^"]+)"/.exec(docXml)![1]!
    const blipRId = /<a:blip r:embed="([^"]+)"/.exec(docXml)![1]!
    expect(blipRId).not.toBe('rId10')
    // the layer is a PNG picture: an image relationship, not an HD Photo one
    expect(rels).toMatch(new RegExp(`Id="${layerRId}" Type="[^"]*/relationships/image"`))
    expect(rels).not.toContain('relationships/hdphoto')
    expect(rels).toMatch(new RegExp(`Id="${blipRId}" Type="[^"]*/relationships/image"`))
    expect(effectExtent.r + effectExtent.b).toBeGreaterThan(0)
    expect(docXml).toContain(`<wp:effectExtent l="${effectExtent.l}" t="${effectExtent.t}"`)

    const reread = await parseDocx(saved)
    const f = reread.blocks[0]!.pictureFormat!
    expect(f).toBeDefined()
    expect(f.effectLst?.c.map((e) => e.n)).toEqual(['a:outerShdw'])
    expect(pictureFormatState(f).bright).toBeCloseTo(0.2)
    expect(f.layerEmbed).toBe(layerRId)
  })
})
