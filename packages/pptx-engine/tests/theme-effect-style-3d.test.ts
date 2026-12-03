/**
 * A shape that refers to a theme effect style takes that style's scene3d and sp3d, the way
 * it takes its shadow: "Intense Effect" shapes under an Office 2007 theme are bevelled.
 * What the shape carries itself replaces the style's, the scene and the 3-D format each on
 * its own.
 */
import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { parseSlide } from '../src/parse'
import { parseTheme } from '../src/theme'
import type { TextElement } from '../src/types'

const SCENE =
  '<a:scene3d><a:camera prst="orthographicFront"><a:rot lat="0" lon="0" rev="0"/></a:camera>' +
  '<a:lightRig rig="threePt" dir="t"><a:rot lat="0" lon="0" rev="1200000"/></a:lightRig></a:scene3d>'
const SP3D =
  '<a:sp3d extrusionH="12700" prstMaterial="plastic"><a:bevelT w="63500" h="25400"/>' +
  '<a:extrusionClr><a:schemeClr val="phClr"/></a:extrusionClr></a:sp3d>'
const theme = parseTheme(
  '<?xml version="1.0"?><a:theme xmlns:a="a" name="T"><a:themeElements>' +
    '<a:clrScheme name="c"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>' +
    '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>' +
    '<a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>' +
    '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>' +
    '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>' +
    '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>' +
    '<a:fontScheme name="f"><a:majorFont><a:latin typeface="Calibri"/></a:majorFont>' +
    '<a:minorFont><a:latin typeface="Calibri"/></a:minorFont></a:fontScheme>' +
    '<a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>' +
    '<a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>' +
    '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle>' +
    // a scene alone: a 3-D format without a camera is nothing to draw
    '<a:effectStyle><a:effectLst/><a:sp3d><a:bevelT/></a:sp3d></a:effectStyle>' +
    '<a:effectStyle><a:effectLst><a:outerShdw blurRad="40000" dist="23000" dir="5400000" rotWithShape="0">' +
    '<a:srgbClr val="000000"><a:alpha val="35000"/></a:srgbClr></a:outerShdw></a:effectLst>' +
    `${SCENE}${SP3D}</a:effectStyle></a:effectStyleLst>` +
    '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>' +
    '</a:fmtScheme></a:themeElements></a:theme>',
)

const shape = (effectIdx: number, spPrExtra = '') =>
  parseSlide({
    path: 'ppt/slides/slide1.xml',
    slideXml:
      '<?xml version="1.0"?><p:sld xmlns:p="p" xmlns:a="a" xmlns:r="r"><p:cSld><p:spTree>' +
      '<p:nvGrpSpPr/><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="1000"/></a:xfrm>' +
      `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${spPrExtra}</p:spPr>` +
      '<p:style><a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef>' +
      '<a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef>' +
      `<a:effectRef idx="${effectIdx}"><a:schemeClr val="accent2"/></a:effectRef>` +
      '<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style></p:sp>' +
      '</p:spTree></p:cSld></p:sld>',
    ctx: { theme },
  }).elements[0] as TextElement

describe('scene3d and sp3d of a theme effect style', () => {
  it('a shape that refers to the style takes its camera, light rig, bevel, depth and material', () => {
    const el = shape(3)
    expect(el.scene3d).toEqual({
      cameraPreset: 'orthographicFront',
      cameraRot: { lat: 0, lon: 0, rev: 0 },
      lightRig: 'threePt',
      lightDir: 't',
      lightRot: { lat: 0, lon: 0, rev: 1200000 },
      extrusionEmu: 12700,
      // the style's placeholder colour is the colour of the reference
      extrusionColor: '#ED7D31',
      material: 'plastic',
      bevelTop: { wEmu: 63500, hEmu: 25400, preset: 'circle' },
    })
    // and still its shadow
    expect(el.shadow).toBeTruthy()
  })

  it('a style without 3-D, no reference, and a 3-D format without a camera give none', () => {
    expect(shape(1).scene3d).toBeUndefined()
    expect(shape(0).scene3d).toBeUndefined()
    expect(shape(2).scene3d).toBeUndefined()
  })

  it("the shape's own scene replaces the style's and keeps the style's 3-D format", () => {
    const el = shape(
      3,
      '<a:scene3d><a:camera prst="isometricTopUp"/><a:lightRig rig="soft" dir="t"/></a:scene3d>',
    )
    expect(el.scene3d).toMatchObject({
      cameraPreset: 'isometricTopUp',
      lightRig: 'soft',
      bevelTop: { wEmu: 63500, hEmu: 25400, preset: 'circle' },
      material: 'plastic',
    })
    expect(el.scene3d!.cameraRot).toBeUndefined()
    expect(el.scene3d!.lightRot).toBeUndefined()
  })

  it("the shape's own 3-D format replaces the style's and keeps the style's scene", () => {
    const el = shape(3, '<a:sp3d><a:bevelT w="127000" h="127000" prst="angle"/></a:sp3d>')
    expect(el.scene3d).toMatchObject({
      cameraPreset: 'orthographicFront',
      lightRot: { lat: 0, lon: 0, rev: 1200000 },
      bevelTop: { wEmu: 127000, hEmu: 127000, preset: 'angle' },
    })
    expect(el.scene3d!.extrusionEmu).toBeUndefined()
    expect(el.scene3d!.material).toBeUndefined()
    // an empty one takes the bevel away
    expect(shape(3, '<a:sp3d/>').scene3d!.bevelTop).toBeUndefined()
  })

  it('a shape with its own effects still takes the 3-D of the style', () => {
    const el = shape(
      3,
      '<a:effectLst><a:glow rad="63500"><a:srgbClr val="FF0000"/></a:glow></a:effectLst>',
    )
    expect(el.glow).toBeTruthy()
    expect(el.shadow).toBeFalsy()
    expect(el.scene3d?.bevelTop).toBeTruthy()
  })

  it('the Office 2007 theme of a real deck carries the bevel in its third effect style', async () => {
    const bytes = await readFile(join(__dirname, 'fixtures', '01_standard_business.pptx'))
    const xml = await (await JSZip.loadAsync(bytes)).file('ppt/theme/theme1.xml')!.async('string')
    const third = parseTheme(xml).effectStyles?.[2]?.['a:effectStyle'] as Record<string, unknown>
    expect(third['a:scene3d']).toBeTruthy()
    expect(third['a:sp3d']).toBeTruthy()
  })
})
