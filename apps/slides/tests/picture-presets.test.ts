import { describe, expect, it } from 'vitest'
import {
  CORRECTION_STEPS,
  lockedSize,
  naturalSize,
  PICTURE_STYLES,
  RECOLOR_ACCENTS,
  RECOLOR_PRESETS,
  resetSize,
  signedPercent,
  ARTISTIC_PRESETS,
  ASPECT_RATIOS,
  hueName,
  SATURATION_STEPS,
  TONE_STEPS,
  TRANSPARENCY_STEPS,
} from '../src/renderer/picture-presets'
import { ARTISTIC_EFFECTS, isPresetShapeType } from '@genoffice/pptx-engine'

describe('Color, Artistic Effects and Crop presets', () => {
  it('Saturation and Tone are the seven steps PowerPoint offers, with the unchanged one among them', () => {
    expect(SATURATION_STEPS.map((s) => Math.round(s * 100))).toEqual([
      0, 33, 66, 100, 200, 300, 400,
    ])
    expect([...TONE_STEPS]).toEqual([4700, 5300, 5900, 6500, 7200, 8800, 11200])
    expect([...TRANSPARENCY_STEPS]).toEqual([0, 15, 30, 50, 65, 80, 95])
  })

  it('Artistic Effects is None and the 22 effects, each one the engine can store', () => {
    expect(ARTISTIC_PRESETS[0]!.name).toBeNull()
    expect(ARTISTIC_PRESETS.slice(1).map((p) => p.name)).toEqual([...ARTISTIC_EFFECTS])
    expect(new Set(ARTISTIC_PRESETS.map((p) => p.label)).size).toBe(23)
  })

  it('Aspect Ratio lists the twelve ratios under Square, Portrait and Landscape', () => {
    const all = ASPECT_RATIOS.flatMap((g) => g.ratios.map(([w, h]) => `${w}:${h}`))
    expect(all).toEqual('1:1 2:3 3:4 3:5 4:5 9:16 3:2 4:3 5:3 5:4 16:9 16:10'.split(' '))
    expect(ASPECT_RATIOS[1]!.ratios.every(([w, h]) => w < h)).toBe(true)
    expect(ASPECT_RATIOS[2]!.ratios.every(([w, h]) => w > h)).toBe(true)
  })

  it('names the Office theme colours as PowerPoint names them', () => {
    const named = (hex: string) => hueName(hex)
    expect(named('1F497D')).toBe('ribbonHueDarkBlue')
    expect(named('EEECE1')).toBe('ribbonHueTan')
    expect(named('4F81BD')).toBe('ribbonHueBlue')
    expect(named('C0504D')).toBe('ribbonHueRed')
    expect(named('9BBB59')).toBe('ribbonHueOliveGreen')
    expect(named('8064A2')).toBe('ribbonHuePurple')
    expect(named('4BACC6')).toBe('ribbonHueAqua')
    expect(named('F79646')).toBe('ribbonHueOrange')
    // the 2013 theme
    expect(named('#44546A')).toBe('ribbonHueBlueGray')
    expect(named('#ED7D31')).toBe('ribbonHueOrange')
    expect(named('#FFC000')).toBe('ribbonHueGold')
    expect(named('#70AD47')).toBe('ribbonHueGreen')
    expect(named('#A5A5A5')).toBe('ribbonHueGray')
    expect(named('#FFFFFF')).toBe('ribbonHueWhite')
    expect(named('#000000')).toBe('ribbonHueBlack')
  })
})

describe('Picture Format presets', () => {
  it('Corrections is the five-by-five grid from -40% to +40%', () => {
    expect(CORRECTION_STEPS.map(signedPercent)).toEqual(['-40%', '-20%', '0%', '+20%', '+40%'])
  })

  it('Recolor opens with No Recolor and offers the three black-and-white cuts', () => {
    expect(RECOLOR_PRESETS[0]!.recolor).toBeNull()
    const cuts = RECOLOR_PRESETS.flatMap((p) =>
      p.recolor?.kind === 'blackWhite' ? [p.recolor.thresh] : [],
    )
    expect(cuts).toEqual([0.25, 0.5, 0.75])
    // each accent row leads with the theme's second text / background colour
    expect(RECOLOR_ACCENTS).toEqual([0, 1, 2, 3, 4, 5, 6])
    expect(new Set(RECOLOR_PRESETS.map((p) => p.key)).size).toBe(RECOLOR_PRESETS.length)
  })

  it('every picture style names a real preset shape and states only what a style can carry', () => {
    for (const { style, key } of PICTURE_STYLES) {
      expect(isPresetShapeType(style.prst), key).toBe(true)
      expect(
        Object.keys(style).every((k) =>
          [
            'prst',
            'adjust',
            'outline',
            'shadow',
            'reflection',
            'softEdge',
            'bevel',
            'lightRig',
            'contour',
            'camera',
            'material',
            'extrusion',
            'extrusionColor',
            'fill',
          ].includes(k),
        ),
      ).toBe(true)
    }
    expect(new Set(PICTURE_STYLES.map((p) => p.key)).size).toBe(PICTURE_STYLES.length)
    expect(PICTURE_STYLES).toHaveLength(28)
    // PowerPoint's gallery order, all 28
    expect(PICTURE_STYLES.map((p) => p.key)).toEqual([
      'simpleWhite',
      'beveledMatteWhite',
      'metalFrame',
      'dropShadow',
      'reflectedRounded',
      'softEdge',
      'doubleBlack',
      'thickMatteBlack',
      'simpleBlack',
      'beveledOvalBlack',
      'compoundBlack',
      'moderateBlack',
      'centerShadow',
      'roundedDiagonalWhite',
      'snipDiagonalWhite',
      'moderateWhite',
      'rotatedWhite',
      'perspectiveShadowWhite',
      'relaxedPerspectiveWhite',
      'softEdgeOval',
      'bevelRectangle',
      'bevelPerspective',
      'reflectedPerspectiveRight',
      'bevelPerspectiveLeftWhite',
      'reflectedBevelBlack',
      'reflectedBevelWhite',
      'metalRounded',
      'metalOval',
    ])
  })
})

describe('picture size', () => {
  it('Reset Picture & Size keeps the width and takes the image proportions', () => {
    const frame = { cx: 1828800, cy: 999999 }
    expect(resetSize(frame, { w: 400, h: 300 })).toEqual({ cx: 1828800, cy: 1371600 })
  })

  it('with no image to measure the frame stays, so the reset still drops the crop', () => {
    const frame = { cx: 1828800, cy: 999999 }
    expect(resetSize(frame, null)).toEqual(frame)
    expect(resetSize(frame, { w: 0, h: 300 })).toEqual(frame)
  })

  it('the image size comes from the loaded bitmap, else from decoding one still loading', async () => {
    const load = async (url: string) => (url === 'data:ok' ? { w: 8, h: 6 } : null)
    expect(await naturalSize('data:ok', { naturalWidth: 4, naturalHeight: 3 }, load)).toEqual({
      w: 4,
      h: 3,
    })
    expect(await naturalSize('data:ok', undefined, load)).toEqual({ w: 8, h: 6 })
    expect(await naturalSize('data:ok', { naturalWidth: 0, naturalHeight: 0 }, load)).toEqual({
      w: 8,
      h: 6,
    })
    expect(await naturalSize('data:bad', undefined, load)).toBeNull()
    expect(await naturalSize(undefined, undefined, load)).toBeNull()
  })

  it('a typed side drags the other along only while the ratio is locked', () => {
    const box = { w: 200, h: 100 }
    expect(lockedSize(box, { w: 300 }, true)).toEqual({ w: 300, h: 150 })
    expect(lockedSize(box, { h: 50 }, true)).toEqual({ w: 100, h: 50 })
    expect(lockedSize(box, { w: 300 }, false)).toEqual({ w: 300, h: 100 })
  })
})
