import { beforeEach, describe, expect, it } from 'vitest'
import { en as appEn } from '../src/renderer/i18n/app/en'
import { en as ribbonEn } from '../src/renderer/i18n/ribbon/en'
import { defaultNewGrid, saveDefaultNewGrid } from '../src/renderer/use-grid-guides'
import { HANDOUT_PICKS, handoutSlideBoxes } from '../src/shared/handout-page'

describe("the names PowerPoint's panels and tabs carry", () => {
  it('master tabs, Grid and Guides, Language, Header and Footer, the custom show picker', () => {
    expect(appEn.appMasterClose).toBe('Close Master')
    expect(
      HANDOUT_PICKS.map((p) => (p === 'outline' ? appEn.appMasterSlideOutline : `${p}`)),
    ).toEqual(['2', '3', '4', '6', '9', 'Slide Outline'])
    expect(appEn.appMasterNSlides).toBe('{n} Slides')
    expect([
      appEn.appGridDlgTitle,
      appEn.appGridDlgSnap,
      appEn.appGridDlgSpacing,
      appEn.appGridDlgShow,
      appEn.appGridDlgShowGuides,
      appEn.appGridDlgShowSmart,
      appEn.appGridDlgSetDefault,
    ]).toEqual([
      'Grid and Guides',
      'Snap objects to grid',
      'Spacing:',
      'Display grid on screen',
      'Display drawing guides on screen',
      'Display smart guides when shapes are aligned',
      'Set as Default',
    ])
    expect([
      appEn.appLangScopeDocument,
      appEn.appLangScopeSlide,
      appEn.appLangScopeSelected,
      appEn.appLangNoCheck,
    ]).toEqual(['Document', 'Slide', 'Selected Text', 'Do not check spelling or grammar'])
    expect(ribbonEn.ribbonDlgHfTabNotes).toBe('Notes & Handouts')
    expect(ribbonEn.ribbonActionLinkToCustomShow).toBe('Link To Custom Show')
  })
})

describe('Set as Default', () => {
  beforeEach(() => localStorage.clear())

  it('keeps the snap and spacing new blank presentations start with', () => {
    expect(defaultNewGrid()).toBeNull()
    saveDefaultNewGrid({ snapToGrid: true, gridSpacingEmu: 152400 })
    expect(defaultNewGrid()).toEqual({ snapToGrid: true, gridSpacingEmu: 152400 })
    saveDefaultNewGrid({ snapToGrid: false, gridSpacingEmu: 76200 })
    expect(defaultNewGrid()).toEqual({ snapToGrid: false, gridSpacingEmu: 76200 })
  })

  it('an entry it cannot read leaves new decks on the template', () => {
    localStorage.setItem('ai-slides-grid-default', '{"snapToGrid":"yes","gridSpacingEmu":0}')
    expect(defaultNewGrid()).toBeNull()
    localStorage.setItem('ai-slides-grid-default', 'not json')
    expect(defaultNewGrid()).toBeNull()
  })
})

describe('Slide Outline on the handout master', () => {
  it('is one area inside the page, where the slide outlines of the other picks go', () => {
    const [area, ...rest] = handoutSlideBoxes('outline', 540, 720, 16 / 9)
    expect(rest).toEqual([])
    expect(area!.x).toBeGreaterThan(0)
    expect(area!.x + area!.w).toBeLessThan(540)
    expect(area!.y + area!.h).toBeLessThan(720)
    for (const b of handoutSlideBoxes(9, 540, 720, 16 / 9)) {
      expect(b.x).toBeGreaterThanOrEqual(area!.x)
      expect(b.y + b.h).toBeLessThanOrEqual(area!.y + area!.h + 1)
    }
  })
})

describe('the Spacing pop-up of Grid and Guides, in metric units', () => {
  it("lists PowerPoint's entries: grids per centimetre, then whole centimetres", async () => {
    const { GRID_SPACING_CHOICES, gridSpacingChoice } =
      await import('../src/renderer/components/GridOptionsDialog')
    expect(GRID_SPACING_CHOICES.map((c) => (c.perCm ? `${c.perCm} per cm` : `${c.cm}cm`))).toEqual([
      '8 per cm',
      '6 per cm',
      '5 per cm',
      '4 per cm',
      '3 per cm',
      '2 per cm',
      '1cm',
      '2cm',
      '3cm',
      '4cm',
      '5cm',
    ])
    // a spacing is the entry it equals, and Custom otherwise
    expect(gridSpacingChoice(45000)).toBe('per-8')
    expect(gridSpacingChoice(180000)).toBe('per-2')
    expect(gridSpacingChoice(360000)).toBe('cm-1')
    expect(gridSpacingChoice(1800000)).toBe('cm-5')
    expect(gridSpacingChoice(76200)).toBe('custom')
    expect(gridSpacingChoice(null)).toBe('custom')
  })
})
