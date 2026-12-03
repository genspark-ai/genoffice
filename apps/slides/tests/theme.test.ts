/**
 * Design-tab theme gallery round-trip verification (= the engine path of the slides:apply-theme handler):
 * bake unsaved edits -> rewrite theme*.xml (entry surgery) -> savePptx -> openPptx reparse.
 * Scheme-referenced colors follow the new theme; explicit colors stay as authored.
 */
import { describe, it, expect } from 'vitest'
import {
  addElement,
  applyThemeToArchive,
  createBlankPptx,
  openPptx,
  parseTheme,
  patchThemeXml,
  savePptx,
  setSlideBackground,
  type TextElement,
} from '@genoffice/pptx-engine'
import { buildRenderSlide } from '@genoffice/pptx-render'
import { THEME_PRESETS } from '../src/renderer/themes'

const FIT = 1280

const graphite = THEME_PRESETS.find((t) => t.id === 'graphite')!

describe('patchThemeXml', () => {
  it('rewrites clrScheme (incl. sysClr slots) and latin fonts, keeps EA fonts', async () => {
    const opened = await openPptx(await createBlankPptx())
    const xml = opened.archive.readText('ppt/theme/theme1.xml')!

    const out = patchThemeXml(xml, {
      name: 'Graphite',
      colors: graphite.colors,
      majorFont: 'Segoe UI',
      minorFont: 'Segoe UI',
    })
    // dk1/lt1 were originally sysClr; after replacement they're uniformly srgbClr
    expect(out).toContain('<a:dk1><a:srgbClr val="F2F2F2"/></a:dk1>')
    expect(out).toContain('<a:lt1><a:srgbClr val="1E1E1E"/></a:lt1>')
    expect(out).toContain('<a:accent1><a:srgbClr val="4FC3F7"/></a:accent1>')
    expect(out).toContain('<a:clrScheme name="Graphite">')
    // Latin font replaced, East Asian untouched (empty slot + per-script entries survive)
    expect(out).toMatch(/<a:majorFont><a:latin typeface="Segoe UI"\/>/)
    expect(out).toContain('<a:ea typeface=""')
    expect((out.match(/<a:font script=/g) ?? []).length).toBe(8)

    const parsed = parseTheme(out)
    expect(parsed.colors.dk1).toBe('#F2F2F2')
    expect(parsed.colors.accent2).toBe('#FFB74D')
    expect(parsed.majorFont).toBe('Segoe UI')
    expect(parsed.majorEaFont).toBeUndefined()
    expect(parsed.majorScriptFonts?.Hans).toBe('\u7b49\u7ebf')
  })
})

describe('apply-theme round trip (bake → surgical patch → save → reopen and reparse)', () => {
  it('the theme survives save+reopen and explicit colors stay as authored', async () => {
    let opened = await openPptx(await createBlankPptx())
    const spec = {
      name: graphite.name,
      colors: graphite.colors,
      majorFont: graphite.majorFont!,
      minorFont: graphite.minorFont!,
    }

    // Shape with an explicit dark-green fill + explicit white background (typical AI-generated deck palette)
    addElement(opened.deck.slides[0]!, {
      kind: 'rect',
      offset: { x: 914400, y: 914400, cx: 1828800, cy: 914400 },
      fillColor: '#217346',
    })
    setSlideBackground(opened, opened.deck.slides[0]!, '#FFFFFF')

    // = handler flow: bake unsaved edits first, then do the entry surgery
    opened = await openPptx(await savePptx(opened))
    const patched = applyThemeToArchive(opened, spec)
    expect(patched).toBe(1)

    const reopened = await openPptx(await savePptx(opened))

    // theme part now carries the new palette
    const themeXml = reopened.archive.readText('ppt/theme/theme1.xml')!
    expect(parseTheme(themeXml).colors.lt1).toBe('#1E1E1E')
    expect(parseTheme(themeXml).minorFont).toBe('Segoe UI')

    const s0 = reopened.deck.slides[0]!
    expect(s0.background).toEqual({ type: 'solid', color: '#FFFFFF' })
    const rendered = buildRenderSlide(s0, reopened.deck.size, { fitWidthPx: FIT })
    expect(rendered.background).toEqual({ kind: 'solid', color: '#FFFFFF' })
    const rect = s0.elements.find((e) => e.type === 'shape') as TextElement
    expect(rect.fill).toMatchObject({ type: 'solid', color: '#217346' })
  })

  it('every built-in preset has all 12 slots filled with valid hex', () => {
    const keys = [
      'dk1',
      'lt1',
      'dk2',
      'lt2',
      'accent1',
      'accent2',
      'accent3',
      'accent4',
      'accent5',
      'accent6',
      'hlink',
      'folHlink',
    ]
    for (const preset of THEME_PRESETS) {
      for (const k of keys) {
        expect(preset.colors[k], `${preset.id}.${k}`).toMatch(/^[0-9A-F]{6}$/i)
      }
    }
  })
})
