import { describe, expect, it } from 'vitest'
import type { RenderSlide } from '@genoffice/pptx-render'
import { t } from '../src/renderer/i18n/locale'
import { deckSlideLabel, realTitle, slideLabel } from '../src/renderer/slide-label'

describe('the name of a slide in a list', () => {
  it('is its number, followed by its title when it has one', () => {
    expect(slideLabel(t, 0, 'Agenda')).toBe('1. Agenda')
    expect(slideLabel(t, 2)).toBe(`3. ${t('ribbonSlideN', { n: 3 })}`)
    const bare = { nodes: [] } as unknown as RenderSlide
    expect(deckSlideLabel(t, [bare], 0)).toBe(`1. ${t('ribbonSlideN', { n: 1 })}`)
  })

  it("leaves out the file's stand-in for a missing title", () => {
    expect(realTitle('PowerPoint Presentation')).toBe('')
    expect(realTitle('Agenda')).toBe('Agenda')
    expect(realTitle(undefined)).toBe('')
  })
})
