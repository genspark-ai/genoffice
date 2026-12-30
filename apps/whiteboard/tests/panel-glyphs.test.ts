import { createElement } from 'react'
import { renderToStaticMarkup } from 'react-dom/server'
import { describe, expect, it } from 'vitest'
import { FL_STACK, Icon, type IconName } from '../src/renderer/icons'
import { TemplatePicture, TEMPLATES } from '../src/renderer/StartTemplates'

const picture = (kind: (typeof TEMPLATES)[number][0], dark = false) =>
  renderToStaticMarkup(createElement(TemplatePicture, { kind, dark, className: 'row-picture' }))

describe('Pictures of the panel rows', () => {
  it('draws every template, each its own way and outside the name of its row', () => {
    const drawn = TEMPLATES.map(([kind]) => picture(kind))
    expect(new Set(drawn).size).toBe(TEMPLATES.length)
    for (const svg of drawn) {
      expect(svg).toContain('aria-hidden="true"')
      expect(svg.replace(/<[^>]*>/g, '')).toBe('')
    }
  })

  it('draws the templates in the colours of the dark board', () => {
    expect(picture('retro')).toContain('#fef08a')
    expect(picture('retro', true)).not.toContain('#fef08a')
  })

  it('adds no text to a row and keeps its glyph in the 16px column', () => {
    const names: IconName[] = ['pdfPage', 'slidePage', 'diagramImport', 'timerReset']
    for (const name of names) {
      const glyph = renderToStaticMarkup(createElement(Icon, { name, size: FL_STACK }))
      expect(glyph).toContain('data-slot="16"')
      expect(glyph).toContain('aria-hidden="true"')
      expect(glyph.replace(/<[^>]*>/g, '')).toBe('')
    }
  })
})
