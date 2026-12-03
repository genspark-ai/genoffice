import { createElement } from 'react'
import { renderToStaticMarkup } from 'react-dom/server'
import { describe, expect, it } from 'vitest'
import { DGM_COLOR_CHOICES } from '../../../packages/pptx-engine/src/dgm-colors'
import { DGM_QUICK_STYLES } from '../../../packages/pptx-engine/src/dgm-quick-styles'
import { SmartArtChoicePreview } from '../src/renderer/components/gallery-previews'
import { colorChoiceSwatches } from '../src/renderer/smartart-design'

const THEME = {
  lt1: 'FFFFFF',
  dk1: '000000',
  dk2: '44546A',
  accent1: '4472C4',
  accent2: 'ED7D31',
  accent3: 'A5A5A5',
  accent4: 'FFC000',
  accent5: '5B9BD5',
  accent6: '70AD47',
}
const SIMPLE = DGM_QUICK_STYLES[0]!
const choice = (key: string) => DGM_COLOR_CHOICES.find((c) => c.key === key)!
const style = (key: string) => DGM_QUICK_STYLES.find((q) => q.key === key)!
const thumb = (
  layout: Parameters<typeof SmartArtChoicePreview>[0]['layout'],
  colors = 'accent1',
  look = SIMPLE,
): string =>
  renderToStaticMarkup(
    createElement(SmartArtChoicePreview, {
      layout,
      swatches: colorChoiceSwatches(choice(colors), THEME),
      look,
      paper: '#FFFFFF',
    }),
  )
// the shapes themselves: what is neither under a shape nor laid over it
const fills = (svg: string): string[] =>
  [...svg.matchAll(/<path d="[^"]*" fill="(#[0-9A-Fa-f]{6})" fill-opacity/g)].map((m) => m[1]!)

describe('the Change Colors and SmartArt Styles galleries draw the diagram itself', () => {
  it('a colour choice paints each item of the layout in its colour of the choice', () => {
    const colorful = DGM_COLOR_CHOICES.find((c) => c.group === 'colorful')!
    const svg = thumb('venn', colorful.key)
    const each = colorChoiceSwatches(colorful, THEME).map((s) => s.fill.toUpperCase())
    expect(fills(svg).map((f) => f.toUpperCase())).toEqual(each.slice(0, 3))
    // the layout is the diagram's own: a ring of nodes and arrows is not three circles
    expect(thumb('cycle', colorful.key)).not.toBe(svg)
    expect(fills(thumb('cycle', 'accent2')).every((f) => f.toUpperCase() === '#ED7D31')).toBe(true)
    // the choices differ in their pictures, but for those a picture of four items cannot tell apart
    const pictures = new Set(DGM_COLOR_CHOICES.map((c) => thumb('process', c.key)))
    expect(pictures.size).toBeGreaterThanOrEqual(30)
  })

  it('an outlined choice leaves the shapes the colour of the slide, under an outline', () => {
    const outline = DGM_COLOR_CHOICES.find((c) => c.kind === 'outline' && c.group === 3)!
    const svg = thumb('list', outline.key)
    expect(fills(svg)).toEqual(['#FFFFFF', '#FFFFFF', '#FFFFFF'])
    expect(svg.match(/stroke="#[0-9a-fA-F]{6}"/g)).toHaveLength(3)
  })

  it('each of the fourteen styles has a picture of its own, the styles with depth included', () => {
    const pictures = DGM_QUICK_STYLES.map((q) => thumb('process', 'accent1', q))
    expect(new Set(pictures).size).toBe(14)
    const laidOver = (svg: string) => (svg.match(/fill="url\(#/g) ?? []).length
    // the flat styles lay nothing over the shapes; a gradient fill, a bevel and a metal do
    expect(laidOver(thumb('process', 'accent1', style('simple')))).toBe(0)
    expect(laidOver(thumb('process', 'accent1', style('whiteOutline')))).toBe(0)
    expect(thumb('process', 'accent1', style('whiteOutline'))).toContain('stroke-width="96000"')
    expect(laidOver(thumb('process', 'accent1', style('intense')))).toBeGreaterThan(0)
    expect(laidOver(thumb('process', 'accent1', style('polished')))).toBeGreaterThan(0)
    expect(laidOver(thumb('process', 'accent1', style('metallicScene')))).toBeGreaterThan(
      laidOver(thumb('process', 'accent1', style('polished'))),
    )
    // a scene is seen through its camera, and a shape with depth has its side under it
    const brick = thumb('process', 'accent1', style('brickScene'))
    expect(brick).toContain('data-scene="perspectiveRelaxedModerately"')
    expect(brick).toMatch(/<g data-scene="[^"]+" transform="translate\([^)]*\) matrix\(/)
    expect(thumb('process', 'accent1', style('birdsEyeScene'))).toContain(
      'data-scene="perspectiveAbove"',
    )
    expect(thumb('process', 'accent1', style('polished'))).not.toContain('data-scene')
    expect(brick.match(/opacity="0.38"/g)!.length).toBeGreaterThan(0)
  })

  it('a style is drawn in the colours the diagram has', () => {
    const svg = thumb('process', 'accent4', style('inset'))
    expect(fills(svg).every((f) => f.toUpperCase() === '#FFC000')).toBe(true)
  })
})
