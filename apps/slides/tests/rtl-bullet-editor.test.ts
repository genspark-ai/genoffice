/**
 * @vitest-environment jsdom
 */
import { describe, expect, it } from 'vitest'
import { layoutText, makeViewport, HeuristicMetrics } from '@genoffice/pptx-render'
import type { Paragraph, TextBody } from '@genoffice/pptx-render'
import { populateEditorDom } from '../src/renderer/TextEditOverlay'

const vp = makeViewport({ cx: 12192000, cy: 6858000 }, 1280)
const boxW = 400
const marL = 228600 // 24px at scale 1

function body(paragraphs: Paragraph[]): TextBody {
  return {
    paragraphs,
    insets: { l: 0, t: 0, r: 0, b: 0 },
    anchor: 'top',
    wrap: 'square',
  } as unknown as TextBody
}

describe('RTL bullet preview while editing (#3520 item 8)', () => {
  const lines = layoutText({
    body: body([
      {
        runs: [{ text: '\u05d0\u05d1\u05d2', fontSize: 18 }],
        rtl: true,
        marL,
        indent: -marL,
        bullet: { type: 'char', char: '•' },
      },
    ]),
    boxWidthPx: boxW,
    boxHeightPx: 300,
    metrics: new HeuristicMetrics(),
    vp,
  }).lines

  it('sets the inline-start margin and previews the bullet on the right edge', () => {
    const div = document.createElement('div')
    populateEditorDom(div, lines, 0, boxW)
    const p = div.querySelector<HTMLElement>('[data-src-para]')!
    expect(['auto', 'rtl']).toContain(p.dir)
    // logical start margin = right edge for an RTL paragraph
    expect(p.style.marginInlineStart).toBe('24px')
    expect(p.dataset.bulletText).toBe('•')
    // bullet right edge at the box right edge: hangs marL (24px) past the content edge
    expect(p.style.getPropertyValue('--bullet-hang')).toBe('24px')
    // reserves from the bullet's right edge back to the text's right edge
    const bullet = lines[0]!.runs.find((r) => r.isBullet)!
    const textRuns = lines[0]!.runs.filter((r) => !r.isBullet && r.widthPx > 0)
    const textRight = Math.max(...textRuns.map((r) => r.x + r.widthPx))
    expect(parseFloat(p.style.getPropertyValue('--bullet-w'))).toBeCloseTo(
      Math.max(bullet.widthPx, bullet.x + bullet.widthPx - textRight),
      1,
    )
  })
})
