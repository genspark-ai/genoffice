/** leading shift (styles.css --doc-lead-shift) and the anchored-picture counter-shift cascade */
import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'

const css = readFileSync(
  join(dirname(fileURLToPath(import.meta.url)), '../src/renderer/styles.css'),
  'utf8',
)
const ruleAt = (selector: string) => {
  const esc = selector.replace(/[.>*+?^$(){}|[\]\\]/g, '\\$&')
  const m = new RegExp(`(^|\\n)${esc}\\s*\\{([^}]*)\\}`).exec(css)
  return m ? { index: m.index, body: m[2] } : null
}
const specificity = (selector: string) => (selector.match(/\.[\w-]+|\[[^\]]+\]/g) ?? []).length

const anchored = '.doc-page .doc-anchor-origin .doc-inline-img-anchor > img'
const pageRel = ".doc-anchor-origin .doc-inline-img-anchor > img[data-page-rel-v='1']"
const pageRelPreview = ".pv-clip .doc-inline-img-anchor > img[data-page-rel-v='1']"

describe('styles.css leading shift', () => {
  it('shifts the paragraph box by --doc-lead-shift', () => {
    // field blocks (TOC lines, PAGE fields) take the document line rule too
    const block = ruleAt(
      '.doc-page :is(p, h1, h2, h3, h4, h5, h6, .doc-li, .doc-textbox-para, .doc-protected-field)',
    )
    expect(block?.body).toMatch(/position:\s*relative/)
    expect(block?.body).toMatch(/top:\s*var\(--doc-lead-shift\)/)
  })

  it('anchored pictures translate back by the shift', () => {
    expect(ruleAt(anchored)?.body).toMatch(
      /translate:\s*0 calc\(-1 \* var\(--doc-lead-shift, 0px\)\)/,
    )
  })

  it('a side-wrapped picture takes the shift back, so it stays off the line before it', () => {
    // the float sits in the paragraph and would ride its shift: half the extra of a
    // multiple line spacing up, into the last line of the paragraph before
    const sides = ['square', 'tight', 'through'].flatMap((wrap) =>
      ['left', 'right'].map((side) => `img.doc-inline-img--wrap-${wrap}-${side}`),
    )
    const rule = new RegExp(
      String.raw`\.doc-page\s+:where\(\s*${sides.join(String.raw`,\s*`)}\s*\)\s*\{([^}]*)\}`,
      'g',
    )
    const bodies = [...css.matchAll(rule)].map((m) => m[1])
    expect(bodies.some((body) => /position:\s*relative/.test(body))).toBe(false)
    expect(bodies).toHaveLength(1)
    expect(bodies[0]).toMatch(/top:\s*calc\(-1 \* var\(--doc-lead-shift, 0px\)\)/)
    // the wrap-obstacle overlay places the picture itself: its rule must outrank this one
    const overlay =
      /\[data-obs-mode='1'\] img\.doc-inline-img--wrap-through-right \{([^}]*)\}/.exec(css)
    expect(overlay?.[1]).toMatch(/top:\s*var\(--obs-top, 0px\)/)
  })

  it('a picture anchored inside the text is drawn from the top of its paragraph', () => {
    // the mark is on the paragraph: a picture redrawn after a drag is still under it
    const drawn = /(^|\n)\[data-pic-top='1'\] img\[data-para-y\] \{([^}]*)\}/.exec(css)
    // out of the line of its anchor: the float that opens the paragraph holds its room
    expect(drawn?.[2]).toMatch(/position:\s*absolute/)
    expect(drawn?.[2]).toMatch(/float:\s*none/)
    expect(drawn?.[2]).toMatch(/margin:\s*0 !important/)
    // at the offsets it carries, from the paragraph's box and not from its glyphs
    expect(drawn?.[2]).toMatch(/left:\s*var\(--obs-left, auto\)/)
    expect(drawn?.[2]).toMatch(/right:\s*var\(--obs-right, auto\)/)
    // under the paragraph's own padding, where its float starts: a space before
    // that is laid out as padding does not part the picture from its room
    expect(drawn?.[2]).toMatch(
      /top:\s*calc\(\s*var\(--obs-top, 0px\) - var\(--doc-lead-shift, 0px\) \+ var\(--pic-top-pad, 0px\)\s*\)/,
    )
    // the wrap-obstacle overlay places the picture itself: same weight, later in the sheet
    const overlay = css.indexOf("[data-obs-mode='1'] img.doc-inline-img--wrap-square-left,")
    expect(overlay).toBeGreaterThan(drawn!.index)
    // the float in its place is laid out, never shown or pressed. It is no img
    // (nothing that looks for the pictures of a page finds it), so the place of a
    // float picture, off the glyph shift, is written out for it
    expect(ruleAt('img.doc-pic-room')).toBeNull()
    const room = ruleAt('.doc-pic-room')
    expect(room?.body).toMatch(/visibility:\s*hidden/)
    expect(room?.body).toMatch(/pointer-events:\s*none/)
    expect(room?.body).toMatch(/position:\s*relative/)
    expect(room?.body).toMatch(/top:\s*calc\(-1 \* var\(--doc-lead-shift, 0px\)\)/)
    expect(room?.body).not.toMatch(/display|float/)
  })

  it('the separator in front of a side-wrapped picture holds no place on its line', () => {
    // inline it counts as content before the float: with little room beside the
    // picture the first line then ran at full width under it
    const sides = ['square', 'tight', 'through'].flatMap((wrap) =>
      ['left', 'right'].map((side) => `img.doc-inline-img--wrap-${wrap}-${side}`),
    )
    const rule = new RegExp(
      String.raw`\.doc-page\s+\.ProseMirror-separator:has\(\s*\+ :is\(\s*${sides.join(String.raw`,\s*`)}\s*\)\s*\)\s*\{([^}]*)\}`,
    ).exec(css)
    expect(rule?.[1]).toMatch(/position:\s*absolute/)
    // prosemirror.css pins the display with !important: the rule must not fight it
    expect(rule?.[1]).not.toMatch(/display/)
  })

  it('a page-relative picture keeps --page-float-dy and the counter-shift', () => {
    const base = ruleAt(anchored)
    const rel = ruleAt(pageRel)
    expect(rel?.body).toMatch(
      /translate:\s*0 calc\(var\(--page-float-dy, 0px\) - var\(--doc-lead-shift, 0px\)\)/,
    )
    // the cascade must reach this rule: no lower specificity, and later in source
    expect(specificity(pageRel)).toBeGreaterThanOrEqual(specificity(anchored))
    expect(rel!.index).toBeGreaterThan(base!.index)
  })

  it('the preview clone drops the float channel but keeps the counter-shift', () => {
    const rel = ruleAt(pageRel)
    const pv = ruleAt(pageRelPreview)
    expect(pv?.body).toMatch(/translate:\s*0 calc\(-1 \* var\(--doc-lead-shift, 0px\)\)/)
    expect(pv?.body).not.toMatch(/--page-float-dy/)
    expect(specificity(pageRelPreview)).toBeGreaterThanOrEqual(specificity(pageRel))
    expect(pv!.index).toBeGreaterThan(rel!.index)
  })
})
