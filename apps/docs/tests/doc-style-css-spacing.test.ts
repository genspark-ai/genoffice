/**
 * Style-CSS spacing semantics measured against Word (probe 2026-08-23):
 * - before/afterAutospacing = a fixed 14pt regardless of font size, at direct,
 *   style and docDefaults level; it collapses to 0 between two list items.
 * - contextualSpacing suppresses same-style spacing whatever its source, but a
 *   direct w:contextualSpacing w:val="0" re-enables the paragraph's own spacing.
 */
import { describe, expect, it } from 'vitest'
import type { ParsedDocFull, StyleDisplay, StyleInfo } from '@genoffice/docx-engine'
import { docStyleCss } from '../src/renderer/doc-style-css'
import { cssFontFamily } from '../src/renderer/text-layout/font-rules/css-chains'
import { latinLineFactor } from '../src/renderer/text-layout/font-rules/latin-slot'

;(globalThis as { CSS?: unknown }).CSS ??= { escape: (s: string) => s }

function parsedWith(styleId: string, display: StyleDisplay): ParsedDocFull {
  const styles = new Map<string, StyleInfo>()
  styles.set('Normal', {
    styleId: 'Normal',
    name: 'Normal',
    type: 'paragraph',
    isDefault: true,
  } as StyleInfo)
  styles.set(styleId, {
    styleId,
    name: styleId,
    type: 'paragraph',
    basedOn: 'Normal',
    display,
  } as StyleInfo)
  // one list definition: the .doc-li collapse rules are keyed per list (data-num)
  const numbering = new Map([['1', { numId: '1', abstractNumId: '0' }]])
  return { styles, docDefaults: {}, blocks: [], numbering } as unknown as ParsedDocFull
}

describe('docStyleCss spacing', () => {
  it('doNotUseHTMLParagraphAutoSpacing: space-before is padding and auto spacing is 0', () => {
    // Word probe 2026-10-22: after=200 + before=220 lay out 21pt apart (the sum), not 11
    const parsed = parsedWith('FormalParts', { spaceBeforeTwips: 220, spaceAfterTwips: 120 })
    const plain = docStyleCss(parsed)
    expect(plain).toContain('[data-style="FormalParts"] { margin-top:11.0pt;margin-bottom:6.0pt }')
    const css = docStyleCss({ ...parsed, doNotUseHTMLParagraphAutoSpacing: true })
    expect(css).toContain('[data-style="FormalParts"] { padding-top:11.0pt;margin-bottom:6.0pt }')
    expect(css).toMatch(
      /\.doc-page p, [^{]*\{ margin-top:0;padding-top:0\.0pt;margin-bottom:0\.0pt;/,
    )
    const auto = docStyleCss({
      ...parsedWith('web', { spaceBeforeAuto: true, spaceAfterAuto: true }),
      doNotUseHTMLParagraphAutoSpacing: true,
    })
    expect(auto).toContain('[data-style="web"] { padding-top:0.0pt;margin-bottom:0.0pt }')
  })

  it('resolves style-level autospacing to Word auto 14pt and zeroes it between list items', () => {
    const css = docStyleCss(
      parsedWith('text-start', {
        spaceBeforeTwips: 100,
        spaceAfterTwips: 100,
        spaceBeforeAuto: true,
        spaceAfterAuto: true,
      }),
    )
    expect(css).toContain('[data-style="text-start"] { margin-top:14.0pt;margin-bottom:14.0pt }')
    expect(css).toMatch(
      /\.doc-li\[data-style="text-start"\]:is\(\[data-num="1"\]:has\(\+ \.doc-li\[data-num="1"\]\)[^{]*\{ margin-bottom:0 \}/,
    )
    expect(css).toMatch(
      /:is\(\.doc-li\[data-num="1"\] \+ \.doc-li\[data-num="1"\][^{]*\)\[data-style="text-start"\] \{ margin-top:0 \}/,
    )
    // no !important: a direct explicit w:before/w:after (inline margin, auto off)
    // must override the style-level list collapse
    expect(css).not.toMatch(
      /\[data-style="text-start"\]:has\(\+ [^{]*\{ margin-bottom:0 !important/,
    )
    expect(css).not.toMatch(
      /\+ \.doc-li[^{]*\[data-style="text-start"\] \{ margin-top:0 !important/,
    )
  })

  it('suppresses style-level auto space-before on the document first block', () => {
    const css = docStyleCss(parsedWith('web', { spaceBeforeAuto: true }))
    expect(css).toContain(
      '.doc-page > [data-style="web"]:is(:first-child, .page-float-host:first-child + *), ' +
        '.doc-page > .doc-protected:is(:first-child, .page-float-host:first-child + *) > ' +
        ':is(.doc-anchor-line, .doc-textbox-stray)[data-style="web"] { margin-top:0 }',
    )
  })

  it('suppresses default-level auto space-before on the document first block', () => {
    const parsed = parsedWith('S', {})
    ;(parsed as unknown as { docDefaults: object }).docDefaults = { spaceBeforeAuto: true }
    const css = docStyleCss(parsed)
    expect(css).toContain(
      ':not([data-style]):is(:first-child, .page-float-host:first-child + *), ' +
        '.doc-page > .doc-protected:is(:first-child, .page-float-host:first-child + *) > ' +
        ':is(.doc-anchor-line, .doc-textbox-stray):not([data-style]) { margin-top:0 }',
    )
  })

  it('zeroes style-level auto spacing at the cell boundaries (Word probe 2026-09-03)', () => {
    const css = docStyleCss(parsedWith('web', { spaceBeforeAuto: true, spaceAfterAuto: true }))
    const cell = '.doc-table :is(td, th, .cell-clip, .cell-vert) > '
    expect(css).toContain(
      `${cell}[data-style="web"]:nth-child(1 of :not(.doc-cell-boxes)) { margin-top:0 }`,
    )
    expect(css).toContain(
      `${cell}[data-style="web"]:nth-last-child(1 of :not(.doc-cell-boxes)) { margin-bottom:0 }`,
    )
  })

  it('zeroes default-level auto spacing at the cell boundaries', () => {
    const parsed = parsedWith('S', {})
    ;(parsed as unknown as { docDefaults: object }).docDefaults = {
      spaceBeforeAuto: true,
      spaceAfterAuto: true,
    }
    const css = docStyleCss(parsed)
    const cell = '.doc-table :is(td, th, .cell-clip, .cell-vert) > '
    expect(css).toContain(
      `${cell}:is(p, .doc-li, h1, h2, h3, h4, h5, h6, .doc-protected-field, .doc-protected-formula-display, .doc-img-para, .doc-textbox-para, .doc-cell-para):not([data-style]):nth-child(1 of :not(.doc-cell-boxes)) { margin-top:0 }`,
    )
    expect(css).toContain(
      `${cell}:is(p, .doc-li, h1, h2, h3, h4, h5, h6, .doc-protected-field, .doc-protected-formula-display, .doc-img-para, .doc-textbox-para, .doc-cell-para):not([data-style]):nth-last-child(1 of :not(.doc-cell-boxes)) { margin-bottom:0 }`,
    )
  })

  it('keeps the literal twips when autospacing is off', () => {
    const css = docStyleCss(parsedWith('S', { spaceBeforeTwips: 100, spaceAfterTwips: 100 }))
    expect(css).toContain('[data-style="S"] { margin-top:5.0pt;margin-bottom:5.0pt }')
  })

  it('marks fixed-line styles with --doc-line-fixed for the pagination fit', () => {
    // style-level exact/atLeast lines have no doc-lh-fixed class; the marker
    // stops measureBlocks dividing an inherited document auto multiple out of
    // their full-height break-line box (Word probe 20260901: a style-level
    // exact break line demands its full box like a direct one)
    const exact = docStyleCss(parsedWith('BreakStyle', { lineRule: 'exact', lineRawTwips: 480 }))
    expect(exact).toMatch(/\[data-style="BreakStyle"\] \{[^}]*--doc-line-fixed:1/)
    const auto = docStyleCss(
      parsedWith('Body', { lineRule: 'auto', lineRawTwips: 480, spaceAfterTwips: 100 }),
    )
    expect(auto).not.toContain('--doc-line-fixed')
    // line="0" atLeast is a natural-height fixed line: its spans must not
    // re-snap to the grid either (Word probe 2026-09-11)
    const zero = docStyleCss(parsedWith('Loose', { lineRule: 'atLeast', lineRawTwips: 0 }))
    expect(zero).toMatch(/\[data-style="Loose"\] \{[^}]*--doc-line-fixed:1/)
    expect(zero).toContain('[data-style="Loose"]:not(.doc-lh-fixed) span { line-height:inherit }')
  })

  it('emits the strut face box for the glyph shift at the document and style level', () => {
    const parsed = parsedWith('Serif', { fontAscii: 'Times New Roman', font: 'Times New Roman' })
    ;(parsed as { docDefaults: object }).docDefaults = { asciiFont: 'Calibri' }
    const css = docStyleCss(parsed)
    expect(css).toMatch(/--doc-font-box:1\.0000;--doc-font-skew:0\.5000/)
    expect(css).toMatch(
      /\[data-style="Serif"\] \{[^}]*--doc-font-box:1\.1074;--doc-font-skew:0\.6748/,
    )
    // an unknown face resets the document box so it stays at the CSS centre
    const unknown = docStyleCss(parsedWith('Odd', { fontAscii: 'HCI Poppy', font: 'HCI Poppy' }))
    expect(unknown).toMatch(
      /\[data-style="Odd"\] \{[^}]*--doc-font-box:initial;--doc-font-skew:initial/,
    )
  })

  it('emits the fixed-rule glyph shift override per style, released by auto multiples', () => {
    const atLeast = docStyleCss(parsedWith('Tight', { lineRule: 'atLeast', lineRawTwips: 480 }))
    expect(atLeast).toMatch(
      /\[data-style="Tight"\] \{[^}]*--doc-lead-top:calc\(max\(0px, \(24\.0pt - var\(--doc-line-grid, calc\(var\(--doc-line-factor,1\.2\) \* 1em\)\)\) \/ 2\) \+ var\(--doc-lead-gap, 0px\)\)/,
    )
    expect(atLeast).not.toMatch(/\[data-style="Tight"\] \{[^}]*--doc-lh-cap/)
    const exact = docStyleCss(parsedWith('Fixed', { lineRule: 'exact', lineRawTwips: 480 }))
    expect(exact).toMatch(
      /\[data-style="Fixed"\] \{[^}]*--doc-lead-top:var\(--doc-lead-exact, 0px\)/,
    )
    // the 0.8 h shift reads the rule height from --doc-lh-cap
    expect(exact).toMatch(/\[data-style="Fixed"\] \{[^}]*--doc-lh-cap:24\.0pt/)
    const auto = docStyleCss(parsedWith('Body', { lineRule: 'auto', lineRawTwips: 360 }))
    expect(auto).toMatch(/\[data-style="Body"\] \{[^}]*--doc-lead-top:initial/)
  })

  it('lets a direct ctxSp off (.ctx-sp-off) escape the style-level suppression', () => {
    const css = docStyleCss(parsedWith('ListBullet', { contextualSpacing: true }))
    expect(css).toContain(
      '[data-style="ListBullet"]:has(+ [data-style="ListBullet"]):not(.ctx-sp-off) { margin-bottom:0 !important }',
    )
    expect(css).toContain(
      '[data-style="ListBullet"] + [data-style="ListBullet"]:not(.ctx-sp-off) { margin-top:0 !important }',
    )
  })

  it('pairs a paragraph that only anchors a drawing with its same-style neighbours', () => {
    const css = docStyleCss(parsedWith('ListBullet', { contextualSpacing: true }))
    const s = '[data-style="ListBullet"]'
    const holder = '.doc-protected[data-line-style="ListBullet"]'
    const held = `.doc-protected > .doc-anchor-line${s}:not(.ctx-sp-off)`
    expect(css).toContain(
      `.doc-page ${s}:has(+ ${holder}):not(.ctx-sp-off) { margin-bottom:0 !important }`,
    )
    expect(css).toContain(
      `.doc-page .doc-protected:has(+ :is(${s}, ${holder})) > .doc-anchor-line${s}:not(.ctx-sp-off) { margin-bottom:0 !important }`,
    )
    expect(css).toContain(`.doc-page ${holder} + ${s}:not(.ctx-sp-off) { margin-top:0 !important }`)
    expect(css).toContain(`.doc-page :is(${s}, ${holder}) + ${held} { margin-top:0 !important }`)
  })

  it('emits direct-ctxSp (.ctx-sp) same-style suppression for styles without style-level ctxSp', () => {
    const css = docStyleCss(parsedWith('SBul', {}))
    expect(css).toContain(
      '[data-style="SBul"].ctx-sp:has(+ [data-style="SBul"]) { margin-bottom:0 !important }',
    )
    expect(css).toContain(
      '[data-style="SBul"] + [data-style="SBul"].ctx-sp { margin-top:0 !important }',
    )
  })

  // Word probe 2026-10-20: contextualSpacing compares with the next paragraph in
  // cell-flow order - the first cell's first paragraph after a paragraph before
  // the table, the next cell's first paragraph after a cell's last one, and the
  // end-of-row mark (default style) after the row's last cell
  const viaCell = (cell: string, para: string) => [
    `${cell} > ${para}`,
    `${cell} > :is(.cell-clip, .cell-vert) > ${para}`,
  ]
  const cellFirst = (cell: string, s: string) =>
    viaCell(cell, `${s}:nth-child(1 of :not(.doc-cell-boxes))`)
  const cellLast = (cell: string, s: string) =>
    `:is(${viaCell(cell, `${s}:nth-last-child(1 of :not(.doc-cell-boxes))`).join(', ')})`
  const beforeTable = (s: string) =>
    `:has(${cellFirst('table.doc-table > tbody > tr:first-child > :is(td, th):first-child', s)
      .map((p) => `+ ${p}`)
      .join(', ')})`
  const nextCell = (s: string) =>
    `:is(td, th):has(${cellFirst(':is(td, th)', s)
      .map((p) => `+ ${p}`)
      .join(', ')})`

  it('swallows the space-after before a table whose first cell opens with the same style', () => {
    const lp = '[data-style="ListParagraph"]'
    const css = docStyleCss(parsedWith('ListParagraph', { contextualSpacing: true }))
    expect(css).toContain(
      `.doc-page ${lp}${beforeTable(lp)}:not(.ctx-sp-off) { margin-bottom:0 !important }`,
    )
    const direct = docStyleCss(parsedWith('SBul', {}))
    expect(direct).toContain(
      `.doc-page [data-style="SBul"].ctx-sp${beforeTable('[data-style="SBul"]')} { margin-bottom:0 !important }`,
    )
  })

  it('drops a cell-closing space-after only toward a same-style next cell or the default-style row end', () => {
    const lp = '[data-style="ListParagraph"]'
    const css = docStyleCss(parsedWith('ListParagraph', { contextualSpacing: true }))
    expect(css).toContain(
      `.doc-page .doc-table ${cellLast(nextCell(lp), `${lp}:not(.ctx-sp-off)`)} { margin-bottom:0 !important }`,
    )
    // a non-default style keeps its space-after in the row's last cell
    expect(css).not.toContain(cellLast(':is(td, th):last-child', `${lp}:not(.ctx-sp-off)`))

    const parsed = parsedWith('X', {})
    parsed.styles.set('Normal', {
      ...parsed.styles.get('Normal')!,
      display: { contextualSpacing: true },
    } as StyleInfo)
    const dflt = docStyleCss(parsed)
    const n = '[data-style="Normal"]'
    expect(dflt).toContain(
      `.doc-page .doc-table ${cellLast(':is(td, th):last-child', `${n}:not(.ctx-sp-off)`)} { margin-bottom:0 !important }`,
    )
    expect(dflt).toContain(
      `.doc-page .doc-table ${cellLast(':is(td, th):last-child', ':is(p, .doc-li):not([data-style], .ctx-sp-off)')} { margin-bottom:0 !important }`,
    )
    const plain = docStyleCss(parsedWith('X', {}))
    expect(plain).toContain(
      `.doc-page .doc-table ${cellLast(':is(td, th):last-child', `${n}.ctx-sp`)} { margin-bottom:0 !important }`,
    )
  })

  it('matches exact-height (.cell-clip) and vertical (.cell-vert) cell wrappers in the DOM', () => {
    const lp = '[data-style="ListParagraph"]'
    const css = docStyleCss(parsedWith('ListParagraph', { contextualSpacing: true }))
    const decl = ' { margin-bottom:0 !important }'
    const selectors = css
      .split('\n')
      .filter((l) => l.includes(lp) && l.includes('.doc-table') && l.endsWith(decl))
      .map((l) => l.slice(0, -decl.length))
    // before-table rule, its page-widget twin, and the cell-closing rule
    expect(selectors).toHaveLength(3)
    const cell = (wrap: string, cls: string, ...ps: string[]) =>
      `<td>${wrap ? `<div class="${wrap}">` : ''}${ps
        .map((p) => `<p data-style="ListParagraph" class="${cls}">${p}</p>`)
        .join('')}${wrap ? '</div>' : ''}</td>`
    document.body.innerHTML = `<div class="doc-page">
      <p id="before" data-style="ListParagraph">x</p>
      <table class="doc-table"><tbody>
        <tr>${cell('cell-clip', 'a1', 'a', 'a')}${cell('cell-vert', 'b1', 'b')}${cell('', 'c1', 'c')}</tr>
      </tbody></table></div>`
    // jsdom lacks `:nth-child(1 of S)`; no .doc-cell-boxes here so plain nth-child is equivalent
    const q = (sel: string) =>
      document.querySelectorAll(sel.replaceAll(' of :not(.doc-cell-boxes)', ''))
    const hits = (sel: string) => [...q(sel)].map((el) => `${el.id}${el.className}`).sort()
    // a and b are followed by a same-style cell; c closes the row with a non-default style
    expect(hits(selectors.join(', '))).toEqual(['a1', 'b1', 'before'])
    document.body.innerHTML = ''
  })
})

describe('docStyleCss CJK line factor', () => {
  it('a style declaring a missing Noto CJK JP East Asian face emits the SimSun factor', () => {
    const css = docStyleCss(
      parsedWith('body-ja', { font: 'Noto Sans CJK JP', fontAscii: 'Calibri' } as StyleDisplay),
    )
    expect(css).toContain('--doc-line-factor-cjk:1.3')
  })
})

describe('docStyleCss styles off the Normal chain', () => {
  const parsedOff = (display: StyleDisplay, docDefaults: object = {}): ParsedDocFull => {
    const styles = new Map<string, StyleInfo>()
    styles.set('Normal', {
      styleId: 'Normal',
      name: 'Normal',
      type: 'paragraph',
      isDefault: true,
      display: {
        spaceAfterTwips: 160,
        lineRule: 'auto',
        lineRawTwips: 259,
        lineSpacing: 259 / 240,
      },
    } as StyleInfo)
    styles.set('NoSpacing', {
      styleId: 'NoSpacing',
      name: 'No Spacing',
      type: 'paragraph',
      display,
    } as StyleInfo)
    return { styles, docDefaults, blocks: [] } as unknown as ParsedDocFull
  }

  it('a paragraph style without w:basedOn takes docDefaults spacing and line, not Normal', () => {
    const css = docStyleCss(parsedOff({ sizeHalfPoints: 22 }))
    const rule = /\[data-style="NoSpacing"\] \{ ([^}]*) \}/.exec(css)![1]
    expect(rule).toContain('margin-top:0.0pt')
    expect(rule).toContain('margin-bottom:0.0pt')
    expect(rule).toMatch(/line-height:/)
    expect(rule).not.toContain('1.079')
  })

  it('docDefaults spacing reaches it when declared', () => {
    const css = docStyleCss(
      parsedOff({ sizeHalfPoints: 22 }, { spaceAfterTwips: 200, spaceBeforeAuto: true }),
    )
    const rule = /\[data-style="NoSpacing"\] \{ ([^}]*) \}/.exec(css)![1]
    expect(rule).toContain('margin-top:14.0pt')
    expect(rule).toContain('margin-bottom:10.0pt')
  })

  it('its Latin face is the docDefaults one when Normal names another', () => {
    const parsed = parsedOff({ sizeHalfPoints: 22 }, { asciiFont: 'Calibri' })
    parsed.styles.get('Normal')!.display!.fontAscii = 'Times New Roman'
    const rule = /\[data-style="NoSpacing"\] \{ ([^}]*) \}/.exec(docStyleCss(parsed))![1]
    expect(rule).toContain(`font-family:${cssFontFamily('Calibri')}`)
    expect(rule).toContain(`--doc-line-factor-latin:${latinLineFactor('Calibri')}`)
    // a face of its own, or a Normal without one, leaves the rule as it was
    const own = parsedOff({ fontAscii: 'Arial' }, { asciiFont: 'Calibri' })
    own.styles.get('Normal')!.display!.fontAscii = 'Times New Roman'
    expect(/\[data-style="NoSpacing"\] \{ ([^}]*) \}/.exec(docStyleCss(own))![1]).toContain(
      `--doc-line-factor-latin:${latinLineFactor('Arial')}`,
    )
    const same = docStyleCss(parsedOff({ sizeHalfPoints: 22 }, { asciiFont: 'Calibri' }))
    expect(/\[data-style="NoSpacing"\] \{ ([^}]*) \}/.exec(same)![1]).not.toContain('font-family')
  })

  it('own spacing still wins over docDefaults', () => {
    const css = docStyleCss(parsedOff({ spaceAfterTwips: 60 }, { spaceAfterTwips: 200 }))
    expect(/\[data-style="NoSpacing"\] \{ ([^}]*) \}/.exec(css)![1]).toContain(
      'margin-bottom:3.0pt',
    )
  })

  it('resets the glyph shift and snapping multiple to the line it lays out with', () => {
    const rule = (css: string): string => /\[data-style="NoSpacing"\] \{ ([^}]*) \}/.exec(css)![1]
    // single line: Normal's 1.08 multiple must not shift its glyphs
    const single = rule(docStyleCss(parsedOff({ sizeHalfPoints: 22 })))
    expect(single).toContain('--doc-lead-top:initial')
    expect(single).toContain('--doc-line-mult:1')
    // docDefaults multiple
    const ddAuto = rule(
      docStyleCss(parsedOff({}, { lineRule: 'auto', lineRawTwips: 360, lineSpacing: 1.5 })),
    )
    expect(ddAuto).toContain('--doc-lead-top:initial')
    expect(ddAuto).toContain('--doc-line-mult:1.5')
    // docDefaults atLeast bottom-aligns by its own floor
    const ddAtLeast = rule(docStyleCss(parsedOff({}, { lineRule: 'atLeast', lineRawTwips: 480 })))
    expect(ddAtLeast).toMatch(/--doc-lead-top:calc\(max\(0px, \(24\.0pt - /)
    expect(ddAtLeast).not.toContain('--doc-line-mult')
    // the style's own rule still wins over docDefaults
    const own = rule(
      docStyleCss(
        parsedOff(
          { lineRule: 'auto', lineRawTwips: 480, lineSpacing: 2 },
          { lineRule: 'atLeast', lineRawTwips: 480 },
        ),
      ),
    )
    expect(own).toContain('--doc-lead-top:initial')
    expect(own).toContain('--doc-line-mult:2')
  })
})

describe('space after of a stray anchor line (probe 2026-11-26)', () => {
  const holder =
    '.doc-page > .doc-protected-floating-stray[data-line-style="Lead"]:has(> [data-style="Lead"].doc-textbox-stray)'

  it('moves the style space after onto the holder so it collapses with the next space before', () => {
    const css = docStyleCss(parsedWith('Lead', { spaceAfterTwips: 80 }))
    expect(css).toContain(`${holder} { margin-bottom:4.0pt }`)
    expect(css).toContain(`${holder} > [data-style="Lead"].doc-textbox-stray { margin-bottom:0 }`)
  })

  it('leaves auto, zero and contextual spacing on the line', () => {
    for (const display of [
      { spaceAfterAuto: true },
      { spaceAfterTwips: 0 },
      { spaceAfterTwips: 80, contextualSpacing: true },
    ] as StyleDisplay[])
      expect(docStyleCss(parsedWith('Lead', display))).not.toContain(
        'doc-protected-floating-stray[',
      )
  })
})
