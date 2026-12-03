import { describe, expect, it } from 'vitest'
import { readFile } from 'node:fs/promises'
import { resolve } from 'node:path'
import { createBlankPptx, listSlideLayouts, openPptx, savePptx } from '@genoffice/pptx-engine'
import { docxToText } from '@genoffice/file-parse'
import { runTxn } from '@genoffice/pptx-ops'
import JSZip from 'jszip'
import { insertOutlineSlides } from '../src/main/outline-slides'
import {
  MAX_OUTLINE_SLIDES,
  OUTLINE_EXTENSIONS,
  outlineKindFor,
  outlineLayoutPath,
  outlinePlaceholders,
  parseOutline,
} from '../src/shared/outline-import'
import { MENU_LAYOUT } from '../src/shared/menu-layout'

describe('an outline file read into slides', () => {
  it('plain text: a line without a tab starts a slide, each tab is one level deeper', () => {
    const text = 'Plan\n\tGoals\n\t\tRevenue\n\tRisks\n\nBudget\r\n\tQ1'
    expect(parseOutline(text, 'tabs')).toEqual([
      {
        title: 'Plan',
        bullets: [
          { level: 0, text: 'Goals' },
          { level: 1, text: 'Revenue' },
          { level: 0, text: 'Risks' },
        ],
      },
      { title: 'Budget', bullets: [{ level: 0, text: 'Q1' }] },
    ])
  })

  it('headings: level 1 starts a slide, deeper headings and what sits under them are body text', () => {
    const text = [
      '# Plan',
      '## Goals',
      '- Revenue',
      '  - Europe',
      'A sentence.',
      '# Budget',
      'Total',
      '```',
      '# not a heading',
      '```',
    ].join('\n')
    expect(parseOutline(text, 'markdown')).toEqual([
      {
        title: 'Plan',
        bullets: [
          { level: 0, text: 'Goals' },
          { level: 1, text: 'Revenue' },
          { level: 2, text: 'Europe' },
          { level: 1, text: 'A sentence.' },
        ],
      },
      { title: 'Budget', bullets: [{ level: 0, text: 'Total' }] },
    ])
  })

  it('a text with no heading at all is an outline of paragraphs', () => {
    expect(parseOutline('First\n\nSecond', 'markdown').map((s) => s.title)).toEqual([
      'First',
      'Second',
    ])
    expect(parseOutline('  \n', 'tabs')).toEqual([])
  })

  it('text before the first title becomes one, and levels stop at the deepest a slide has', () => {
    expect(parseOutline('\tOrphan\n\t\t\t\t\t\t\t\t\t\t\tDeep', 'tabs')).toEqual([
      { title: 'Orphan', bullets: [{ level: 8, text: 'Deep' }] },
    ])
  })

  it('a Word file: Heading 1 starts a slide, Heading 2 and the text under it are body levels', async () => {
    const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    const para = (text: string, style?: string) =>
      `<w:p>${style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : ''}<w:r><w:t>${text}</w:t></w:r></w:p>`
    const style = (id: string, name: string) =>
      `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/></w:style>`
    const zip = new JSZip()
    zip.file(
      'word/document.xml',
      `<w:document ${W}><w:body>${para('Plan', 'H1')}${para('Goals', 'H2')}${para('Revenue')}${para('Budget', 'H1')}</w:body></w:document>`,
    )
    zip.file(
      'word/styles.xml',
      `<w:styles ${W}>${style('H1', 'heading 1')}${style('H2', 'heading 2')}</w:styles>`,
    )
    const text = await docxToText(await zip.generateAsync({ type: 'uint8array' }))
    expect(parseOutline(text, outlineKindFor('docx'))).toEqual([
      {
        title: 'Plan',
        bullets: [
          { level: 0, text: 'Goals' },
          { level: 1, text: 'Revenue' },
        ],
      },
      { title: 'Budget', bullets: [] },
    ])
  })

  it('a list marker with nothing after it is not a line of the outline', async () => {
    expect(parseOutline('- \n-\t\n* Real\n', 'markdown')).toEqual([{ title: 'Real', bullets: [] }])
    expect(parseOutline('- \n', 'markdown')).toEqual([])
    const opened = await openPptx(await createBlankPptx())
    const lone = [{ title: '', bullets: [] }]
    expect(insertOutlineSlides(opened, 1, lone, (ops) => runTxn(opened, { ops }).applied)).toBe(
      'ok',
    )
  })

  it('a # inside a code fence does not make a headingless text one with headings', () => {
    const text = ['First', '```', '# a comment', '```', 'Second'].join('\n')
    expect(parseOutline(text, 'markdown')).toEqual([
      { title: 'First', bullets: [] },
      { title: 'Second', bullets: [] },
    ])
  })

  it('reads the kinds of file it has a reader for, and no legacy Word files', () => {
    expect([...OUTLINE_EXTENSIONS]).toEqual(['txt', 'rtf', 'md', 'markdown', 'docx'])
  })

  it('reads an RTF outline by its heading styles, as a Word outline is read', () => {
    const rtf = [
      '{\\rtf1\\ansi\\ansicpg1252\\uc1{\\fonttbl{\\f0 Arial;}}',
      '{\\stylesheet{\\s0 Normal;}{\\s1\\b heading 1;}{\\s2 heading 2;}{\\s7\\outlinelevel2 Sub;}}',
      '{\\info{\\title Not text}}',
      '\\pard\\s1 First {\\b slide}\\par',
      "\\pard\\s2 Point \\u8212?one \\'e9\\par",
      '\\pard\\s7 Deeper\\par',
      '\\pard Plain under it\\par',
      '\\pard\\outlinelevel0 Second \\{slide\\}\\par',
      '{\\*\\generator skipped;}\\pard\\ilvl1 {\\listtext\\tab 1.}Listed}',
    ].join('\n')
    expect(outlineKindFor('RTF')).toBe('rtf')
    expect(parseOutline(rtf, 'rtf')).toEqual([
      {
        title: 'First slide',
        bullets: [
          { level: 0, text: 'Point \u2014one \u00e9' },
          { level: 1, text: 'Deeper' },
          { level: 2, text: 'Plain under it' },
        ],
      },
      { title: 'Second {slide}', bullets: [{ level: 1, text: 'Listed' }] },
    ])
  })

  it('an RTF file without headings is read like plain text; one that is not RTF gives nothing', () => {
    const rtf = "{\\rtf1\\ansi\\ansicpg936 One\\par\\tab Two \\'d6\\'d0\\par Three\\par}"
    expect(parseOutline(rtf, 'rtf')).toEqual([
      { title: 'One', bullets: [{ level: 0, text: 'Two \u4e2d' }] },
      { title: 'Three', bullets: [] },
    ])
    expect(parseOutline('plain words', 'rtf')).toEqual([])
  })

  it('past the slide cap, the slides left out take their body lines with them', () => {
    const text = Array.from({ length: MAX_OUTLINE_SLIDES + 2 }, (_, i) => `T${i}\n\tb${i}`).join(
      '\n',
    )
    const slides = parseOutline(text, 'tabs')
    expect(slides).toHaveLength(MAX_OUTLINE_SLIDES)
    expect(slides.at(-1)).toEqual({
      title: `T${MAX_OUTLINE_SLIDES - 1}`,
      bullets: [{ level: 0, text: `b${MAX_OUTLINE_SLIDES - 1}` }],
    })
  })

  it('a heading keeps a # that is part of its text; only a closing run after a space goes', () => {
    const text = ['# C#', '## F#', '# Closed ##', '## Also closed #'].join('\n')
    expect(parseOutline(text, 'markdown')).toEqual([
      { title: 'C#', bullets: [{ level: 0, text: 'F#' }] },
      { title: 'Closed', bullets: [{ level: 0, text: 'Also closed' }] },
    ])
  })

  it('only plain text is read by tabs', () => {
    expect(['txt', 'TXT', 'md', 'docx'].map(outlineKindFor)).toEqual([
      'tabs',
      'tabs',
      'markdown',
      'markdown',
    ])
  })

  it('takes the title-and-content layout by type, else the first with a title over a body', () => {
    const ph = (...types: string[]) => types.map((type) => ({ type }))
    expect(
      outlineLayoutPath([
        { path: 'a', layoutType: 'title', placeholders: ph('ctrTitle', 'subTitle') },
        { path: 'b', layoutType: 'obj', placeholders: ph('title', '') },
      ]),
    ).toBe('b')
    expect(
      outlineLayoutPath([
        { path: 'a', layoutType: 'blank', placeholders: [] },
        { path: 'c', layoutType: '', placeholders: ph('title', 'body') },
      ]),
    ).toBe('c')
    expect(outlineLayoutPath([{ path: 'a', layoutType: 'blank', placeholders: [] }])).toBeNull()
  })

  it('finds the title and the body among a new slide’s placeholders', () => {
    expect(
      outlinePlaceholders([
        { id: 'p', type: 'picture' },
        { id: 't', type: 'text', placeholder: 'title' },
        { id: 'n', type: 'text', placeholder: 'sldNum' },
        { id: 'b', type: 'text', placeholder: 'body' },
      ]),
    ).toEqual({ title: 't', body: 'b' })
    expect(outlinePlaceholders([{ id: 'x', type: 'shape' }])).toEqual({})
  })

  const savedText = async (opened: Awaited<ReturnType<typeof openPptx>>) => {
    const reopened = await openPptx(await savePptx(opened))
    return reopened.deck.slides.map((slide) =>
      slide.elements
        .flatMap((el) =>
          'text' in el && el.text
            ? el.text.paragraphs.map((p) => ({
                level: p.level ?? 0,
                text: p.runs.map((r) => r.text).join(''),
              }))
            : [],
        )
        .filter((p) => p.text),
    )
  }
  const outline = parseOutline('# Plan\n## Goals\n- Revenue\n# Budget', 'markdown')
  const expected = [
    [
      { level: 0, text: 'Plan' },
      { level: 0, text: 'Goals' },
      { level: 1, text: 'Revenue' },
    ],
    [{ level: 0, text: 'Budget' }],
  ]

  it('a deck with only a Blank layout gets a title box over a bulleted body box per item', async () => {
    const opened = await openPptx(await createBlankPptx())
    expect(insertOutlineSlides(opened, 1, outline, (ops) => runTxn(opened, { ops }).applied)).toBe(
      'ok',
    )
    expect((await savedText(opened)).slice(1)).toEqual(expected)
    const body = opened.deck.slides[1]!.elements[1]!
    expect('text' in body && body.text?.paragraphs.map((p) => p.bullet?.type)).toEqual([
      'char',
      'char',
    ])
  })

  it('a deck with a title-and-content layout takes that layout, and placeholders where it gives any', async () => {
    const bytes = await readFile(
      resolve(__dirname, '../../../packages/pptx-engine/tests/fixtures/01_standard_business.pptx'),
    )
    const opened = await openPptx(new Uint8Array(bytes))
    const count = opened.deck.slides.length
    const layout = outlineLayoutPath(listSlideLayouts(opened.archive))
    expect(layout).not.toBeNull()
    expect(
      insertOutlineSlides(opened, count, outline, (ops) => runTxn(opened, { ops }).applied),
    ).toBe('ok')
    const saved = await savedText(opened)
    expect(saved).toHaveLength(count + 2)
    expect(saved.slice(count)).toEqual(expected)
    const chain = opened.archive.resolveSlideChain(opened.deck.slides[count]!.path)
    expect(chain.layoutPath).toBe(layout)
  })

  it('stops and says so when a step is refused', async () => {
    const opened = await openPptx(await createBlankPptx())
    expect(insertOutlineSlides(opened, 1, [{ title: 'A', bullets: [] }], () => false)).toBe(
      'failed',
    )
  })
})

describe('Slides From in the menu bar, and the pages picked to reuse', () => {
  it('sits after Duplicate Slide in Insert, with Reuse Slides before Outline', () => {
    const insert = MENU_LAYOUT.find((top) => top.label === 'menuInsert')!.items
    const at = insert.indexOf('duplicate-slide')
    expect(insert[at + 1]).toEqual({
      submenu: 'menuSlidesFrom',
      items: ['reuse-slides', 'import-outline'],
    })
  })

  it('File starts with New Presentation, New from Template, Open, Open Recent', () => {
    const file = MENU_LAYOUT.find((top) => top.label === 'menuFile')!.items
    expect(file.slice(0, 4)).toEqual([
      { slot: 'new-presentation' },
      'new-from-template',
      'open',
      { slot: 'open-recent' },
    ])
  })
})
