/**
 * Word pair-kerns Latin text only under w:kern (and only from its half-point size
 * threshold up); Chromium kerns every run by default. Document text therefore
 * renders with font-kerning:none unless the document, style or run asks;
 * complex-script runs keep the face's features (Word shapes them in full)
 * (SAS batch 2: unkerned Calibri lines 0.7-1.9px over a cell width wrapped in
 * Word but not in GenOffice).
 */
import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { DOMSerializer } from '@tiptap/pm/model'
import { TextSelection } from '@tiptap/pm/state'
import {
  parseDocx,
  type ParsedDocFull,
  type Run,
  type StyleDisplay,
  type StyleInfo,
  type TextboxDisplay,
} from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { charSpacingAttrs, charSpacingFromAttrs } from '../src/renderer/components/FontDialog'
import { docStyleCss } from '../src/renderer/doc-style-css'
import { blocksToPmDoc, runKerns } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { collectRevisions, rejectCurrentRevision } from '../src/renderer/editor/revisions'
import { renderTextboxSpec } from '../src/renderer/editor/protected-render'
import { TextStyleMark } from '../src/renderer/editor/marks'
import { fontKerningCss, wordKerns } from '../src/renderer/line-metrics'
import {
  otfTypographyOn,
  wordFaceKerning,
  wordKernsFace,
} from '../src/renderer/text-layout/font-rules'

;(globalThis as { CSS?: unknown }).CSS ??= { escape: (s: string) => s }

function parsedWith(
  docDefaults: ParsedDocFull['docDefaults'],
  styles: Array<[string, StyleDisplay]> = [],
): ParsedDocFull {
  const map = new Map<string, StyleInfo>()
  for (const [styleId, display] of styles) {
    map.set(styleId, { styleId, name: styleId, type: 'paragraph', display } as StyleInfo)
  }
  return { styles: map, docDefaults, blocks: [] } as unknown as ParsedDocFull
}

const DOC_KERN_RULE = '.page-wrap, .note-measure, .doc-page, .pv-page { font-kerning:normal }'

describe('wordKerns', () => {
  it('follows the w:kern threshold against the run size', () => {
    expect(wordKerns(undefined, 22)).toBeUndefined()
    expect(wordKerns(0, 22)).toBe(false)
    expect(wordKerns(2, 22)).toBe(true)
    expect(wordKerns(28, 22)).toBe(false)
    expect(wordKerns(28, 56)).toBe(true)
    expect(wordKerns(28, undefined)).toBe(true)
    expect(fontKerningCss({ kernHalfPoints: 0 })).toBe('none')
    expect(fontKerningCss({ kernHalfPoints: 2, sizeHalfPoints: 20 })).toBe('normal')
    expect(fontKerningCss({})).toBeNull()
  })
})

describe('docStyleCss kerning', () => {
  it('leaves the styles.css font-kerning:none default for documents without w:kern', () => {
    expect(docStyleCss(parsedWith({ sizeHalfPoints: 22 }))).not.toContain('font-kerning')
  })

  it('turns kerning on document-wide for a docDefaults w:kern below the base size', () => {
    expect(docStyleCss(parsedWith({ sizeHalfPoints: 22, kernHalfPoints: 2 }))).toContain(
      DOC_KERN_RULE,
    )
    expect(docStyleCss(parsedWith({ sizeHalfPoints: 22, kernHalfPoints: 28 }))).not.toContain(
      DOC_KERN_RULE,
    )
  })

  it('resolves style-level w:kern against the style size, falling back to the document size', () => {
    const css = docStyleCss(
      parsedWith({ sizeHalfPoints: 22 }, [
        ['Title', { kernHalfPoints: 28, sizeHalfPoints: 56 }],
        ['Small', { kernHalfPoints: 28 }],
        ['Plain', { kernHalfPoints: 0 }],
      ]),
    )
    expect(css).toMatch(/\[data-style="Title"\] \{[^}]*font-kerning:normal/)
    expect(css).toMatch(/\[data-style="Small"\] \{[^}]*font-kerning:none/)
    expect(css).toMatch(/\[data-style="Plain"\] \{[^}]*font-kerning:none/)
  })

  it('re-tests an inherited docDefaults threshold against a style that only sets its size', () => {
    const css = docStyleCss(
      parsedWith({ sizeHalfPoints: 22, kernHalfPoints: 28 }, [
        ['Heading1', { sizeHalfPoints: 32 }],
        ['Body', { sizeHalfPoints: 24 }],
        ['NoSize', { bold: true }],
      ]),
    )
    expect(css).not.toContain(DOC_KERN_RULE)
    expect(css).toMatch(/\[data-style="Heading1"\] \{[^}]*font-kerning:normal/)
    expect(css).toMatch(/\[data-style="Body"\] \{[^}]*font-kerning:none/)
    expect(css).not.toMatch(/\[data-style="NoSize"\] \{[^}]*font-kerning/)
  })
})

describe('kerning under w14 OpenType typography', () => {
  const SS5 = { ligatures: 'all', stylisticSets: [5], cntxtAlts: true }

  it('leaves a legacy-kern-only face unkerned when the run asks for OpenType features', () => {
    expect(otfTypographyOn(undefined)).toBe(false)
    expect(otfTypographyOn({ ligatures: 'none', numForm: 'default', stylisticSets: [] })).toBe(
      false,
    )
    expect(otfTypographyOn({ ligatures: 'standardContextual' })).toBe(true)
    expect(otfTypographyOn({ cntxtAlts: true })).toBe(true)
    expect(wordKernsFace(20, 22, 'Garamond', SS5)).toBe(false)
    expect(wordKernsFace(20, 22, 'Garamond', undefined)).toBe(true)
    // Times New Roman kerns through GPOS: Word keeps kerning it
    expect(wordKernsFace(2, 24, 'Times New Roman', { ligatures: 'standardContextual' })).toBe(true)
    expect(wordKernsFace(undefined, 22, 'Garamond', SS5)).toBeUndefined()
    expect(wordKernsFace(28, 22, 'Garamond', undefined)).toBe(false)
  })

  // Word for Mac 16.115's own font files: GPOS kern, a legacy 'kern' table only, or neither
  it('reads the kerning source of the face Word draws from its own copy', () => {
    expect(wordFaceKerning('Times New Roman')).toBe('unlisted')
    expect(wordFaceKerning('Calibri')).toBe('unlisted')
    expect(wordFaceKerning(' GARAMOND ')).toBe('legacy')
    expect(wordFaceKerning('Gill Sans MT')).toBe('legacy')
    expect(wordFaceKerning('Bookman Old Style')).toBe('none')
    expect(wordFaceKerning('Verdana')).toBe('legacy')
    expect(wordFaceKerning('Verdana', true)).toBe('none')
    expect(wordFaceKerning('Verdana', false, true)).toBe('none')
    expect(wordFaceKerning(undefined)).toBe('unlisted')
  })

  it('never kerns a face Word has no kerning for, and unkerns legacy faces under w14 only', () => {
    // macOS Bookman Old Style carries a 'kern' table; Word's copy carries none
    expect(wordKernsFace(20, 22, 'Bookman Old Style', undefined)).toBe(false)
    expect(wordKernsFace(20, 22, 'Gill Sans MT', undefined)).toBe(true)
    expect(wordKernsFace(20, 22, 'Gill Sans MT', { ligatures: 'standard' })).toBe(false)
    expect(wordKernsFace(20, 22, 'Verdana', undefined, true)).toBe(false)
    expect(wordKernsFace(20, 22, 'Verdana', undefined)).toBe(true)
    expect(wordKernsFace(20, 22, 'Calibri', { ligatures: 'all', cntxtAlts: true })).toBe(true)
    expect(wordKernsFace(undefined, 22, 'Bookman Old Style', undefined)).toBeUndefined()
  })

  // a manuscript: Normal = Garamond 11pt, w:kern 20, w14 ligatures all + ss05 + calt
  const manuscriptLike = (compatibilityMode: number, extra: Array<[string, StyleInfo]> = []) => {
    const styles = new Map<string, StyleInfo>([
      [
        'Normal',
        {
          styleId: 'Normal',
          name: 'Normal',
          type: 'paragraph',
          isDefault: true,
          display: { fontAscii: 'Garamond', kernHalfPoints: 20, sizeHalfPoints: 22, otf: SS5 },
        } as StyleInfo,
      ],
      ...extra,
    ])
    return docStyleCss({
      styles,
      docDefaults: {},
      compatibilityMode,
      blocks: [],
    } as unknown as ParsedDocFull)
  }

  it('keeps a Garamond Normal with OpenType features unkerned, as Word prints it', () => {
    expect(manuscriptLike(15)).not.toContain(DOC_KERN_RULE)
    // before Word 2010 layout the w14 elements do nothing and the kern table applies
    expect(manuscriptLike(12)).toContain(DOC_KERN_RULE)
  })

  it('kerns a style that leaves the face for one kerned through GPOS', () => {
    const heading = {
      styleId: 'Heading',
      name: 'Heading',
      type: 'paragraph',
      display: { fontAscii: 'Arial', kernHalfPoints: 20, sizeHalfPoints: 22, otf: SS5 },
    } as StyleInfo
    expect(manuscriptLike(15, [['Heading', heading]])).toMatch(
      /\[data-style="Heading"\] \{[^}]*font-kerning:normal/,
    )
  })
})

describe('docStyleCss table-style kerning', () => {
  it('applies the table style rPr w:kern to cell text', () => {
    const styles = new Map<string, StyleInfo>()
    styles.set('Grid', {
      styleId: 'Grid',
      name: 'Grid',
      type: 'table',
      tableDisplay: { wholeTable: { kernHalfPoints: 0 } },
    } as StyleInfo)
    const css = docStyleCss({
      styles,
      docDefaults: { sizeHalfPoints: 22, kernHalfPoints: 2 },
      blocks: [],
    } as unknown as ParsedDocFull)
    expect(css).toContain(DOC_KERN_RULE)
    expect(css).toMatch(/table\[data-tbl-style="Grid"\] td, [^{]*th \{[^}]*font-kerning:none/)
  })

  it('leaves cell text unkerned under a table style w:kern when the document face cannot kern', () => {
    const tableKern = (asciiFont: string) => {
      const styles = new Map<string, StyleInfo>()
      styles.set('Grid', {
        styleId: 'Grid',
        name: 'Grid',
        type: 'table',
        tableDisplay: { wholeTable: { kernHalfPoints: 2 } },
      } as StyleInfo)
      return docStyleCss({
        styles,
        docDefaults: { sizeHalfPoints: 22, asciiFont },
        blocks: [],
      } as unknown as ParsedDocFull)
    }
    const cells = (value: string) =>
      new RegExp(`table\\[data-tbl-style="Grid"\\] td, [^{]*th \\{[^}]*font-kerning:${value}`)
    expect(tableKern('Calibri')).toMatch(cells('normal'))
    expect(tableKern('Consolas')).toMatch(cells('none'))
  })
})

describe('kerning of a run in its own face', () => {
  const inherited = (ascii: string, own: Partial<Run> = {}): Run =>
    ({
      text: 'AV',
      ...own,
      effective: { fonts: { ascii }, sizeHalfPoints: 22, kernHalfPoints: 2 },
    }) as unknown as Run

  it('a run with its own face only ever turns an inherited w:kern off', () => {
    expect(runKerns(inherited('Arial', { fontAscii: 'Arial' }))).toBeNull()
    expect(runKerns(inherited('Times New Roman', { fontAscii: 'Times New Roman' }))).toBeNull()
    expect(runKerns(inherited('Consolas', { fontAscii: 'Consolas' }))).toBe(false)
    expect(runKerns(inherited('Century Gothic'))).toBeNull()
    expect(runKerns({ text: 'AV', fontAscii: 'Arial' } as Run)).toBeNull()
  })

  it('the Font dialog writes kerning off for a face Word cannot kern', () => {
    const state = { ...charSpacingFromAttrs({}, 11), kern: true, kernPt: 8 }
    const touched = new Set(['kern'])
    expect(charSpacingAttrs(state, touched, {}, 22, { font: 'Arial' })).toMatchObject({
      kernHalfPoints: 16,
      kern: true,
    })
    expect(charSpacingAttrs(state, touched, {}, 22, { font: 'Consolas' })).toMatchObject({
      kernHalfPoints: 16,
      kern: false,
    })
    expect(charSpacingAttrs(state, touched, {}, 22, { font: 'Verdana', bold: true })).toMatchObject(
      { kern: false },
    )
    expect(
      charSpacingAttrs(state, touched, {}, 22, { font: 'Garamond', otf: { ligatures: 'all' } }),
    ).toMatchObject({ kern: false })
  })

  it('rejecting a format change restores kerning by the recorded face', async () => {
    const rejected = async (face: string) => {
      const bytes = await buildDocx({
        bodyXml:
          `<w:p><w:r><w:rPr><w:b/>` +
          `<w:rPrChange w:id="9" w:author="Reviewer"><w:rPr>` +
          `<w:rFonts w:ascii="${face}" w:hAnsi="${face}"/><w:kern w:val="2"/><w:sz w:val="22"/>` +
          `</w:rPr></w:rPrChange></w:rPr><w:t>x</w:t></w:r></w:p>`,
      })
      const parsed = await parseDocx(bytes)
      const editor = new Editor({
        extensions: editorExtensions,
        content: blocksToPmDoc(parsed.blocks),
      })
      const rpr = collectRevisions(editor.state.doc).find((r) => r.kind === 'rPrChange')!
      editor.view.dispatch(
        editor.state.tr.setSelection(TextSelection.create(editor.state.doc, rpr.from + 1)),
      )
      rejectCurrentRevision(editor)
      let attrs: Record<string, unknown> = {}
      editor.state.doc.descendants((node) => {
        const ts = node.marks.find((m) => m.type.name === 'docTextStyle')
        if (node.isText && ts) attrs = ts.attrs
      })
      editor.destroy()
      return attrs
    }
    expect(await rejected('Arial')).toMatchObject({ kernHalfPoints: 2, kern: true })
    expect(await rejected('Consolas')).toMatchObject({ kernHalfPoints: 2, kern: false })
  })
})

describe('run-level kerning', () => {
  it('renders the docTextStyle kern attr as font-kerning', () => {
    const spec = TextStyleMark.config.renderHTML!.call(TextStyleMark as never, {
      mark: { attrs: { kern: true } } as never,
      HTMLAttributes: {},
    }) as [string, Record<string, string>]
    expect(spec[1].style).toContain('font-kerning:normal')
    const off = TextStyleMark.config.renderHTML!.call(TextStyleMark as never, {
      mark: { attrs: { kern: false } } as never,
      HTMLAttributes: {},
    }) as [string, Record<string, string>]
    expect(off[1].style).toContain('font-kerning:none')
  })

  it('emits font-kerning on protected-render runs', () => {
    const box: TextboxDisplay = {
      paras: [
        {
          runs: [{ text: 'A', kernHalfPoints: 2 }, { text: 'B', kernHalfPoints: 0 }, { text: 'C' }],
        },
      ],
    }
    const dom = DOMSerializer.renderSpec(document, renderTextboxSpec(box) as never)
      .dom as HTMLElement
    const spans = [...dom.querySelectorAll('span')].filter((s) => !s.children.length)
    expect(spans[0].style.fontKerning).toBe('normal')
    expect(spans[1].style.fontKerning).toBe('none')
    expect(spans[2].style.fontKerning).toBe('')
  })
})

describe('complex-script spans', () => {
  it('styles.css restores OpenType ligatures and kerning on cs runs', () => {
    const css = readFileSync(
      join(dirname(fileURLToPath(import.meta.url)), '../src/renderer/styles.css'),
      'utf8',
    ).replace(/\/\*[\s\S]*?\*\//g, '')
    const m = /:is\(\.doc-page, \.page-hf\) span:is\(\.doc-cs, \[data-cs\]\) \{([^}]*)\}/.exec(css)
    expect(m).not.toBeNull()
    expect(m![1]).toContain('font-variant-ligatures: normal')
    expect(m![1]).toContain('font-feature-settings: normal')
    expect(m![1]).toContain('font-kerning: normal')
  })
})
