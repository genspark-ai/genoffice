/**
 * A header or footer paragraph carries the spacing the engine resolved, and a
 * resolved 0 is not stored. A paragraph whose own pPr says w:before="0" /
 * w:after="0" under a style with spacing therefore reaches the editor with no
 * value, and the editor has to lay that out as 0, not as its style's spacing:
 * inside the page the style rules reach the paragraph being edited.
 */
import { afterEach, describe, expect, it } from 'vitest'
import type { Editor } from '@tiptap/core'
import JSZip from 'jszip'
import {
  parseDocx,
  saveDocx,
  type HeaderFooter,
  type HfParagraph,
  type SaveBlock,
} from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { docStyleCss } from '../src/renderer/doc-style-css'
import { subscribeSubEditorState } from '../src/renderer/editor/active-editor'
import { hfFlowSpacingPx } from '../src/renderer/editor/hf-dom'
import {
  hfUnstatedSpacingOf,
  mountHfEditor,
  type HfEditorHandle,
  type HfUnstatedSpacing,
} from '../src/renderer/editor/hf-editor'

;(globalThis as { CSS?: unknown }).CSS ??= { escape: (s: string) => s }

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const style = (id: string, spacing: string) =>
  `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/>` +
  `<w:basedOn w:val="Normal"/><w:pPr>${spacing}</w:pPr></w:style>`
const STYLES =
  style(
    'Gap',
    '<w:spacing w:before="120" w:beforeAutospacing="1" w:after="240" w:afterAutospacing="1"/>',
  ) +
  style('Plain', '<w:spacing w:before="200" w:after="100"/>') +
  style(
    'Web',
    '<w:spacing w:before="0" w:beforeAutospacing="1" w:after="0" w:afterAutospacing="1"/>',
  )
const ZERO_OFF =
  '<w:spacing w:before="0" w:beforeAutospacing="0" w:after="0" w:afterAutospacing="0"/>'
const ZERO = '<w:spacing w:before="0" w:after="0"/>'
const OFF = '<w:spacing w:beforeAutospacing="0" w:afterAutospacing="0"/>'
const para = (styleId: string, spacing: string, text: string) =>
  `<w:p><w:pPr><w:pStyle w:val="${styleId}"/>${spacing}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`

/** name, pPr, and the space before / after (pt) Word gives it */
const CASES: Array<[string, string, string, number, number]> = [
  ['auto style, zero and auto off', 'Gap', ZERO_OFF, 0, 0],
  ['plain style, zero and auto off', 'Plain', ZERO_OFF, 0, 0],
  ['plain style, zero', 'Plain', ZERO, 0, 0],
  ['auto style, auto off', 'Gap', OFF, 6, 12],
  ['auto style whose literal is 0, auto off', 'Web', OFF, 0, 0],
  ['auto style', 'Gap', '', 14, 14],
  ['plain style', 'Plain', '', 10, 5],
]
const TABLE =
  '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>' +
  '<w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>' +
  para('Plain', '', 'cell lead') +
  para('Plain', ZERO_OFF, 'cell zero') +
  para('Plain', '', 'cell tail') +
  '</w:tc></w:tr></w:tbl>'
const part = (tag: 'hdr' | 'ftr', table = false) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:${tag} ${NS}>` +
  (table
    ? `${TABLE}<w:p/>`
    : CASES.map(([name, styleId, spacing]) => para(styleId, spacing, name)).join('')) +
  `</w:${tag}>`

async function open(table = false) {
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
  const type = 'application/vnd.openxmlformats-officedocument.wordprocessingml.'
  const parsed = await parseDocx(
    await buildDocx({
      bodyXml: '<w:p><w:r><w:t>body</w:t></w:r></w:p>',
      extraStylesXml: STYLES,
      extraRels:
        `<Relationship Id="rId70" Type="${rel}footer" Target="footer1.xml"/>` +
        `<Relationship Id="rId71" Type="${rel}header" Target="header1.xml"/>`,
      extraParts: [
        { path: 'word/footer1.xml', xml: part('ftr', table), contentType: `${type}footer+xml` },
        { path: 'word/header1.xml', xml: part('hdr', table), contentType: `${type}header+xml` },
      ],
      sectPrExtra:
        '<w:headerReference w:type="default" r:id="rId71"/>' +
        '<w:footerReference w:type="default" r:id="rId70"/>',
    }),
  )
  return parsed
}

const handles: HfEditorHandle[] = []
afterEach(() => {
  for (const h of handles.splice(0)) if (!h.editor.isDestroyed) h.exit()
})
function mount(
  value: HeaderFooter,
  onCommit: (next: HeaderFooter) => void = () => {},
  unstatedSpacing?: HfUnstatedSpacing,
) {
  const host = document.createElement('div')
  document.body.append(host)
  const handle = mountHfEditor(host, {
    value,
    pageNo: '1',
    pageTotal: '1',
    spellcheck: false,
    unstatedSpacing,
    onCommit,
    onExit: () => host.remove(),
  })
  handles.push(handle)
  return { host, handle, editor: handle.editor as Editor }
}

const declOf = (el: Element, prop: string) =>
  (el.getAttribute('style') ?? '')
    .split(';')
    .map((d) => d.trim())
    .find((d) => d.startsWith(`${prop}:`))
    ?.slice(prop.length + 1)
    .trim()

/** what the paragraph being edited is given where the style rules reach it (pt) */
function editedPt(css: string, el: Element, prop: 'margin-top' | 'margin-bottom'): number {
  const inline = declOf(el, prop)
  if (inline !== undefined && !inline.startsWith('var(')) return parseFloat(inline)
  const lit = prop === 'margin-top' ? '--sp-lit-b' : '--sp-lit-a'
  const read = inline === undefined ? prop : lit
  // its style's rule, then the rule every block has
  const styleId = el.getAttribute('data-style')
  const rules = [...css.matchAll(/([^{}]+)\{([^{}]*)\}/g)]
  const reach = [
    ...rules.filter(([, sel]) => sel.trim() === `.doc-page [data-style="${styleId}"]`).reverse(),
    ...rules
      .filter(([, sel]) => sel.split(',').some((x) => x.trim() === '.doc-page .doc-textbox-para'))
      .reverse(),
  ]
  for (const [, , body] of reach) {
    const m = new RegExp(`(?:^|;)\\s*${read}:([^;]+)`).exec(body)
    if (m) return parseFloat(m[1])
  }
  throw new Error(`no ${read} for ${el.getAttribute('data-style')}`)
}

describe.each(['header', 'footer'] as const)('a %s paragraph being edited', (kind) => {
  it.each(CASES)('%s: spaced as the strip shows it', async (name, _style, _pPr, before, after) => {
    const parsed = await open()
    const css = docStyleCss(parsed)
    const p = parsed[`${kind}Paras`]!.find((x) => x.runs[0]?.text === name)!
    // the strip, and the first header / last footer beside the page
    const shown = hfFlowSpacingPx([p], []).paras[0]
    expect([(shown.top ?? 0) * 0.75, (shown.bottom ?? 0) * 0.75]).toEqual([before, after])
    const el = mount({ text: '', paras: [p] }).host.querySelector('.doc-textbox-para')!
    // inside the page, where the style rules apply
    expect([editedPt(css, el, 'margin-top'), editedPt(css, el, 'margin-bottom')]).toEqual([
      before,
      after,
    ])
    // beside the page nothing but the paragraph's own declarations applies
    expect(el.getAttribute('style') ?? '').not.toContain('--sp-lit-')
    expect([
      parseFloat(declOf(el, 'margin-top') ?? '0'),
      parseFloat(declOf(el, 'margin-bottom') ?? '0'),
    ]).toEqual([before, after])
  })

  it('a table cell paragraph with a zero of its own is not given its style spacing', async () => {
    const parsed = await open(true)
    const css = docStyleCss(parsed)
    const { host } = mount({ text: '', paras: parsed[`${kind}Paras`]! })
    const cell = (text: string) =>
      [...host.querySelectorAll('.doc-textbox-para')].find((el) => el.textContent === text)!
    expect([
      editedPt(css, cell('cell zero'), 'margin-top'),
      editedPt(css, cell('cell zero'), 'margin-bottom'),
    ]).toEqual([0, 0])
    expect([
      editedPt(css, cell('cell lead'), 'margin-top'),
      editedPt(css, cell('cell lead'), 'margin-bottom'),
    ]).toEqual([10, 5])
  })

  it('a paragraph typed after one of them is laid out the same way', async () => {
    const parsed = await open()
    const css = docStyleCss(parsed)
    const p = parsed[`${kind}Paras`]!.find((x) => x.runs[0]?.text === CASES[0][0])!
    const { editor, host } = mount({ text: '', paras: [p] })
    editor.commands.focus('end')
    editor.commands.splitBlock()
    editor.commands.insertContent('next')
    const els = [...host.querySelectorAll('.doc-textbox-para')]
    expect(els).toHaveLength(2)
    for (const el of els)
      expect([editedPt(css, el, 'margin-top'), editedPt(css, el, 'margin-bottom')]).toEqual([0, 0])
  })

  it('saves the spacing as it was written', async () => {
    const parsed = await open()
    const paras = parsed[`${kind}Paras`] as HfParagraph[]
    const saveBlocks: SaveBlock[] = parsed.blocks
      .filter((b) => !b.hidden && b.docxIndex !== null)
      .map((b) => ({ kind: 'original', docxIndex: b.docxIndex! }))
    let committed: HeaderFooter | null = null
    const { editor, handle } = mount({ text: '', paras }, (next) => (committed = next))
    editor.commands.focus('end')
    editor.commands.insertContent(' edited')
    handle.exit()
    expect(committed).not.toBeNull()
    committed!.paras!.forEach((p, i) => {
      expect([p.spaceBefore, p.spaceAfter, p.spaceBeforeAuto, p.spaceAfterAuto]).toEqual([
        paras[i].spaceBefore,
        paras[i].spaceAfter,
        paras[i].spaceBeforeAuto,
        paras[i].spaceAfterAuto,
      ])
    })
    const saved = await saveDocx(parsed, saveBlocks, { [kind]: committed! })
    const xml = await (await JSZip.loadAsync(saved)).file(`word/${kind}1.xml`)!.async('string')
    expect(xml).toContain('edited')
    const spacings = [...xml.matchAll(/<w:p>(?:<w:pPr>(.*?)<\/w:pPr>)?/g)].map(
      ([, pPr]) => /<w:spacing[^>]*\/>/.exec(pPr ?? '')?.[0] ?? '',
    )
    // every paragraph but the edited last one keeps its bytes
    expect(spacings.slice(0, -1)).toEqual(CASES.slice(0, -1).map(([, , spacing]) => spacing))
    const again = (await parseDocx(saved))[`${kind}Paras`]!
    again.forEach((p, i) =>
      expect([p.spaceBefore, p.spaceAfter]).toEqual([paras[i].spaceBefore, paras[i].spaceAfter]),
    )
  })
})

/**
 * A paragraph made in the editor (the line an empty part opens with, one put in
 * by a command or a paste) has stated nothing: it takes the style and document
 * spacing the saved file will resolve for it, 8pt after in these documents.
 */
describe.each(['header', 'footer'] as const)('a %s paragraph made while editing', (kind) => {
  const spacingOf = (css: string, el: Element) => [
    editedPt(css, el, 'margin-top'),
    editedPt(css, el, 'margin-bottom'),
  ]
  const inlineOf = (el: Element) => [declOf(el, 'margin-top'), declOf(el, 'margin-bottom')]

  it('the line an empty part opens with is spaced as the reopened file is', async () => {
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml: '<w:p><w:r><w:t>body</w:t></w:r></w:p>',
        extraStylesXml: STYLES,
      }),
    )
    const css = docStyleCss(parsed)
    let committed: HeaderFooter | null = null
    const { editor, handle, host } = mount({ text: '' }, (next) => (committed = next))
    const line = () => host.querySelector('.doc-textbox-para')!
    expect(editor.state.doc.firstChild!.attrs.resolvedSpacing).toBe(false)
    expect(inlineOf(line())).toEqual([undefined, undefined])
    expect(spacingOf(css, line())).toEqual([0, 8])
    editor.commands.focus('end')
    editor.commands.insertContent('typed')
    expect(spacingOf(css, line())).toEqual([0, 8])
    handle.exit()
    const saveBlocks: SaveBlock[] = parsed.blocks
      .filter((b) => !b.hidden && b.docxIndex !== null)
      .map((b) => ({ kind: 'original', docxIndex: b.docxIndex! }))
    const saved = await saveDocx(parsed, saveBlocks, { [kind]: committed! })
    const again = (await parseDocx(saved))[`${kind}Paras`]!
    expect(again[0].runs[0].text).toBe('typed')
    expect([again[0].spaceBefore ?? 0, again[0].spaceAfter ?? 0]).toEqual([0, 160])
    // read back, it is the model's and states its 8pt itself
    const reopened = mount({ text: '', paras: again }).host.querySelector('.doc-textbox-para')!
    expect(inlineOf(reopened)).toEqual(['0pt', '8pt'])
  })

  it('a paragraph put in by a command or a paste is not pinned to 0', async () => {
    const parsed = await open()
    const css = docStyleCss(parsed)
    const zero = parsed[`${kind}Paras`]!.find((x) => x.runs[0]?.text === CASES[0][0])!
    const { editor, host } = mount({ text: '', paras: [zero] })
    editor.commands.insertContentAt(editor.state.doc.content.size, {
      type: 'docParagraph',
      content: [{ type: 'text', text: 'inserted' }],
    })
    editor.commands.focus('end')
    // parsed as a paste is
    editor.commands.insertContent('<p>pasted one</p><p>pasted two</p>')
    const byText = (text: string) =>
      [...host.querySelectorAll('.doc-textbox-para')].find((el) => el.textContent === text)!
    for (const text of ['inserted', 'pasted two']) {
      expect(inlineOf(byText(text))).toEqual([undefined, undefined])
      expect(spacingOf(css, byText(text))).toEqual([0, 8])
    }
    // the paragraph the model brought keeps its zero
    expect(spacingOf(css, byText(CASES[0][0]))).toEqual([0, 0])
  })

  it.each([
    ['of the default style', null, 0, 8],
    ['of a style with spacing', 'Plain', 10, 5],
    ['of a style with auto spacing', 'Gap', 14, 14],
  ] as const)(
    'one %s is spaced alike while edited, in the strip and reopened',
    async (_name, styleId, before, after) => {
      const parsed = await open()
      const zero = parsed[`${kind}Paras`]!.find((x) => x.runs[0]?.text === CASES[0][0])!
      let committed: HeaderFooter | null = null
      const { editor, handle, host } = mount(
        { text: '', paras: [zero] },
        (next) => (committed = next),
        hfUnstatedSpacingOf(parsed),
      )
      editor.commands.insertContentAt(editor.state.doc.content.size, {
        type: 'docParagraph',
        attrs: { styleId },
        content: [{ type: 'text', text: 'made' }],
      })
      const made = [...host.querySelectorAll('.doc-textbox-para')].find(
        (el) => el.textContent === 'made',
      )!
      // stated on the paragraph: the same inside the page and beside it
      expect(inlineOf(made)).toEqual([`${before}pt`, `${after}pt`])
      handle.exit()
      const strip = hfFlowSpacingPx(committed!.paras!, []).paras[1]
      expect([(strip.top ?? 0) * 0.75, (strip.bottom ?? 0) * 0.75]).toEqual([before, after])
      const saveBlocks: SaveBlock[] = parsed.blocks
        .filter((b) => !b.hidden && b.docxIndex !== null)
        .map((b) => ({ kind: 'original', docxIndex: b.docxIndex! }))
      const saved = await saveDocx(parsed, saveBlocks, { [kind]: committed! })
      const again = (await parseDocx(saved))[`${kind}Paras`]!
      expect(again[1].runs[0].text).toBe('made')
      expect([(again[1].spaceBefore ?? 0) / 20, (again[1].spaceAfter ?? 0) / 20]).toEqual([
        before,
        after,
      ])
      // the paragraph the model brought keeps its zero
      expect([again[0].spaceBefore ?? 0, again[0].spaceAfter ?? 0]).toEqual([0, 0])
    },
  )

  it('a pasted paragraph is given its spacing with the paste, and Enter after it copies it', async () => {
    const parsed = await open()
    const zero = parsed[`${kind}Paras`]!.find((x) => x.runs[0]?.text === CASES[0][0])!
    const { editor, host } = mount(
      { text: '', paras: [zero] },
      () => {},
      hfUnstatedSpacingOf(parsed),
    )
    editor.commands.focus('end')
    editor.commands.insertContent('<p>pasted one</p><p>pasted two</p>')
    editor.commands.splitBlock()
    editor.commands.insertContent('typed')
    const byText = (text: string) =>
      [...host.querySelectorAll('.doc-textbox-para')].find((el) => el.textContent === text)!
    for (const text of ['pasted two', 'typed'])
      expect(inlineOf(byText(text))).toEqual(['0pt', '8pt'])
  })

  const attrsOf = (editor: Editor) =>
    (editor.getJSON().content ?? []).map((n) => [
      n.attrs?.resolvedSpacing,
      n.attrs?.spaceBefore,
      n.attrs?.spaceAfter,
    ])

  it('one undo takes a paste away with its spacing, and redo gives the same back', async () => {
    const parsed = await open()
    const zero = parsed[`${kind}Paras`]!.find((x) => x.runs[0]?.text === CASES[0][0])!
    let commits = 0
    const { editor, handle } = mount(
      { text: '', paras: [zero] },
      () => commits++,
      hfUnstatedSpacingOf(parsed),
    )
    const opened = JSON.stringify(editor.getJSON())
    editor.commands.focus('end')
    editor.commands.insertContent('<p>pasted one</p><p>pasted two</p>')
    const pasted = attrsOf(editor)
    expect(pasted.slice(1)).toEqual([
      [true, null, 160],
      [true, null, 160],
    ])
    editor.commands.undo()
    expect(JSON.stringify(editor.getJSON())).toBe(opened)
    expect(editor.can().undo()).toBe(false)
    editor.commands.redo()
    expect(attrsOf(editor)).toEqual(pasted)
    editor.commands.undo()
    handle.exit()
    expect(commits).toBe(0)
  })

  it('the line a part without editable text opens with has its spacing before the first edit', async () => {
    const parsed = await open()
    let commits = 0
    // a floating text box is all the part has: the editor opens with a line of its own
    const boxed = { runs: [{ text: 'boxed' }], boxAnchored: true } as HfParagraph
    // it is the document the editor is created with: opening changes nothing
    const changes: boolean[] = []
    const off = subscribeSubEditorState((docChanged) => changes.push(docChanged))
    const { editor, handle } = mount(
      { text: '', paras: [boxed] },
      () => commits++,
      hfUnstatedSpacingOf(parsed),
    )
    off()
    expect(changes).not.toContain(true)
    const opened = JSON.stringify(editor.getJSON())
    expect(attrsOf(editor)).toEqual([[true, null, 160]])
    expect(editor.can().undo()).toBe(false)
    editor.commands.focus('end')
    editor.commands.insertContent('x')
    editor.commands.undo()
    // back at the opening state: nothing to commit
    expect(JSON.stringify(editor.getJSON())).toBe(opened)
    handle.exit()
    expect(commits).toBe(0)
  })

  it('does not reach the saved paragraph', async () => {
    const parsed = await open()
    let committed: HeaderFooter | null = null
    const paras = parsed[`${kind}Paras`]!
    const { editor, handle } = mount({ text: '', paras }, (next) => (committed = next))
    editor.commands.focus('end')
    editor.commands.insertContent(' x')
    handle.exit()
    expect(JSON.stringify(committed)).not.toContain('resolvedSpacing')
  })
})
