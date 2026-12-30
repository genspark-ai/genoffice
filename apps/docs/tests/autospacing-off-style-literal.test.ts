/**
 * A paragraph that turns its style's HTML auto spacing off
 * (w:beforeAutospacing="0" / w:afterAutospacing="0") without a w:before /
 * w:after of its own is spaced by the style chain's literal in Word, not by
 * the style's 14pt. Kept, the 14pt above and below each of a run of empty
 * paragraphs pushed the last of them onto a page Word does not have
 * (genoffice#3460). The stylesheet supplies the literal, so it is the one of
 * the style the paragraph has now.
 */
import { afterEach, describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import type { Block, HfParagraph, TextboxDisplay } from '@genoffice/docx-engine'
import { generateParagraphXml, parseDocx } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import {
  applyParagraphStyleId,
  clearParagraphFormatting,
  setParaAttrs,
} from '../src/renderer/components/ribbon-tabs'
import { docStyleCss } from '../src/renderer/doc-style-css'
import { blocksToPmDoc, pmNodeToGeneratedBlock } from '../src/renderer/editor/convert'
import {
  editorExtensions,
  textboxDocJson,
  textboxEditorExtensions,
} from '../src/renderer/editor/extensions'
import { hfFlowSpacingPx, makeGapHfEl } from '../src/renderer/editor/hf-dom'
import { mountHfEditor, type HfEditorHandle } from '../src/renderer/editor/hf-editor'
import { fromRuns } from '../src/renderer/editor/para-layout-spec'
import { setOpenDocumentText } from '../src/renderer/text-layout/open-document'

;(globalThis as { CSS?: unknown }).CSS ??= { escape: (s: string) => s }

const AUTO = '<w:spacing w:before="0" w:beforeAutospacing="1" w:after="0" w:afterAutospacing="1"/>'
const style = (id: string, name: string, spacing: string) =>
  `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/>` +
  `<w:basedOn w:val="Normal"/><w:pPr>${spacing}</w:pPr></w:style>`
const STYLES =
  style('Web', 'Normal (Web)', AUTO) +
  style('H3', 'heading 3', AUTO) +
  style(
    'Gap',
    'Gap',
    '<w:spacing w:before="120" w:beforeAutospacing="1" w:after="240" w:afterAutospacing="1"/>',
  ) +
  style('Plain', 'Plain', '<w:spacing w:before="200" w:after="100"/>')

const OFF =
  '<w:spacing w:beforeAutospacing="0" w:afterAutospacing="0" w:line="360" w:lineRule="auto"/>'
const para = (styleId: string, spacing: string, text = 'x') =>
  `<w:p><w:pPr>${styleId ? `<w:pStyle w:val="${styleId}"/>` : ''}${spacing}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`

const editors = new Set<Editor>()
const hfHandles: HfEditorHandle[] = []
afterEach(() => {
  for (const h of hfHandles.splice(0)) if (!h.editor.isDestroyed) h.exit()
  for (const editor of editors) editor.destroy()
  editors.clear()
  setOpenDocumentText(null)
})

async function open(bodyXml: string) {
  const parsed = await parseDocx(await buildDocx({ bodyXml, extraStylesXml: STYLES }))
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  editors.add(editor)
  return { editor, parsed, css: docStyleCss(parsed) }
}

const blockEls = (editor: Editor) =>
  [...editor.view.dom.children].filter(
    (el) => !el.classList.contains('ProseMirror-widget'),
  ) as HTMLElement[]

/** jsdom re-serializes inline styles ("14.0pt" -> "14pt", a space after the colon) */
const norm = (v: string | undefined) => v?.replace(/\s+/g, '').replace(/(\d)\.0pt/g, '$1pt')
const declIn = (decls: string[], prop: string) =>
  norm(
    decls
      .map((d) => d.trim())
      .find((d) => d.startsWith(`${prop}:`))
      ?.slice(prop.length + 1),
  )
const decl = (el: Element, prop: string) =>
  declIn((el.getAttribute('style') ?? '').split(';'), prop)

const ruleOf = (css: string, selector: string) => {
  const at = css.indexOf(selector)
  return at < 0 ? '' : css.slice(at, css.indexOf('}', at))
}
const valueIn = (rule: string, prop: string) =>
  norm(new RegExp(`(?:[{;] ?)${prop}:([^;}]+)`).exec(rule)?.[1])

/** the block's space before / after as the cascade resolves it: inline, then its style rule, then the block rule */
function spacing(css: string, el: Element): { before?: string; after?: string } {
  const styleId = el.getAttribute('data-style')
  const sel = `.doc-page [data-style="${styleId}"] {`
  const own = styleId ? ruleOf(css, sel) : ''
  const ownLit = styleId ? ruleOf(css, `${sel} --sp-lit-`) : ''
  const base = ruleOf(css, '.doc-page p, .doc-page .doc-li,')
  const baseLit = ruleOf(css, '.doc-page .doc-textbox-stray { --sp-lit-')
  const resolve = (prop: string, lit: string) => {
    const inline = decl(el, prop)
    if (inline === `var(${lit},0pt)`) return valueIn(ownLit, lit) ?? valueIn(baseLit, lit) ?? '0pt'
    return inline ?? valueIn(own, prop) ?? valueIn(base, prop)
  }
  return {
    before: resolve('margin-top', '--sp-lit-b'),
    after: resolve('margin-bottom', '--sp-lit-a'),
  }
}

describe('direct autospacing off under a style with auto spacing', () => {
  it('lays out the style literal instead of the 14pt', async () => {
    const { editor, css } = await open(
      para('Web', OFF) + para('H3', OFF) + para('Gap', OFF) + para('Web', '') + para('', OFF),
    )
    const [web, h3, gap, auto, unstyled] = blockEls(editor)
    for (const el of [web, h3]) {
      expect(spacing(css, el)).toEqual({ before: '0pt', after: '0pt' })
      expect(el.className).not.toMatch(/sp-auto/)
    }
    expect(spacing(css, gap)).toEqual({ before: '6pt', after: '12pt' })
    expect(spacing(css, auto)).toEqual({ before: '14pt', after: '14pt' })
    // the helper's docDefaults: w:after="160"
    expect(spacing(css, unstyled)).toEqual({ before: '0pt', after: '8pt' })
  })

  it('takes the literal of docDefaults when nothing is styled', async () => {
    const stylesXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:docDefaults><w:pPrDefault><w:pPr>' +
      '<w:spacing w:before="80" w:beforeAutospacing="1" w:after="160" w:afterAutospacing="1"/>' +
      '</w:pPr></w:pPrDefault></w:docDefaults>' +
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
      '</w:styles>'
    const parsed = await parseDocx(
      await buildDocx({ bodyXml: para('', OFF) + para('', ''), stylesXml }),
    )
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    editors.add(editor)
    const css = docStyleCss(parsed)
    const [off, auto] = blockEls(editor)
    expect(spacing(css, off)).toEqual({ before: '4pt', after: '8pt' })
    expect(spacing(css, auto)).toEqual({ before: '14pt', after: '14pt' })
    // the resolved pPr pagination reads agrees
    const eff = parsed.blocks[0].format?.effective?.spacing
    expect([eff?.beforeAuto, eff?.before, eff?.after]).toEqual([false, 80, 160])
  })

  it('keeps a direct literal ahead of the style literal', async () => {
    const { editor, css } = await open(
      para(
        'Gap',
        '<w:spacing w:before="400" w:beforeAutospacing="0" w:after="60" w:afterAutospacing="0"/>',
      ),
    )
    expect(spacing(css, blockEls(editor)[0])).toEqual({ before: '20pt', after: '3pt' })
  })

  it('leaves the paragraph it came from as it was written', async () => {
    const { editor } = await open(para('Gap', OFF))
    const node = editor.state.doc.child(0)
    expect(node.attrs.spaceBefore).toBeNull()
    expect(node.attrs.spaceAfter).toBeNull()
    const xml = generateParagraphXml(pmNodeToGeneratedBlock(node.toJSON()), {
      headingStyleIds: new Map<number, string>(),
      allocateHyperlinkRel: () => 'rId1',
    })
    expect(xml).toContain('w:beforeAutospacing="0"')
    expect(xml).toContain('w:afterAutospacing="0"')
    expect(xml).not.toMatch(/w:before="|w:after="/)
  })

  it('Clear Formatting goes back to the style auto spacing', async () => {
    const { editor, css } = await open(para('Gap', OFF))
    editor.commands.setTextSelection(1)
    clearParagraphFormatting(editor)
    const [el] = blockEls(editor)
    expect(decl(el, 'margin-top')).toBeUndefined()
    expect(decl(el, 'margin-bottom')).toBeUndefined()
    expect(spacing(css, el)).toEqual({ before: '14pt', after: '14pt' })
  })

  it('follows the style the paragraph is given', async () => {
    const { editor, css } = await open(para('Gap', OFF) + para('Web', '') + para('Plain', ''))
    editor.commands.setTextSelection(1)
    // another style with auto spacing on: its literal, not the first style's
    applyParagraphStyleId(editor, 'Web', null)
    expect(editor.state.doc.child(0).attrs.styleId).toBe('Web')
    expect(spacing(css, blockEls(editor)[0])).toEqual({ before: '0pt', after: '0pt' })
    // a style without auto spacing
    applyParagraphStyleId(editor, 'Plain', null)
    expect(spacing(css, blockEls(editor)[0])).toEqual({ before: '10pt', after: '5pt' })
    applyParagraphStyleId(editor, 'Gap', null)
    expect(spacing(css, blockEls(editor)[0])).toEqual({ before: '6pt', after: '12pt' })
  })

  it('follows the direct auto attribute as it is switched', async () => {
    const { editor, css } = await open(para('Gap', OFF))
    editor.commands.setTextSelection(1)
    const now = () => spacing(css, blockEls(editor)[0])
    setParaAttrs(editor, { spaceBeforeAuto: true, spaceAfterAuto: true })
    expect(now()).toEqual({ before: '14pt', after: '14pt' })
    expect(blockEls(editor)[0].className).toMatch(/sp-auto-b.*sp-auto-a/)
    setParaAttrs(editor, { spaceBeforeAuto: null, spaceAfterAuto: null })
    expect(decl(blockEls(editor)[0], 'margin-top')).toBeUndefined()
    expect(now()).toEqual({ before: '14pt', after: '14pt' })
    setParaAttrs(editor, { spaceBeforeAuto: false })
    expect(now()).toEqual({ before: '6pt', after: '14pt' })
    setParaAttrs(editor, { spaceBefore: 300 })
    expect(now()).toEqual({ before: '15pt', after: '14pt' })
  })

  it('does the same in a table cell', async () => {
    const { parsed } = await open(
      `<w:tbl><w:tr><w:tc><w:p/>${para('Gap', OFF)}<w:p/></w:tc></w:tr></w:tbl>`,
    )
    const table = parsed.blocks.find((b: Block) => b.type === 'table')?.table
    const p = table!.rows[0][0].richParas![1]
    expect(p.spaceBeforeAuto).toBe(false)
    const spec = fromRuns(p, p.runs, 'x', 'cell')
    expect(spec.styles).toContain('margin-top:var(--sp-lit-b,0pt)')
    expect(spec.styles).toContain('margin-bottom:var(--sp-lit-a,0pt)')
    expect(spec.classes.join(' ')).not.toMatch(/sp-auto/)
  })

  it('a text box paragraph keeps its spacing when the box is edited', () => {
    const box = {
      paras: [
        { styleId: 'Gap', spaceBeforeAuto: false, spaceAfterAuto: false, runs: [{ text: 'x' }] },
        { styleId: 'Gap', runs: [{ text: 'x' }] },
        { styleId: 'Gap', spaceBefore: 100, spaceBeforeAuto: false, runs: [{ text: 'x' }] },
      ],
    } as unknown as TextboxDisplay
    const sub = new Editor({
      element: document.createElement('div'),
      extensions: textboxEditorExtensions,
      content: textboxDocJson(box) as never,
    })
    editors.add(sub)
    const edited = [...sub.view.dom.children]
    box.paras.forEach((p, i) => {
      const shown = fromRuns(p, p.runs, 'x', 'textbox').styles
      for (const prop of ['margin-top', 'margin-bottom'])
        expect(decl(edited[i], prop)).toBe(declIn(shown, prop))
      expect(edited[i].getAttribute('data-style')).toBe('Gap')
    })
    expect(decl(edited[0], 'margin-top')).toBe('var(--sp-lit-b,0pt)')
    // nothing for the save to write back
    const attrs = (sub.getJSON().content ?? [])[0].attrs ?? {}
    expect(attrs.spaceBefore).toBeNull()
    expect(attrs.spaceAfter).toBeNull()
  })
})

/**
 * Headers and footers do not take their spacing from the style rules (the first
 * header and the last footer sit outside .doc-page): the strip, the area beside
 * the page and the editor all lay out the literal the engine resolved.
 */
describe('direct autospacing off in a header and a footer', () => {
  const HF_NS =
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"'
  const textBox = (paras: string) =>
    '<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>' +
    '<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
    '<wp:simplePos x="0" y="0"/>' +
    '<wp:positionH relativeFrom="column"><wp:posOffset>100000</wp:posOffset></wp:positionH>' +
    '<wp:positionV relativeFrom="paragraph"><wp:posOffset>100000</wp:posOffset></wp:positionV>' +
    '<wp:extent cx="2736850" cy="914325"/><wp:wrapNone/><wp:docPr id="7" name="Text Box"/>' +
    '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
    '<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2736850" cy="914325"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>' +
    `<wps:txbx><w:txbxContent>${paras}</w:txbxContent></wps:txbx><wps:bodyPr/>` +
    '</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice></mc:AlternateContent></w:r>'
  const hfPart = (tag: 'hdr' | 'ftr') =>
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:${tag} ${HF_NS}>` +
    para('Gap', OFF, 'gap') +
    para('Web', OFF, 'web') +
    `<w:p>${textBox(para('Gap', '<w:spacing w:beforeAutospacing="0" w:afterAutospacing="0"/>', 'boxed off') + para('Gap', '', 'boxed'))}</w:p>` +
    `</w:${tag}>`

  async function openHf() {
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
          { path: 'word/footer1.xml', xml: hfPart('ftr'), contentType: `${type}footer+xml` },
          { path: 'word/header1.xml', xml: hfPart('hdr'), contentType: `${type}header+xml` },
        ],
        sectPrExtra:
          '<w:headerReference w:type="default" r:id="rId71"/>' +
          '<w:footerReference w:type="default" r:id="rId70"/>',
      }),
    )
    return { header: parsed.headerParas!, footer: parsed.footerParas! }
  }
  const named = (paras: HfParagraph[], text: string) =>
    paras.find((p) => p.runs.map((r) => r.text).join('') === text)!
  const strip = (kind: 'header' | 'footer', paras: HfParagraph[]) =>
    makeGapHfEl({ kind, value: { text: '', paras }, pageNo: 1, pageTotal: 1 })
  function edit(paras: HfParagraph[]) {
    const host = document.createElement('div')
    document.body.append(host)
    const handle = mountHfEditor(host, {
      value: { text: '', paras },
      pageNo: '1',
      pageTotal: '1',
      spellcheck: false,
      onCommit: () => {},
      onExit: () => host.remove(),
    })
    hfHandles.push(handle)
    return host.querySelector('.doc-textbox-para')!
  }

  it.each(['header', 'footer'] as const)(
    'a %s paragraph is spaced by its style literal, shown and edited',
    async (kind) => {
      const gap = named((await openHf())[kind], 'gap')
      expect([gap.spaceBefore, gap.spaceAfter]).toEqual([120, 240])
      // the strip inside the page and the area beside it share this
      expect(hfFlowSpacingPx([gap], []).paras).toEqual([{ top: 8, bottom: 16 }])
      const shown = strip(kind, [gap]).querySelector<HTMLElement>('.page-hf-para')!
      expect([shown.style.marginTop, shown.style.marginBottom]).toEqual(['8px', '16px'])
      const live = edit([gap])
      expect([decl(live, 'margin-top'), decl(live, 'margin-bottom')]).toEqual(['6pt', '12pt'])
      expect(shown.outerHTML + live.outerHTML).not.toContain('--sp-lit-')
    },
  )

  it.each(['header', 'footer'] as const)(
    'a %s paragraph whose style literal is 0 is not given the 14pt when edited',
    async (kind) => {
      const web = named((await openHf())[kind], 'web')
      expect([web.spaceBefore, web.spaceAfter]).toEqual([undefined, undefined])
      expect(hfFlowSpacingPx([web], []).paras).toEqual([{}])
      // the resolved 0 is stated, so the style rule's 14pt does not reach it
      const live = edit([web])
      expect(decl(live, 'margin-top')).toBe('0pt')
      expect(decl(live, 'margin-bottom')).toBe('0pt')
    },
  )

  it.each(['header', 'footer'] as const)(
    'a %s text box is drawn without the stylesheet literal',
    async (kind) => {
      const paras = (await openHf())[kind]
      const off = named(paras, 'boxed off')
      const plain = named(paras, 'boxed')
      expect(off.box).toBeDefined()
      const els = strip(kind, paras).querySelectorAll<HTMLElement>('.page-hf-box-anchored')
      expect(els).toHaveLength(2)
      // the direct attrs change nothing: both paragraphs are laid out alike
      expect(els[0].getAttribute('style')).toBe(els[1].getAttribute('style'))
      expect(els[0].getAttribute('style')).not.toContain('--sp-lit-')
      expect([off.spaceBefore, off.spaceAfter]).toEqual([plain.spaceBefore, plain.spaceAfter])
    },
  )
})
