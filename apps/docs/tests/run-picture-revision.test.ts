/**
 * A picture in a line of tracked-inserted or tracked-deleted text sits inside
 * the mark's own element, so the Markup views show and hide it with that text,
 * and it carries the struck / underlined cue of a tracked picture block.
 */
import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { Editor } from '@tiptap/core'
import { parseDocx, saveDocx, type Run } from '@genoffice/docx-engine'
import { describe, expect, it } from 'vitest'
import {
  buildDocx,
  IMAGE_PARAGRAPH_XML,
} from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { makeGapHfEl, type HfStripGeom } from '../src/renderer/editor/hf-dom'
import { runSpanSpecs } from '../src/renderer/editor/protected-render'
import { revisionAuthorCss } from '../src/renderer/editor/revision-filters'

const DRAWING_RUN = IMAGE_PARAGRAPH_XML.replace(/^<w:p>/, '').replace(/<\/w:p>$/, '')
const REV = 'w:id="7" w:author="A" w:date="2026-11-26T00:00:00Z"'
const amongText = (kind: 'ins' | 'del') =>
  `<w:p><w:r><w:t>Before</w:t></w:r><w:${kind} ${REV}>${DRAWING_RUN}</w:${kind}><w:r><w:t>after.</w:t></w:r></w:p>`

async function open(bodyXml: string) {
  const source = await buildDocx({ bodyXml, withImage: true })
  const parsed = await parseDocx(source)
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  return { editor, parsed, source }
}

const CSS = readFileSync(
  join(dirname(fileURLToPath(import.meta.url)), '../src/renderer/styles.css'),
  'utf8',
)
/** the declarations of the rule whose selector list holds `selector` */
const ruleOf = (selector: string): string => {
  const at = CSS.indexOf(selector)
  expect(at, selector).toBeGreaterThan(-1)
  return CSS.slice(CSS.indexOf('{', at), CSS.indexOf('}', at))
}

describe('a picture in a line of tracked text', () => {
  it.each(['ins', 'del'] as const)('sits inside the %s mark of its run', async (kind) => {
    const { editor } = await open(amongText(kind))
    const pic = editor.view.dom.querySelector('.doc-inline-pic')!
    expect(pic.parentElement?.className).toBe(`doc-${kind}`)
    expect(pic.parentElement?.getAttribute(`data-${kind}-author`)).toBe('A')
    expect(pic.querySelector('img.doc-inline-img')).not.toBeNull()
    editor.destroy()
  })

  it('saves the file as it was when nothing is edited', async () => {
    const { editor, parsed, source } = await open(amongText('del') + amongText('ins'))
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    expect(await saveDocx(parsed, plan.saveBlocks)).toEqual(source)
    editor.destroy()
  })

  it('is struck in the deletion ink and underlined in the insertion ink', () => {
    expect(ruleOf('\n\n.doc-del .doc-inline-pic::after {')).toMatch(
      /top: 50%;[\s\S]*border-top: 2px solid var\(--rev-del-ink, var\(--docs-paper-rev-ink\)\)/,
    )
    expect(ruleOf('\n\n.doc-ins .doc-inline-pic::after {')).toMatch(
      /bottom: -3px;[\s\S]*border-top: 2px solid var\(--rev-ins-ink, var\(--docs-paper-rev-ink\)\)/,
    )
  })

  it('loses the cue where the view shows the text plain', () => {
    for (const selector of [
      '.rev-display-none .doc-ins .doc-inline-pic::after',
      '.rev-display-simple .doc-ins .doc-inline-pic::after',
      '.rev-hide-insdel .doc-ins .doc-inline-pic::after',
      '.rev-display-original .doc-del .doc-inline-pic::after',
    ])
      expect(ruleOf(selector)).toContain('content: none')
    expect(revisionAuthorCss(['A'], ['A'])).toContain(
      '.doc-ins[data-ins-author="A"] .doc-inline-pic::after{content:none}',
    )
  })
})

describe('a tracked picture in a line drawn outside the editor', () => {
  const image = { dataUrl: 'data:image/png;base64,AA==', widthPx: 100, heightPx: 50, xml: '' }
  const rev = { author: 'A', date: '2026-11-26T00:00:00Z', id: '7' }
  const deleted: Run = { text: '', image, del: rev }
  const inserted: Run = { text: '', image, ins: rev }

  it('is wrapped in its mark in a text box or a table drawn as a block', () => {
    for (const [run, cls] of [
      [deleted, 'doc-del'],
      [inserted, 'doc-ins'],
    ] as const) {
      const [spec] = runSpanSpecs(run) as [[string, Record<string, string>, unknown[]]]
      expect(spec[0]).toBe('span')
      expect(spec[1].class).toBe(cls)
      expect(spec[2][0]).toBe('span')
      expect((spec[2][1] as Record<string, string>).class).toBe('doc-inline-pic')
      expect((spec[2][2] as unknown[])[0]).toBe('img')
    }
    expect((runSpanSpecs({ text: '', image })[0] as unknown[])[0]).toBe('img')
  })

  it('is wrapped in its mark in a header or footer', () => {
    const geom: HfStripGeom = {
      pageW: 794,
      pageH: 1123,
      marginLeft: 84,
      marginRight: 84,
      marginTop: 96,
      marginBottom: 96,
      headerStripTop: 47,
      footerDist: 47,
    }
    const el = makeGapHfEl({
      kind: 'header',
      value: {
        text: '',
        paras: [{ runs: [{ text: 'Logo ' }, deleted, inserted, { text: '', image }] }],
      },
      pageNo: 1,
      pageTotal: 1,
      geom,
    })
    const imgs = [...el.querySelectorAll<HTMLImageElement>('img.page-hf-run-img')]
    expect(imgs).toHaveLength(3)
    expect(imgs[0].closest('.doc-del > .doc-inline-pic')).not.toBeNull()
    expect(imgs[1].closest('.doc-ins > .doc-inline-pic')).not.toBeNull()
    expect(imgs[2].closest('.doc-inline-pic, .doc-ins, .doc-del')).toBeNull()
  })
})
