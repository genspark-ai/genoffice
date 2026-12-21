import { Editor, type AnyExtension } from '@tiptap/core'
import { Slice } from '@tiptap/pm/model'
import { TextSelection } from '@tiptap/pm/state'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions, textboxEditorExtensions } from '../src/renderer/editor/extensions'
import { hfSubExtensions } from '../src/renderer/editor/hf-editor'
import { holdsNoMarkup } from '../src/renderer/editor/pasted-values'

const open = (content: string, extensions: AnyExtension[] = editorExtensions) =>
  new Editor({ element: document.createElement('div'), extensions, content })

const EDITORS: Array<[string, AnyExtension[]]> = [
  ['document', editorExtensions],
  ['text box', textboxEditorExtensions],
  ['header and footer', hfSubExtensions],
]

/**
 * Text an element can set as it likes, each one written by a save as escaped
 * text or looked up in a table. Anything else that turns up here is a way for
 * a pasted page to write into the saved file: read it through a check instead.
 */
const ESCAPED_TEXT: Record<string, string[]> = {
  document: [
    'docEqLayout.a',
    'docEqLayout.b',
    'docEqLayout.kind',
    'docEqLayout.style',
    'docTextStyle.styleId',
    'docXeMark.linkBegin',
    'docXeMark.switches',
    'docXeMark.ta',
    'docXeMark.taRuns',
    'docXeMark.tc',
    'docXeMark.term',
    'instrField.instr',
    'link.href',
    'underline.color',
    'underline.line',
  ],
  'text box': [
    'docTextStyle.styleId',
    'instrField.instr',
    'link.href',
    'underline.color',
    'underline.line',
  ],
  'header and footer': [
    'docTextStyle.styleId',
    'hfField.kind',
    'instrField.instr',
    'link.href',
    'underline.color',
    'underline.line',
  ],
}

const HOSTILE = 'x"/><w:evil/><w:x y="'
const MARKER = 'M<"&>K'

/** an element that answers every attribute it is asked for with `value` */
function elementAnswering(value: string): HTMLElement {
  const real = document.createElement('span')
  real.className = 'doc-li page-hf-row'
  return new Proxy(real, {
    get(target, key) {
      if (key === 'getAttribute') return () => value
      if (key === 'hasAttribute') return () => true
      const own = Reflect.get(target, key) as unknown
      return typeof own === 'function' ? own.bind(target) : own
    },
  })
}

/** the attributes whose value such an element decides, over every parse rule of the schema */
function settableByAnElement(extensions: AnyExtension[]): string[] {
  const editor = open('', extensions)
  const found = new Set<string>()
  const types = [...Object.values(editor.schema.nodes), ...Object.values(editor.schema.marks)]
  for (const type of types)
    for (const rule of type.spec.parseDOM ?? [])
      for (const value of [MARKER, JSON.stringify(MARKER), JSON.stringify({ k: MARKER })]) {
        const attrs = rule.getAttrs?.(elementAnswering(value) as never)
        for (const [name, held] of Object.entries(attrs || {}))
          if (JSON.stringify(held ?? null).includes('M<')) found.add(`${type.name}.${name}`)
      }
  editor.destroy()
  return [...found].sort()
}

const BODY = '<w:p><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r></w:p>'

/** paste into a two-paragraph file, save it: the pasted document and the saved document.xml */
async function pasteAndSave(html: string) {
  const parsed = await parseDocx(await buildDocx({ bodyXml: BODY }))
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  const end = editor.state.doc.content.size - 1
  editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, end)))
  editor.view.pasteHTML(html, new Event('paste') as ClipboardEvent)
  const doc = editor.getJSON() as PmNode
  const plan = pmDocToSavePlan(doc, parsed.blocks)
  const saved = await saveDocx(parsed, plan.saveBlocks, { newPictures: plan.newPictures })
  editor.destroy()
  const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string')
  const wellFormed =
    new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagName('parsererror')
      .length === 0
  return { doc, xml, wellFormed }
}

const attr = (value: unknown) =>
  (typeof value === 'string' ? value : JSON.stringify(value))
    .replace(/&/g, '&amp;')
    .replace(/"/g, '&quot;')
    .replace(/</g, '&lt;')

const EVIL = '<w:p><w:r><w:t>EVIL</w:t></w:r></w:p>'
const CELL = '<w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:t>EVIL</w:t></w:r></w:p>'

describe('what a pasted element can put into the saved file', () => {
  it.each(EDITORS)(
    'the %s editor reads no attribute from an element attribute of its name',
    (_name, list) => {
      const editor = open('', list)
      const unguarded = editor.extensionManager.attributes
        .filter(({ attribute }) => !attribute.parseHTML)
        .map(({ type, name }) => `${type}.${name}`)
      expect(unguarded).toEqual([])
      editor.destroy()
    },
  )

  it.each(EDITORS)(
    'the %s editor lets an element decide only text a save escapes',
    (name, list) => {
      expect(settableByAnElement(list)).toEqual(ESCAPED_TEXT[name])
    },
  )

  it('stays out of text, fields, ruby, tables and blocks pasted from outside', () => {
    const editor = open(
      [
        '<p sdtshell="RAW" docxindex="RAW" docxepoch="RAW" pprchange="RAW" sectprchange="RAW"',
        ' bookmarks="RAW" hiddenbookmarks="RAW" numberingchange="RAW" commentstarts="RAW">',
        '<sup rawrpr="RAW">s</sup><span data-doc-style="{}" rawrpr="RAW" lang="RAW">x</span>',
        '<sup data-note-ref="1" rawrpr="RAW" id="RAW">1</sup>',
        '<ruby data-doc-ruby="true" xml="RAW">b<rt>r</rt></ruby>',
        '<span data-instr-field="PAGE" beginxml="RAW" fieldid="RAW">1</span>',
        '<span data-redaction="1" class="doc-redaction" rawrpr="RAW">r</span>',
        '<span data-ctrl-checkbox="" sdtpr="RAW">c</span>',
        '<span data-rpr-change="1" oldrpr="RAW" old="RAW" id="RAW">f</span>',
        '<span data-ref-field="b" instr="RAW">f</span>',
        '<a href="https://example.com/" rid="RAW" anchor="RAW" doclocation="RAW">l</a></p>',
        '<h2 sdtshell="RAW" docxindex="RAW">h</h2><ul><li sdtshell="RAW" numid="RAW">i</li></ul>',
        '<table sdtshell="RAW" continuationcells="RAW" originalstructure="RAW" docxindex="RAW"',
        ' originalformatting="RAW" tblgridchange="RAW" tblprchange="RAW" docxepoch="RAW">',
        '<tr rowrevision="RAW" trprchange="RAW"><td cellmerge="RAW" tcprchange="RAW" colwidth="RAW">',
        '<p>x</p></td></tr></table>',
        '<div data-doc-protected="1" genxml="RAW" linkxml="RAW" imagedrawingrun="RAW"',
        ' imagelink="RAW" docxindex="RAW" sectprchange="RAW" table="RAW" genimage="RAW">p</div>',
      ].join(''),
    )
    const taken: string[] = []
    const scan = (name: string, attrs: Record<string, unknown>) => {
      for (const [key, value] of Object.entries(attrs))
        if (value === 'RAW') taken.push(`${name}.${key}`)
    }
    const seen = new Set<string>()
    editor.state.doc.descendants((node) => {
      seen.add(node.type.name)
      scan(node.type.name, node.attrs)
      node.marks.forEach((mark) => {
        seen.add(mark.type.name)
        scan(mark.type.name, mark.attrs)
      })
    })
    expect(taken).toEqual([])
    expect([...seen]).toEqual(
      expect.arrayContaining([
        'docHeading',
        'docListItem',
        'docTable',
        'docTableCell',
        'docProtected',
        'ctrlCheckbox',
        'rprChange',
        'refField',
        'link',
      ]),
    )
    editor.destroy()
  })

  it('still takes the alignment and the spans HTML itself declares, and only those it allows', () => {
    const editor = open(
      '<p align="CENTER">a</p><p align=\'x"/>\'>b</p>' +
        '<table><tr><td colspan="2" align="right" valign="constructor"><p>c</p></td></tr>' +
        '<tr><td rowspan="x" valign="MIDDLE"><p>d</p></td>' +
        '<td colspan="1.5" valign=\'x"/>\'><p>e</p></td></tr></table>',
    )
    const { doc } = editor.state
    expect([doc.child(0).attrs.align, doc.child(1).attrs.align]).toEqual(['center', null])
    const cells: Array<Record<string, unknown>> = []
    doc.descendants((node) => {
      if (node.type.name === 'docTableCell') cells.push(node.attrs)
    })
    expect(cells.map((c) => [c.colspan, c.rowspan, c.align, c.vAlign])).toEqual([
      [2, 1, 'right', null],
      [1, 1, null, 'center'],
      [1, 1, null, null],
    ])
    editor.destroy()
  })

  it('writes no content control of its own around a paragraph', async () => {
    const shell = { tag: 't', openXml: EVIL, closeXml: '' }
    const { xml, wellFormed } = await pasteAndSave(`<p>a</p><p sdtshell="${attr(shell)}">b</p>`)
    expect(xml).not.toContain('EVIL')
    expect(wellFormed).toBe(true)
  })

  it('writes no merged-away cell a pasted table describes', async () => {
    const records = [{ row: 1, column: 0, cell: { colSpan: 1, vMerge: 'continue', rawTcPr: CELL } }]
    const { doc, xml } = await pasteAndSave(
      `<table continuationcells="${attr(records)}"><tr><td rowspan="2"><p>a</p></td>` +
        '<td><p>b</p></td></tr><tr><td><p>c</p></td></tr></table>',
    )
    const table = doc.content!.find((node) => node.type === 'docTable')!
    expect(table.attrs?.continuationCells ?? null).toBeNull()
    expect(xml).toContain('<w:vMerge')
    expect(xml).not.toContain('EVIL')
  })

  it('takes no place in the file from a pasted block', async () => {
    const { doc } = await pasteAndSave(
      '<p docxindex="0" docxepoch="1">p</p><table docxindex="0"><tr><td><p>t</p></td></tr></table>',
    )
    const anchored = doc.content!.filter((node) => node.attrs?.docxIndex != null)
    expect(anchored.map((node) => node.attrs?.docxIndex)).toEqual([0, 1])
  })

  it.each([
    [
      'an enclosed character',
      `<p>a<span data-doc-eq-layout="enclose" data-a="\u25cb" data-b="A" data-field="${attr(EVIL)}">A</span></p>`,
    ],
    [
      'a horizontal rule',
      `<p>a<span data-inline-rule="{}" data-xml="${attr(`<w:pict><v:rect o:hr="t"/></w:pict></w:r></w:p>${EVIL}<w:p><w:r>`)}"></span></p>`,
    ],
  ])('writes none of the XML that rides on %s unless it is one', async (_name, html) => {
    const { xml, wellFormed } = await pasteAndSave(html)
    expect(xml).not.toContain('EVIL')
    expect(wellFormed).toBe(true)
  })

  it.each([
    ['docParagraph', (payload: string) => `<p>a</p><p data-para="${payload}">b</p>`],
    ['docListItem', (payload: string) => `<ul><li data-para="${payload}">b</li></ul>`],
    [
      'docTable',
      (payload: string) => `<table data-tbl-clip="${payload}"><tr><td><p>x</p></td></tr></table>`,
    ],
    [
      'docTableRow',
      (payload: string) => `<table><tr data-tbl-clip="${payload}"><td><p>x</p></td></tr></table>`,
    ],
    [
      'docTableCell',
      (payload: string) => `<table><tr><td data-tbl-clip="${payload}"><p>x</p></td></tr></table>`,
    ],
    ['docTextStyle', (payload: string) => `<p>a<span data-doc-style="${payload}">b</span></p>`],
  ])('saves no markup a copied %s formatting value holds', async (type, html) => {
    const editor = open('')
    const names = Object.keys(
      (editor.schema.nodes[type] ?? editor.schema.marks[type]).spec.attrs ?? {},
    )
    editor.destroy()
    expect(names.length).toBeGreaterThan(5)
    const shapes: Array<(name: string) => unknown> = [
      () => HOSTILE,
      () => JSON.stringify({ val: HOSTILE, type: HOSTILE, lines: HOSTILE, color: HOSTILE }),
      () => JSON.stringify([{ pos: HOSTILE, val: HOSTILE, leader: HOSTILE }]),
      () => ({ top: { style: HOSTILE, color: HOSTILE, szEighths: HOSTILE }, left: HOSTILE }),
    ]
    const payloads = [
      ...shapes.map((shape) => Object.fromEntries(names.map((name) => [name, shape(name)]))),
      ...names.map((name) => ({ [name]: HOSTILE })),
    ]
    for (const payload of payloads) {
      const { xml, wellFormed } = await pasteAndSave(html(attr(payload)))
      expect(xml, Object.keys(payload).join()).not.toContain('<w:evil')
      expect(wellFormed, Object.keys(payload).join()).toBe(true)
    }
  })

  it('saves the text an element may decide as text', async () => {
    const h = attr(HOSTILE)
    const cases = [
      `<span data-xe-term="${h}" data-xe-switches="${h}">x</span>`,
      `<span data-xe-term="t" data-ta="${h}" data-ta-runs="${h}">x</span>`,
      `<span data-xe-term="t" data-tc="${h}">x</span>`,
      `<span data-xe-term="" data-link-begin="${h}">x</span>b<span data-xe-term="" data-link-end="">x</span>`,
      `<span data-doc-eq-layout="${h}" data-a="1" data-b="2" data-fit="${h}">x</span>`,
      `<span data-doc-eq-layout="enclose" data-a="${h}" data-b="${h}">x</span>`,
      `<span data-doc-eq-layout="combine" data-a="${h}" data-b="${h}">x</span>`,
      `<u data-u-line="${h}" data-u-color="${h}">x</u>`,
      `<a href="${h}" title="${h}">x</a>`,
      `<span data-instr-field="${h}">x</span>`,
      `<span style="color:#ff0000" data-style="${h}">x</span>`,
    ]
    for (const html of cases) {
      const { xml, wellFormed } = await pasteAndSave(`<p>a${html}</p>`)
      expect(xml, html).not.toContain('<w:evil')
      expect(wellFormed, html).toBe(true)
    }
  })

  const FACE = 'Arts & Crafts'
  const RULE_XML = '<w:pict><v:rect style="width:0;height:1.5pt" o:hr="t"/></w:pict>'
  const text = (marks?: unknown[]) => ({ type: 'text', text: 'x', ...(marks ? { marks } : {}) })
  const styled = (attrs: Record<string, unknown>) => [text([{ type: 'docTextStyle', attrs }])]
  const FACES: Array<[string, (face: string) => unknown, (doc: PmNode) => unknown]> = [
    ...['font', 'fontAscii', 'eastAsiaFont', 'csFont'].map((key): (typeof FACES)[number] => [
      `a run's ${key}`,
      (face) => ({ type: 'docParagraph', content: styled({ [key]: face }) }),
      (doc) => doc.content!.at(-1)!.content!.at(-1)!.marks?.[0]?.attrs?.[key],
    ]),
    [
      "a paragraph mark's font",
      (face) => ({ type: 'docParagraph', attrs: { emptyRunFont: face }, content: [text()] }),
      (doc) => doc.content!.at(-1)!.attrs?.emptyRunFont,
    ],
    [
      "a horizontal rule's font",
      (face) => ({
        type: 'docParagraph',
        content: [
          text(),
          { type: 'docInlineImage', attrs: { xml: RULE_XML, rule: { fontAscii: face } } },
        ],
      }),
      (doc) =>
        (doc.content!.at(-1)!.content!.at(-1)!.attrs?.rule as { fontAscii?: string })?.fontAscii,
    ],
  ]
  const copied = (block: unknown) => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: { type: 'doc', content: [block] } as never,
    })
    const { dom } = editor.view.serializeForClipboard(new Slice(editor.state.doc.content, 0, 0))
    editor.destroy()
    return dom.innerHTML
  }

  it.each(FACES)(
    'keeps %s with an ampersand in its name through a copy',
    async (_n, block, read) => {
      const { doc, xml, wellFormed } = await pasteAndSave(copied(block(FACE)))
      expect(read(doc)).toBe(FACE)
      expect(wellFormed).toBe(true)
      expect(xml).not.toMatch(/&(?!amp;|lt;|gt;|quot;|apos;|#)/)
    },
  )

  it.each(FACES)('leaves %s behind when its name holds markup', async (_n, block, read) => {
    const { doc, xml, wellFormed } = await pasteAndSave(copied(block(HOSTILE)))
    expect(String(read(doc) ?? '')).not.toMatch(/[<>"]/)
    expect(xml).not.toContain('<w:evil')
    expect(wellFormed).toBe(true)
  })

  it('tells a plain formatting value from one that holds markup', () => {
    for (const plain of ['FF0000', 'Heading 1', 12, true, null, { top: { style: 'double' } }])
      expect(holdsNoMarkup(plain), JSON.stringify(plain)).toBe(true)
    expect(holdsNoMarkup(JSON.stringify([{ pos: 720, val: 'left' }]))).toBe(true)
    for (const held of [HOSTILE, 'a&b', { top: { style: HOSTILE } }, [HOSTILE], { 'k"': 1 }])
      expect(holdsNoMarkup(held), JSON.stringify(held)).toBe(false)
    expect(holdsNoMarkup(JSON.stringify([{ pos: 720, val: HOSTILE }]))).toBe(false)
    expect(holdsNoMarkup(`{"val":"left"}${HOSTILE}`)).toBe(false)
  })
})
