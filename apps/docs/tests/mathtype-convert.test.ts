import { executeOps } from '../src/renderer/ai/ops'
import { placeholderSource } from '../src/renderer/ai/redact'
import { redactTextBetween, type RedactableNode } from '../src/renderer/ai/redact-view'
import { listGoToItems } from '../src/renderer/editor/goto'
import { renumberSeqFields } from '../src/renderer/editor/field-results'
import { documentTextForWordCount } from '../src/renderer/word-count'
import { Editor } from '@tiptap/core'
import { createElement } from 'react'
import { flushSync } from 'react-dom'
import { createRoot } from 'react-dom/client'
import JSZip from 'jszip'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import { describe, expect, it } from 'vitest'
import { EquationModal, type MathEditTarget } from '../src/renderer/components/EquationModal'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { serializeRangeToHtml } from '../src/renderer/ai/protocol'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { addBookmark, collectBookmarks, goToBookmark } from '../src/renderer/editor/cross-reference'
import { equationBlockJson, inlineEquationNodeJson } from '../src/renderer/editor/equation'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { applyRevisions, collectRevisions } from '../src/renderer/editor/revisions'
import { documentToMarkdown } from '../src/renderer/export-markdown'

const V5 = [5, 1, 0, 7, 0, 68, 83, 77, 84, 55, 0, 1]
const EOC = 0xfffffffe
const FREE = 0xffffffff
const word = (value: number) => [value & 255, value >> 8]
const ch = (glyph: string, face = 3) => [2, 0, 128 + face, ...word(glyph.charCodeAt(0))]
const line = (...records: number[][]) => [1, 0, ...records.flat(), 0]
const template = (selector: number, variation: number, ...records: number[][]) => [
  3,
  0,
  selector,
  variation,
  0,
  ...records.flat(),
  0,
]

function buildMathTypeOle(mtef: Uint8Array): string {
  const sectorSize = 512
  const headerSize = 28
  const nativeSize = headerSize + mtef.length
  const miniStreamSize = Math.ceil(nativeSize / 64) * 64
  const dataSectors = Math.ceil(miniStreamSize / sectorSize)
  const dataId = 2
  const fatId = dataId + dataSectors
  const bytes = new Uint8Array((fatId + 2) * sectorSize)
  const data = new DataView(bytes.buffer)
  const u16 = (offset: number, value: number) => data.setUint16(offset, value, true)
  const u32 = (offset: number, value: number) => data.setUint32(offset, value, true)
  const sector = (id: number) => (id + 1) * sectorSize
  const directory = sector(0)
  const miniFat = sector(1)
  const fat = sector(fatId)

  bytes.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])
  u16(24, 0x3e)
  u16(26, 3)
  u16(28, 0xfffe)
  u16(30, 9)
  u16(32, 6)
  u32(44, 1)
  u32(48, 0)
  u32(56, 4096)
  u32(60, 1)
  u32(64, 1)
  u32(68, EOC)
  u32(72, 0)
  for (let i = 0; i < 109; i++) u32(76 + 4 * i, i === 0 ? fatId : FREE)

  bytes.fill(255, fat, fat + sectorSize)
  u32(fat, EOC)
  u32(fat + 4, EOC)
  u32(fat + fatId * 4, 0xfffffffd)
  for (let i = 0; i < dataSectors; i++) {
    u32(fat + (dataId + i) * 4, i + 1 === dataSectors ? EOC : dataId + i + 1)
  }

  const writeDir = (
    offset: number,
    name: string,
    type: number,
    child: number,
    start: number,
    size: number,
  ) => {
    for (let i = 0; i < name.length; i++) u16(offset + i * 2, name.charCodeAt(i))
    u16(offset + 64, (name.length + 1) * 2)
    bytes.set([type, 1], offset + 66)
    u32(offset + 68, FREE)
    u32(offset + 72, FREE)
    u32(offset + 76, child)
    u32(offset + 116, start)
    u32(offset + 120, size)
  }
  const miniCount = miniStreamSize / 64
  writeDir(directory, 'Root Entry', 5, 1, dataId, miniStreamSize)
  writeDir(directory + 128, 'Equation Native', 2, FREE, 0, nativeSize)
  bytes.fill(255, miniFat, miniFat + sectorSize)
  for (let i = 0; i < miniCount; i++) {
    u32(miniFat + i * 4, i + 1 === miniCount ? EOC : i + 1)
  }

  const nativeOffset = sector(dataId)
  u16(nativeOffset, headerSize)
  u32(nativeOffset + 2, 0x20000)
  u32(nativeOffset + 8, mtef.length)
  bytes.set(mtef, nativeOffset + headerSize)
  return Buffer.from(bytes).toString('base64')
}

const SAMPLE_OLE_B64 = buildMathTypeOle(
  Uint8Array.from([
    ...V5,
    ...line(ch('x'), ch('=', 6), template(11, 0, line(ch('a')), line(ch('b')))),
    0,
  ]),
)
const PNG_1X1_B64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='

const OBJECT_XML =
  '<w:object w:dxaOrig="1440" w:dyaOrig="720">' +
  '<v:shape id="_x0000_i1025" type="#_x0000_t75" style="width:72pt;height:36pt" o:ole="">' +
  '<v:imagedata r:id="rId30" o:title=""/>' +
  '</v:shape>' +
  '<o:OLEObject Type="Embed" ProgID="Equation.DSMT4" ShapeID="_x0000_i1025" ' +
  'DrawAspect="Content" ObjectID="_1700000002" r:id="rId31"/>' +
  '</w:object>'

const RELS =
  '<Relationship Id="rId30" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>' +
  '<Relationship Id="rId31" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="embeddings/oleObject1.bin"/>'

async function openMathTypeDoc(bodyXml: string, oleBase64 = SAMPLE_OLE_B64) {
  const source = await buildDocx({
    bodyXml,
    docRootExtraAttrs:
      'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"',
    extraRels: RELS,
    binaryParts: [
      {
        path: 'word/media/image1.png',
        base64: PNG_1X1_B64,
        extension: 'png',
        contentType: 'image/png',
      },
      {
        path: 'word/embeddings/oleObject1.bin',
        base64: oleBase64,
        extension: 'bin',
        contentType: 'application/vnd.openxmlformats-officedocument.oleObject',
      },
    ],
  })
  const parsed = await parseDocx(source)
  return { editor: editorFor(parsed), parsed }
}

function editorFor(parsed: Awaited<ReturnType<typeof parseDocx>>) {
  return new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
}

function submitEquation(editor: Editor, trigger: Element, change?: (dialog: HTMLElement) => void) {
  const host = document.createElement('div')
  const root = createRoot(host)
  let closed = false
  const open = (event: Event) => {
    const target = (event as CustomEvent<MathEditTarget>).detail
    flushSync(() =>
      root.render(
        createElement(EquationModal, {
          editor,
          editTarget: target,
          onClose: () => {
            closed = true
          },
        }),
      ),
    )
  }
  window.addEventListener('ai-docs-edit-inline-math', open)
  try {
    trigger.dispatchEvent(
      new MouseEvent(trigger.matches('button') ? 'click' : 'dblclick', { bubbles: true }),
    )
    expect(host.querySelector('.equation-modal')).not.toBeNull()
    change?.(host)
    host.querySelector<HTMLButtonElement>('.btn-primary')!.click()
    expect(closed).toBe(true)
  } finally {
    window.removeEventListener('ai-docs-edit-inline-math', open)
    root.unmount()
  }
}

function fill(input: HTMLInputElement, value: string) {
  flushSync(() => {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(input, value)
    input.dispatchEvent(new Event('input', { bubbles: true }))
  })
}

describe('numbered MathType equations', () => {
  const instruction = (code: string) => '<w:r><w:instrText>' + code + '</w:instrText></w:r>'
  const fieldChar = (kind: string) => '<w:r><w:fldChar w:fldCharType="' + kind + '"/></w:r>'
  const field = (code: string, result = '') =>
    fieldChar('begin') + instruction(code) + result + fieldChar('end')
  const counter = '<w:fldSimple w:instr=" SEQ MTEqn \\c ">' + instruction('3') + '</w:fldSimple>'
  const number = field(
    ' MACROBUTTON MTPlaceRef ',
    field(' SEQ MTEqn \\h ') + instruction('(') + counter + instruction(')'),
  )
  const reference = field(' REF EqNum \\h ', fieldChar('separate') + '<w:r><w:t>(3)</w:t></w:r>')
  const numbered =
    '<w:bookmarkStart w:id="7" w:name="EqNum"/>' + number + '<w:bookmarkEnd w:id="7"/>'
  const object = '<w:r>' + OBJECT_XML + '</w:r>'

  it('keeps a cut number editable and navigable when pasted into ordinary text', async () => {
    const { editor, parsed } = await openMathTypeDoc(
      '<w:p>' +
        object +
        numbered +
        '</w:p><w:p><w:r><w:t xml:space="preserve">See </w:t></w:r></w:p>',
    )
    try {
      const [anchor] = collectBookmarks(editor.state.doc)
      goToBookmark(editor, anchor)
      const { dom } = editor.view.serializeForClipboard(editor.state.selection.content())
      editor.commands.deleteSelection()
      editor.commands.setTextSelection(editor.state.doc.content.size - 1)
      editor.view.pasteHTML(dom.innerHTML, new Event('paste') as ClipboardEvent)
      const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
      const saved = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
      expect(saved.blocks[0].originalXml).not.toContain('w:bookmarkStart')
      expect(saved.blocks[1].type).toBe('paragraph')
      expect(saved.blocks[1].runs?.map((r) => r.text).join('')).toBe('See (3)')
      const reopened = editor.schema.nodeFromJSON(blocksToPmDoc(saved.blocks))
      expect(collectBookmarks(reopened)).toEqual([
        expect.objectContaining({ name: 'EqNum', preview: '(3)' }),
      ])
    } finally {
      editor.destroy()
    }
  })

  it.each(['body', 'table'])(
    'preserves a numbered display group when editing nearby text in the %s',
    async (where) => {
      const zone = (term: string) => '<m:oMath><m:r><m:t>' + term + '</m:t></m:r></m:oMath>'
      const group =
        '<m:oMathPara><m:oMathParaPr><m:jc m:val="right"/></m:oMathParaPr>' +
        zone('x') +
        zone('y') +
        '</m:oMathPara>'
      const p =
        '<w:p>' + zone('a') + group + zone('z') + numbered + '<w:r><w:t>tail</w:t></w:r></w:p>'
      const { editor, parsed } = await openMathTypeDoc(
        where === 'body' ? p : '<w:tbl><w:tr><w:tc>' + p + '</w:tc></w:tr></w:tbl>',
      )
      try {
        let end = -1
        editor.state.doc.descendants((node, pos) => {
          if (node.isText && node.text === 'tail') end = pos + node.nodeSize
        })
        expect(end).toBeGreaterThan(0)
        editor.view.dispatch(editor.state.tr.insertText('!', end))
        const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
        const saved = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
        const xml = saved.blocks[0].originalXml
        expect(xml).toContain(zone('a') + group + zone('z'))
        expect(xml).toContain('tail!')
        expect(xml).toContain(number)
      } finally {
        editor.destroy()
      }
    },
  )

  it('keeps the native Word caption path when a SEQ Equation field follows OMML', async () => {
    const math = '<m:oMath><m:r><m:t>v</m:t></m:r></m:oMath>'
    const caption = (n: number) =>
      '<w:p>' +
      math +
      '<w:r><w:tab/><w:t>(</w:t></w:r>' +
      field(' SEQ Equation ', fieldChar('separate') + '<w:r><w:t>' + n + '</w:t></w:r>') +
      '<w:r><w:t>)</w:t></w:r></w:p>'
    const { editor, parsed } = await openMathTypeDoc(caption(1) + caption(2))
    try {
      const [first, second] = parsed.blocks
      expect(first.fieldDisplay?.kind).toBe('text')
      expect(second.fieldDisplay?.kind).toBe('text')
      const tr = editor.state.tr.delete(0, editor.state.doc.child(0).nodeSize)
      expect(renumberSeqFields(tr, parsed.blocks)).toBe(1)
      editor.view.dispatch(tr)
      const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
      const saved = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
      const captions = saved.blocks.filter((block) => block.fieldDisplay?.kind === 'text')
      expect(captions).toHaveLength(1)
      expect(captions[0].originalXml).toContain('<w:t>1</w:t>')
      expect(captions[0].originalXml).toContain(math)
    } finally {
      editor.destroy()
    }
  })

  it('keeps an OLE caption in the native Word sequence without changing its embedding', async () => {
    const caption = (n: number, equation = '') =>
      '<w:p>' +
      equation +
      '<w:r><w:t>(</w:t></w:r>' +
      field(' SEQ Equation ', fieldChar('separate') + '<w:r><w:t>' + n + '</w:t></w:r>') +
      '<w:r><w:t>)</w:t></w:r></w:p>'
    const { editor, parsed } = await openMathTypeDoc(caption(1) + caption(2, object) + caption(3))
    try {
      const oleCaption = parsed.blocks[1]
      expect(oleCaption).toMatchObject({ type: 'passthrough', fieldDisplay: { kind: 'text' } })
      const tr = editor.state.tr.delete(0, editor.state.doc.child(0).nodeSize)
      expect(renumberSeqFields(tr, parsed.blocks)).toBe(1)
      editor.view.dispatch(tr)
      const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
      const saved = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
      expect(saved.blocks[0].originalXml).toBe(oleCaption.originalXml)
      expect(saved.blocks[1].fieldDisplay).toMatchObject({ kind: 'text', left: '(2)' })
    } finally {
      editor.destroy()
    }
  })

  it('counts and locates the label and uses one redaction position for its atom', async () => {
    const { editor } = await openMathTypeDoc(
      '<w:p>' + object + numbered + '<w:r><w:t>tail</w:t></w:r></w:p>',
    )
    try {
      const [bookmark] = collectBookmarks(editor.state.doc)
      expect(listGoToItems(editor.state.doc, 'field')).toEqual([
        { pos: bookmark.pos, label: '(3)' },
      ])
      expect(documentTextForWordCount(editor.state.doc)).toContain('(3)tail')
      const after = bookmark.pos + 1
      expect(redactTextBetween(editor.getJSON() as RedactableNode, after, after + 4)).toBe('tail')
      editor.commands.setTextSelection({ from: after, to: after + 4 })
      editor.commands.setRedaction('private')
      expect(redactTextBetween(editor.getJSON() as RedactableNode, after, after + 4)).toBe(
        placeholderSource('private'),
      )
    } finally {
      editor.destroy()
    }
  })

  it.each(['inside', 'outside'])(
    'cuts and pastes a field with a bookmark %s its macro',
    async (where) => {
      const start = '<w:bookmarkStart w:id="7" w:name="EqNum"/>'
      const end = '<w:bookmarkEnd w:id="7"/>'
      const section =
        '<w:fldSimple w:instr=" SEQ MTSec \\c ">' + instruction('2') + '</w:fldSimple>'
      const label = instruction('(') + section + instruction('.') + counter + instruction(')')
      const macro = (prompt: string) =>
        field(' MACROBUTTON MTPlaceRef \\* MERGEFORMAT ', field(' SEQ MTEqn \\h ') + prompt)
      const fieldXml = where === 'inside' ? macro(start + label + end) : start + macro(label) + end
      const chapter = field(' MACROBUTTON MTEditEquationSection2 ', field(' SEQ MTSec \\r 2 \\h '))
      const tab = '<w:r><w:tab/></w:r>'
      const ref = field(
        ' REF EqNum \\* Charformat \\! \\* MERGEFORMAT ',
        fieldChar('separate') + instruction('(2.3)'),
      )
      const button = field(' GOTOBUTTON EqNum ', ref)
      const { editor, parsed } = await openMathTypeDoc(
        '<w:p>' + chapter + tab + object + tab + fieldXml + '</w:p><w:p>' + button + '</w:p>',
      )
      try {
        const [anchor] = collectBookmarks(editor.state.doc)
        expect(anchor).toMatchObject({ name: 'EqNum', preview: '(2.3)' })
        goToBookmark(editor, anchor)
        const expected = editor.state.doc.nodeAt(anchor.pos)!.attrs
        const { dom } = editor.view.serializeForClipboard(editor.state.selection.content())
        editor.commands.deleteSelection()
        expect(collectBookmarks(editor.state.doc)).toEqual([])
        expect(editor.view.pasteHTML(dom.innerHTML, new Event('paste') as ClipboardEvent)).toBe(
          true,
        )
        expect(editor.state.doc.nodeAt(anchor.pos)!.attrs).toEqual(expected)
        expect(collectBookmarks(editor.state.doc)).toEqual([anchor])
        // Edit the equation so the save has to generate the pasted XML.
        const tr = editor.state.tr
        editor.state.doc.descendants((node, pos) => {
          if (node.type.name === 'docInlineMath')
            tr.setNodeMarkup(pos, undefined, inlineEquationNodeJson(node.attrs.latex).attrs)
        })
        editor.view.dispatch(tr)
        const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
        expect(plan.changedCount).toBe(1)
        const saved = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
        expect(saved.blocks[0].originalXml).toContain(fieldXml)
        expect(saved.blocks[0].runs?.find((r) => r.mathTypeFieldXml === fieldXml)?.text).toBe(
          '(2.3)',
        )
        expect(saved.blocks[0].originalXml).toContain('<m:oMath>')
        expect(saved.blocks[0].originalXml).not.toContain('<w:object')
        expect(saved.blocks[1].originalXml).toContain(button)
        expect(saved.blocks[1].originalXml).toBe(parsed.blocks[1].originalXml)
      } finally {
        editor.destroy()
      }
    },
  )

  it('resolves a new REF to the number instead of the entire equation paragraph', async () => {
    const { editor } = await openMathTypeDoc(
      '<w:p>' + object + numbered + '</w:p><w:p><w:r><w:t>See </w:t></w:r></w:p>',
    )
    try {
      const outcome = executeOps(editor, [
        { op: 'insertField', target: { blockIndexes: [1] }, type: 'REF', args: 'EqNum' },
      ])
      expect(outcome.ok, outcome.error).toBe(true)
      expect(editor.state.doc.child(1).textContent).toMatch(/\(3\)$/)
    } finally {
      editor.destroy()
    }
  })

  it('moves a number bookmark without duplicating it or disturbing the field', async () => {
    const { editor, parsed } = await openMathTypeDoc(
      '<w:p>' + object + numbered + '</w:p><w:p><w:r><w:t>Replacement</w:t></w:r></w:p>',
    )
    try {
      editor.commands.setTextSelection(editor.state.doc.content.size - 1)
      expect(addBookmark(editor, 'EqNum')).toBe(true)
      const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
      const saved = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
      expect(saved.blocks[0].originalXml).toContain(number)
      expect(saved.blocks[0].originalXml).not.toContain('w:bookmarkStart')
      expect(saved.blocks[1].bookmarks).toEqual(['EqNum'])
    } finally {
      editor.destroy()
    }
  })

  it.each(['body', 'table'])(
    'converts just one of two equations next to a bookmarked number in the %s',
    async (where) => {
      const p = '<w:p>' + object + '<w:r><w:tab/></w:r>' + object + numbered + '</w:p>'
      const { editor, parsed } = await openMathTypeDoc(
        (where === 'body' ? p : '<w:tbl><w:tr><w:tc>' + p + '</w:tc></w:tr></w:tbl>') +
          '<w:p>' +
          reference +
          '</w:p>',
      )
      try {
        const equations: number[] = []
        editor.state.doc.descendants((node, pos) => {
          if (node.type.name === 'docInlineMath') equations.push(pos)
        })
        expect(equations).toHaveLength(2)
        const [bookmark] = collectBookmarks(editor.state.doc)
        expect(bookmark).toMatchObject({ name: 'EqNum', preview: '(3)' })
        goToBookmark(editor, bookmark)
        expect(editor.state.doc.nodeAt(editor.state.selection.from)?.type.name).toBe(
          'docMathTypeField',
        )
        expect(pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks).changedCount).toBe(0)
        const second = equations[1]
        const latex = editor.state.doc.nodeAt(second)!.attrs.latex
        editor.view.dispatch(
          editor.state.tr.setNodeMarkup(second, undefined, inlineEquationNodeJson(latex).attrs),
        )
        const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
        expect(plan.changedCount).toBe(1)
        const saved = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
        const xml = saved.blocks[0].originalXml!
        expect(xml.match(/<w:object\b/g)).toHaveLength(1)
        expect(xml.match(/<m:oMath>/g)).toHaveLength(1)
        expect(xml.indexOf('<w:object')).toBeLessThan(xml.indexOf('<m:oMath>'))
        expect(xml).toContain(number)
        expect(xml.match(/w:bookmarkStart\b/g)).toHaveLength(1)
        expect(xml).toMatch(/<w:bookmarkStart\b[^>]*\/><w:r><w:fldChar w:fldCharType="begin"/)
        expect(xml).toContain(fieldChar('end') + '<w:bookmarkEnd')
        expect(saved.blocks[1].originalXml).toBe(parsed.blocks[1].originalXml)
        const runs =
          where === 'body'
            ? saved.blocks[0].runs!
            : saved.blocks[0].table!.rows[0][0].richParas![0].runs
        expect(runs.filter((r) => r.math).map((r) => Boolean(r.math!.oleXml))).toEqual([
          true,
          false,
        ])
        expect(runs.find((r) => r.mathTypeFieldXml)?.text).toBe('(3)')
      } finally {
        editor.destroy()
      }
    },
  )
})

describe('MathType editor rendering and conversion', () => {
  it('renders inline MathType as display-style MathML without negative position overlap and keeps untouched save clean', async () => {
    const { editor, parsed } = await openMathTypeDoc(
      '<w:p>' +
        '<w:r><w:tab/></w:r>' +
        `<w:r><w:rPr><w:position w:val="-50"/><w:sz w:val="24"/></w:rPr>${OBJECT_XML}</w:r>` +
        '<w:r><w:tab/><w:t>(5)</w:t></w:r>' +
        '</w:p>',
    )

    const mathEl = editor.view.dom.querySelector('.doc-inline-math')
    expect(mathEl).not.toBeNull()
    expect(mathEl!.innerHTML).toContain('<mfrac>')
    expect(mathEl!.innerHTML).toContain('displaystyle="true"')
    // WMF negative w:position must not shift the native MathML down into the next line
    const styledParent = mathEl!.closest('[style*="top:25pt"]')
    expect(styledParent).toBeNull()

    // Untouched document reports zero dirty blocks
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    expect(plan.changedCount).toBe(0)
    editor.destroy()
  })

  it('marks an inline MathType equation dirty when converted to native OMML even with identical LaTeX', async () => {
    const { editor, parsed } = await openMathTypeDoc(
      '<w:p>' +
        '<w:r><w:t xml:space="preserve">Eq: </w:t></w:r>' +
        `<w:r><w:rPr><w:position w:val="-20"/></w:rPr>${OBJECT_XML}</w:r>` +
        '</w:p>',
    )

    let mathPos = -1
    let mathLatex = ''
    editor.state.doc.descendants((node, pos) => {
      if (node.type.name === 'docInlineMath') {
        mathPos = pos
        mathLatex = String(node.attrs.latex ?? '')
      }
    })
    expect(mathPos).toBeGreaterThanOrEqual(0)
    expect(mathLatex).toBe('x=\\frac{a}{b}')

    // Convert in-place using the same attrs produced by EquationModal
    const next = inlineEquationNodeJson(mathLatex)
    editor.view.dispatch(editor.state.tr.setNodeMarkup(mathPos, undefined, next.attrs))

    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    expect(plan.changedCount).toBe(1)
    const saved = await saveDocx(parsed, plan.saveBlocks)
    const reparsed = await parseDocx(saved)
    const run = reparsed.blocks[0].runs?.find((r) => r.math)
    expect(run?.math?.oleXml).toBeUndefined()
    expect(run?.math?.omml).toContain('<m:f>')
    editor.destroy()
  })

  it('renders standalone MathType blocks as vector MathML with an edit/convert button and converts cleanly', async () => {
    const { editor, parsed } = await openMathTypeDoc(`<w:p><w:r>${OBJECT_XML}</w:r></w:p>`)

    const host = editor.view.dom.querySelector('.doc-formula-math')
    expect(host).not.toBeNull()
    expect(host!.innerHTML).toContain('<mfrac>')
    expect(editor.view.dom.querySelector('.doc-formula-edit')).not.toBeNull()

    const planBefore = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    expect(planBefore.changedCount).toBe(0)

    // Replace with native OMML block (same path as EquationModal)
    const next = editor.schema.nodeFromJSON(equationBlockJson('x=\\frac{a}{b}'))
    const first = editor.state.doc.child(0)
    editor.view.dispatch(editor.state.tr.replaceWith(0, first.nodeSize, next))

    const planAfter = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    expect(planAfter.changedCount).toBe(1)
    const saved = await saveDocx(parsed, planAfter.saveBlocks)
    const reparsed = await parseDocx(saved)
    expect(reparsed.blocks[0].formulaDisplay?.oleMathType).toBeUndefined()
    expect(reparsed.blocks[0].formulaDisplay?.mathml).toContain('<mfrac>')
    editor.destroy()
  })

  it('uses vertical-align instead of relative top offset for lowered fallback inline OLE images', async () => {
    const { editor, parsed } = await openMathTypeDoc(
      '<w:p>' +
        '<w:r><w:tab/></w:r>' +
        `<w:r><w:rPr><w:position w:val="-50"/></w:rPr>${OBJECT_XML}</w:r>` +
        '<w:r><w:tab/><w:t>(5)</w:t></w:r>' +
        '</w:p>',
      'AAECAwQ=',
    )

    const img = editor.view.dom.querySelector('img.doc-inline-img') as HTMLImageElement | null
    expect(img).not.toBeNull()
    expect(img!.style.verticalAlign).toBe('-25pt')
    expect(img!.closest('[style*="top:25pt"]')).toBeNull()

    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    expect(plan.changedCount).toBe(0)
    editor.destroy()
  })

  it('renders and converts a MathType equation inside a table cell while keeping untouched tables clean', async () => {
    const { editor, parsed } = await openMathTypeDoc(
      '<w:tbl><w:tr><w:tc><w:p>' +
        '<w:r><w:tab/></w:r>' +
        `<w:r><w:rPr><w:position w:val="-50"/><w:sz w:val="24"/></w:rPr>${OBJECT_XML}</w:r>` +
        '<w:r><w:tab/><w:t>(5)</w:t></w:r>' +
        '</w:p></w:tc></w:tr></w:tbl>',
    )

    const mathEl = editor.view.dom.querySelector('td .doc-inline-math')
    expect(mathEl).not.toBeNull()
    expect(mathEl!.innerHTML).toContain('<mfrac>')

    const planBefore = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    expect(planBefore.changedCount).toBe(0)

    let mathPos = -1
    editor.state.doc.descendants((node, pos) => {
      if (node.type.name === 'docInlineMath') mathPos = pos
    })
    expect(mathPos).toBeGreaterThanOrEqual(0)
    const next = inlineEquationNodeJson('x=\\frac{a}{b}')
    editor.view.dispatch(editor.state.tr.setNodeMarkup(mathPos, undefined, next.attrs))

    const planAfter = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    expect(planAfter.changedCount).toBe(1)
    const saved = await saveDocx(parsed, planAfter.saveBlocks)
    const reparsed = await parseDocx(saved)
    const cellRuns = reparsed.blocks[0].table?.rows[0]?.[0]?.richParas?.[0]?.runs
    const mathRun = cellRuns?.find((r) => r.math)
    expect(mathRun?.math?.oleXml).toBeUndefined()
    expect(mathRun?.math?.omml).toContain('<m:f>')
    editor.destroy()
  })
})

describe('re-editing converted MathType equations in the equation dialog', () => {
  const object = `<w:r>${OBJECT_XML}</w:r>`
  const inline = `<w:p><w:r><w:t>Eq.</w:t></w:r>${object}</w:p>`
  const standalone = `<w:p>${object}</w:p>`
  it.each([
    {
      shape: 'an inline pile with an empty last row',
      body: inline,
      control: '.doc-inline-math',
      records: [4, 0, 2, 1, ...line(ch('x')), ...line(), 0],
      layout: '<m:eqArr>',
      tokens: ['x'],
    },
    {
      shape: 'a standalone skewed fraction',
      body: standalone,
      control: '.doc-formula-edit',
      records: template(11, 2, line(ch('a')), line(ch('x'))),
      layout: '<m:type m:val="skw"/>',
      tokens: ['a', 'x'],
    },
    {
      shape: 'a left-justified matrix',
      body: inline,
      control: '.doc-inline-math',
      records: [5, 0, 1, 1, 0, 1, 2, 0, 0, ...line(ch('a')), ...line(ch('x')), 0],
      layout: '<m:mcJc m:val="left"/>',
      tokens: ['a', 'x'],
    },
    {
      shape: 'an equation with only its top border displayed',
      body: inline,
      control: '.doc-inline-math',
      records: template(37, 8, line(ch('x'))),
      layout: '<m:hideBot m:val="1"/>',
      tokens: ['x'],
    },
  ])(
    'converts, edits, saves and reopens $shape',
    async ({ body, control, records, layout, tokens }) => {
      const binary = buildMathTypeOle(Uint8Array.from([...V5, ...line(records), 0]))
      const { editor, parsed } = await openMathTypeDoc(body, binary)
      const unchanged = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
      expect(unchanged.changedCount).toBe(0)
      const original = await JSZip.loadAsync(await saveDocx(parsed, unchanged.saveBlocks))
      expect(await original.file('word/embeddings/oleObject1.bin')!.async('base64')).toBe(binary)
      const equation = (e: Editor) => e.view.dom.querySelector(control)!
      submitEquation(editor, equation(editor))
      const converted = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
      const afterConversion = await parseDocx(await saveDocx(parsed, converted.saveBlocks))
      const xml = afterConversion.blocks[0].originalXml!
      expect(xml).toContain(layout)
      expect(xml).not.toContain('<w:object')
      if (layout === '<m:eqArr>') expect(xml).toContain('<m:e/></m:eqArr>')
      const change = (next: string) => (host: HTMLElement) => {
        const fields = Array.from(host.querySelectorAll<HTMLInputElement>('fieldset input'))
        expect(fields.map((input) => input.value)).toEqual(tokens)
        fill(fields.at(-1)!, next)
      }
      submitEquation(editor, equation(editor), change('y'))
      const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
      const reopened = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
      const expected = xml.replace('<m:t>x</m:t>', '<m:t>y</m:t>')
      expect(expected).not.toBe(xml)
      expect(reopened.blocks[0].originalXml).toBe(expected)
      editor.destroy()

      const again = editorFor(reopened)
      submitEquation(again, equation(again), (host) => {
        const field = Array.from(host.querySelectorAll<HTMLInputElement>('fieldset input')).at(-1)!
        expect(field.value).toBe('y')
        fill(field, 'z')
      })
      const last = pmDocToSavePlan(again.getJSON() as PmNode, reopened.blocks)
      const editedAgain = await parseDocx(await saveDocx(reopened, last.saveBlocks))
      expect(editedAgain.blocks[0].originalXml).toBe(xml.replace('<m:t>x</m:t>', '<m:t>z</m:t>'))
      again.destroy()
    },
  )

  it('lets the user fill an empty converted square root', async () => {
    const binary = buildMathTypeOle(Uint8Array.from([...V5, ...line(template(10, 0, [1, 1])), 0]))
    const { editor, parsed } = await openMathTypeDoc(standalone, binary)
    const button = () => editor.view.dom.querySelector('.doc-formula-edit')!
    expect(editor.view.dom.querySelector('math msqrt')).not.toBeNull()
    submitEquation(editor, button())
    submitEquation(editor, button(), (host) => {
      const latex = host.querySelector<HTMLInputElement>('label input')!
      expect(latex.value).toBe('\\sqrt{}')
      fill(latex, '\\sqrt{x}')
    })
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const reopened = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
    expect(reopened.blocks[0].formulaDisplay?.tokens).toEqual(['x'])
    expect(reopened.blocks[0].formulaDisplay?.oleMathType).toBeUndefined()
    editor.destroy()
  })

  it('keeps both display equations and their intervening text when editing the second equation', async () => {
    const zone = (text: string) => `<m:oMath><m:r><m:t>${text}</m:t></m:r></m:oMath>`
    const para =
      '<w:p><m:oMathPara>' +
      zone('a') +
      '</m:oMathPara><w:r><w:t> and </w:t></w:r>' +
      '<m:oMathPara>' +
      zone('b') +
      '</m:oMathPara></w:p>'
    const { editor, parsed } = await openMathTypeDoc(para)
    submitEquation(editor, editor.view.dom.querySelector('.doc-formula-edit')!, (host) => {
      expect(host.querySelector('button[aria-pressed]')).toBeNull()
      const fields = host.querySelectorAll<HTMLInputElement>('fieldset input')
      expect(Array.from(fields, (field) => field.value)).toEqual(['a', 'b'])
      fill(fields[1], 'y')
    })
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const reopened = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
    expect(reopened.blocks[0].originalXml).toBe(para.replace(zone('b'), zone('y')))
    editor.destroy()
  })

  it('exports a Word matrix as LaTeX while editing its text in the original layout', async () => {
    const paragraph =
      '<w:p><m:oMathPara><m:oMath><m:m><m:mPr><m:ctrlPr><w:rPr><w:i/></w:rPr>' +
      '</m:ctrlPr></m:mPr><m:mr><m:e><m:r><m:t>x</m:t></m:r></m:e></m:mr>' +
      '</m:m></m:oMath></m:oMathPara></w:p>'
    const parsed = await parseDocx(await buildDocx({ bodyXml: paragraph }))
    const editor = editorFor(parsed)
    const latex = '\\begin{matrix} x \\end{matrix}'
    expect(serializeRangeToHtml(editor, 0, 0)).toContain('<formula>' + latex + '</formula>')
    expect(documentToMarkdown(editor).markdown).toContain('$$\n' + latex + '\n$$')
    const button = () => editor.view.dom.querySelector('.doc-formula-edit')!
    submitEquation(editor, button(), (host) => {
      fill(host.querySelector<HTMLInputElement>('fieldset input')!, 'y')
      flushSync(() => host.querySelector<HTMLButtonElement>('button[aria-pressed]')!.click())
      expect(host.querySelector<HTMLInputElement>('label input')!.value).toBe(
        '\\begin{matrix} y \\end{matrix}',
      )
    })
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const reopened = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
    expect(reopened.blocks[0].originalXml).toBe(paragraph.replace('>x<', '>y<'))
    editor.destroy()

    const again = editorFor(reopened)
    const openLatex = (host: HTMLElement) => {
      flushSync(() => host.querySelector<HTMLButtonElement>('button[aria-pressed]')!.click())
      const input = host.querySelector<HTMLInputElement>('label input')!
      expect(input.value).toBe('\\begin{matrix} y \\end{matrix}')
      return input
    }
    const edit = () => again.view.dom.querySelector('.doc-formula-edit')!
    submitEquation(again, edit(), openLatex)
    expect(pmDocToSavePlan(again.getJSON() as PmNode, reopened.blocks).changedCount).toBe(0)
    submitEquation(again, edit(), (host) => fill(openLatex(host), '\\sqrt{z}'))
    const changed = pmDocToSavePlan(again.getJSON() as PmNode, reopened.blocks)
    const rewritten = await parseDocx(await saveDocx(reopened, changed.saveBlocks))
    expect(rewritten.blocks[0].formulaDisplay?.latex).toBe('\\sqrt{z}')
    again.destroy()
  })

  it('carries a LaTeX rewrite back to text editing before saving a converted equation', async () => {
    const binary = buildMathTypeOle(
      Uint8Array.from([...V5, ...line(template(11, 2, line(ch('a')), line(ch('b')))), 0]),
    )
    const { editor, parsed } = await openMathTypeDoc(standalone, binary)
    const edit = () => editor.view.dom.querySelector('.doc-formula-edit')!
    submitEquation(editor, edit())
    submitEquation(editor, edit(), (host) => {
      const toggle = host.querySelector<HTMLButtonElement>('button[aria-pressed]')!
      flushSync(() => toggle.click())
      const latex = host.querySelector<HTMLInputElement>('label input')!
      fill(latex, '\\sqrt{')
      expect(toggle.disabled).toBe(true)
      fill(latex, '\\sqrt{z}')
      flushSync(() => toggle.click())
      const fields = host.querySelectorAll<HTMLInputElement>('fieldset input')
      expect(Array.from(fields, (field) => field.value)).toEqual(['z'])
      fill(fields[0], 'w')
    })
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const reopened = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
    expect(reopened.blocks[0].formulaDisplay?.latex).toBe('\\sqrt{w}')
    editor.destroy()
  })

  it('keeps the surrounding paragraph when the user chooses a new LaTeX expression', async () => {
    const xml =
      '<m:oMath><m:f><m:fPr><m:type m:val="skw"/></m:fPr>' +
      '<m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f></m:oMath>'
    const start =
      '<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>Before</w:t></w:r><m:oMathPara>'
    const end = '</m:oMathPara><w:r><w:t>After</w:t></w:r></w:p>'
    const { editor, parsed } = await openMathTypeDoc(start + xml + end)
    submitEquation(editor, editor.view.dom.querySelector('.doc-formula-edit')!, (host) => {
      flushSync(() => host.querySelector<HTMLButtonElement>('button[aria-pressed]')!.click())
      expect(host.querySelector<HTMLButtonElement>('.btn-primary')!.disabled).toBe(true)
      fill(host.querySelector<HTMLInputElement>('label input')!, '\\sqrt{x}')
    })
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const after = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
    const result = after.blocks[0].originalXml!
    expect(result).toContain(start)
    expect(result).toContain('<m:rad>')
    expect(result).toContain(end)
    editor.destroy()
  })

  it('saves a display equation edit together with a rejected revision in the paragraph', async () => {
    const prefix = '<w:p><m:oMathPara><m:oMath><m:r><m:t>'
    const suffix = '</m:t></m:r></m:oMath></m:oMathPara>'
    const inserted = '<w:ins w:id="7" w:author="Alex"><w:r><w:t>Added</w:t></w:r></w:ins>'
    const { editor, parsed } = await openMathTypeDoc(prefix + 'x' + suffix + inserted + '</w:p>')
    submitEquation(editor, editor.view.dom.querySelector('.doc-formula-edit')!, (host) => {
      fill(host.querySelector<HTMLInputElement>('label input')!, 'y')
    })
    const revisions = collectRevisions(editor.state.doc)
    expect(revisions.map((revision) => revision.kind)).toEqual(['protectedIns'])
    applyRevisions(editor, revisions, 'reject')
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const reopened = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
    expect(reopened.blocks[0].formulaDisplay?.tokens).toEqual(['y'])
    expect(reopened.blocks[0].originalXml).not.toContain('Added')
    editor.destroy()
  })

  it.each(['ins', 'del'] as const)(
    'saves an edited equation after resolving its %s block revision',
    async (kind) => {
      const paragraph =
        '<w:p><m:oMathPara><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></m:oMathPara></w:p>'
      const initial = await parseDocx(await buildDocx({ bodyXml: paragraph }))
      const tracked = await saveDocx(initial, [
        { kind: 'xml', xml: paragraph, revision: { kind, id: '7', author: 'Alex' } },
      ])
      const parsed = await parseDocx(tracked)
      const editor = editorFor(parsed)
      const blockKind = kind === 'ins' ? 'blockIns' : 'blockDel'
      const revisions = collectRevisions(editor.state.doc).filter(
        (revision) => revision.kind === blockKind,
      )
      expect(revisions).toHaveLength(1)
      applyRevisions(editor, revisions, kind === 'ins' ? 'accept' : 'reject')
      submitEquation(editor, editor.view.dom.querySelector('.doc-formula-edit')!, (host) => {
        fill(host.querySelector<HTMLInputElement>('label input')!, 'y')
      })
      const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
      const reopened = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
      expect(reopened.blocks[0].formulaDisplay?.tokens).toEqual(['y'])
      expect(reopened.blocks[0].blockRevision).toBeUndefined()
      editor.destroy()
    },
  )
})
