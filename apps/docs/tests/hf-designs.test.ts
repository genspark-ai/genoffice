/** The built-in headers and footers: what the gallery shows is what the file holds */
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { Editor } from '@tiptap/core'
import {
  buildBlankDocx,
  parseDocx,
  saveDocx,
  type HeaderFooter,
  type SaveBlock,
} from '@genoffice/docx-engine'
import { HF_DESIGNS, hfDesignValue } from '../src/renderer/editor/hf-designs'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  hfEditSwaps,
  recordHfEdit,
  replayedHfEdits,
  replayHfEditSwaps,
} from '../src/renderer/editor/hf-link-history'
import { hfTextCommit, resolveHf, withHfEdit } from '../src/renderer/hf-sections'

async function blank() {
  const parsed = await parseDocx(await buildBlankDocx())
  return { parsed, blocks: originals(parsed) }
}
const originals = (parsed: Awaited<ReturnType<typeof parseDocx>>): SaveBlock[] =>
  parsed.blocks
    .filter((b) => !b.hidden && b.docxIndex !== null)
    .map((b) => ({ kind: 'original', docxIndex: b.docxIndex! }))
const partOf = async (bytes: Uint8Array, name: string) =>
  (await JSZip.loadAsync(bytes)).file(name)!.async('string')

const LOOKS = ['color', 'shading', 'bold', 'sizeHalfPoints', 'caps'] as const

describe('built-in headers and footers', () => {
  for (const kind of ['header', 'footer'] as const)
    for (const { id } of HF_DESIGNS)
      it(`${kind} ${id} reads back as it was applied`, async () => {
        const { parsed, blocks } = await blank()
        const value = hfDesignValue(id, kind, 9000)!
        const bytes = await saveDocx(parsed, blocks, { [kind]: value })
        // stated in the file, or a Normal with spacing would open the strip up
        expect(await partOf(bytes, `word/${kind}1.xml`)).toMatch(
          /<w:spacing w:before="0" w:after="0"/,
        )
        const saved = await parseDocx(bytes)
        const back = kind === 'header' ? saved.headerParas! : saved.footerParas!
        expect(back).toHaveLength(value.paras!.length)
        value.paras!.forEach((para, i) => {
          const { runs, ...format } = para
          const { runs: readRuns, ...read } = back[i]
          for (const key of [
            'align',
            'shadingFill',
            'borders',
            'spaceBefore',
            'spaceAfter',
          ] as const)
            expect(read[key] || undefined, key).toEqual(format[key] || undefined)
          expect(read.borderLines ?? {}).toMatchObject(format.borderLines ?? {})
          expect((read.tabStops ?? []).map(({ pos, val }) => ({ pos, val }))).toEqual(
            format.tabStops ?? [],
          )
          // letter by letter, since a save may join or part runs
          const letters = (of: typeof runs) =>
            of.flatMap((run) =>
              [...run.text].map((ch) => [ch, ...LOOKS.map((look) => run[look] || undefined)]),
            )
          expect(letters(readRuns)).toEqual(letters(runs))
        })
      })

  it('takes the place of a table and keeps the watermark', async () => {
    const { parsed, blocks } = await blank()
    const first = await saveDocx(parsed, blocks, { header: { text: 'Old' }, watermark: 'DRAFT' })
    const zip = await JSZip.loadAsync(first)
    const name = Object.keys(zip.files).find((n) => /^word\/header\d+\.xml$/.test(n))!
    const xml = await zip.file(name)!.async('string')
    zip.file(
      name,
      xml.replace(
        '</w:hdr>',
        '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>' +
          '<w:p><w:r><w:t>Old cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/></w:hdr>',
      ),
    )
    const again = await parseDocx(await zip.generateAsync({ type: 'uint8array' }))
    const out = await saveDocx(again, originals(again), {
      header: hfDesignValue('banded', 'header', 9000)!,
    })
    const header = await partOf(out, name)
    expect(header).not.toContain('<w:tbl>')
    expect(header).not.toContain('Old')
    expect(header).toContain('v:textpath')
    expect(header).toContain('1F3864')
    expect((await parseDocx(out)).headerParas!.some((p) => p.shadingFill === '1F3864')).toBe(true)
  })

  it('is undone and redone as one step', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: '<p>Body</p>',
    })
    const state = {
      sections: [{ lastBlockIndex: 0, headerRefs: {}, footerRefs: {} }] as never,
      edits: { '0:header': { text: 'Mine' } } as Record<string, HeaderFooter>,
      links: {},
    }
    let edits = state.edits
    editor.on('transaction', ({ transaction }) => {
      const swaps = replayedHfEdits(transaction)
      if (swaps.length) edits = replayHfEditSwaps({ ...state, edits }, swaps)
    })
    const after = withHfEdit(state, 0, 'header', 'default', hfDesignValue('grid', 'header', 9000)!)!
    recordHfEdit(editor, hfEditSwaps(edits, after.edits), false)
    edits = after.edits
    editor.commands.undo()
    expect(edits['0:header']).toEqual({ text: 'Mine' })
    editor.commands.redo()
    expect(edits['0:header'].paras![0].borders).toBe('tb')
    editor.destroy()
  })

  it('hides the pictures it replaced, also once its text is edited', () => {
    const design = hfDesignValue('austin', 'header', 9000)!
    const typed = hfTextCommit(design, { text: 'Typed' })
    for (const own of [design, typed]) {
      const shown = resolveHf(
        {
          sections: [
            { lastBlockIndex: 0, headerRefs: { default: 'rId1' }, footerRefs: {} },
          ] as never,
          edits: { '0:header': own },
          links: {},
          parsed: {
            hfParts: {
              rId1: {
                text: '',
                hasPageNumber: false,
                paras: [],
                images: [{ dataUrl: 'logo' }, { dataUrl: 'mark', watermark: true }],
              },
            },
          },
        },
        0,
        'header',
        'default',
      )
      expect(shown.images!.map((img) => img.dataUrl)).toEqual(['mark'])
    }
  })
})
