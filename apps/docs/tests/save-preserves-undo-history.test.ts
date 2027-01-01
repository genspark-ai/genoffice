import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { Editor } from '@tiptap/core'
import { closeHistory } from '@tiptap/pm/history'
import { CellSelection } from '@tiptap/pm/tables'
import { parseDocx, readSections } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  anchorEpochOf,
  blocksToPmDoc,
  pmDocOptions,
  pmDocToSavePlan,
  type PmNode,
} from '../src/renderer/editor/convert'
import {
  anchorRebaseKey,
  BatchTopLevelAttrStep,
  planAnchorRebase,
} from '../src/renderer/editor/anchor-rebase'
import { inheritFrom, inheritTableFormatting } from '../src/renderer/ai/inherit-formatting'
import { pictureIntoLine, TABLE_TRAILING_SKIP } from '../src/renderer/editor/extensions'
import { PERM_REGIONS_LOAD } from '../src/renderer/editor/perm-regions'
import { SECTION_GUARD_PASS } from '../src/renderer/editor/section-edit-guard'
import { noteDocumentSwapped, save, type FileActionContext } from '../src/renderer/file-actions'
import { EMPTY_HF_VARIANTS } from '../src/renderer/doc-state'

;(globalThis as { CSS?: unknown }).CSS ??= { escape: (s: string) => s }

const dirs: string[] = []
const editors: Editor[] = []

afterEach(async () => {
  for (const editor of editors.splice(0)) editor.destroy()
  for (const dir of dirs.splice(0)) await rm(dir, { recursive: true, force: true })
})

async function createDocFixture(
  bodyXml: string,
  parts: Omit<Parameters<typeof buildDocx>[0], 'bodyXml'> = {},
) {
  noteDocumentSwapped()
  const bytes = await buildDocx({ bodyXml, ...parts })
  const parsed = await parseDocx(bytes)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-save-undo-'))
  dirs.push(dir)
  const path = join(dir, 'fixture.docx')
  await writeFile(path, bytes)

  let scrollRequests = 0
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    editorProps: { handleScrollToSelection: () => true },
    content: blocksToPmDoc(parsed.blocks, readSections(parsed), pmDocOptions(parsed)),
  })
  editors.push(editor)
  editor.on('transaction', ({ transaction }) => {
    if (transaction.scrolledIntoView) scrollRequests++
  })

  const state = {
    editor,
    doc: { parsed, filePath: path, fileName: 'fixture.docx', hash: 'fixture' },
    dirtyRef: { current: false },
    saveInFlightRef: { current: false },
    saveIncompleteRef: { current: false },
    inkAnnotations: [],
    sections: readSections(parsed),
    sectionsDirty: [],
    pgNumDirtySections: [],
    hfVariants: EMPTY_HF_VARIANTS,
    hfVariantsDirty: [],
    sectionHfEdits: {},
    hfLinks: {},
    styleUpserts: {},
    pendingNumbering: { newDefs: [], restartNums: [] },
  }
  const noop = () => {}
  const ctx = new Proxy(state, {
    get(target, prop) {
      if (prop === 'setDoc')
        return (updater: (prev: typeof state.doc) => typeof state.doc) => {
          target.doc = updater(target.doc)
        }
      if (prop in target) return Reflect.get(target, prop)
      if (prop === 'endManualHyphenation') return noop
      if (typeof prop === 'string' && (/^set[A-Z]/.test(prop) || /^on[A-Z]/.test(prop))) return noop
      return undefined
    },
  }) as unknown as FileActionContext

  window.desktop = {
    saveDocx: async (target: string, data: ArrayBuffer) => {
      await writeFile(target, new Uint8Array(data))
      return { ok: true }
    },
  } as unknown as typeof window.desktop

  const readTextsOnDisk = async () => {
    const zip = await JSZip.loadAsync(await readFile(path))
    const xml = await zip.file('word/document.xml')!.async('string')
    return [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1])
  }

  return { editor, ctx, path, state, readTextsOnDisk, scrollRequests: () => scrollRequests }
}

function paragraphTexts(editor: Editor): string[] {
  const texts: string[] = []
  editor.state.doc.forEach((node) => {
    texts.push(node.textContent)
  })
  return texts
}

describe('Docs save preserves undo history and selections via epoch-tagged anchor rebase', () => {
  it.each([false, true])(
    'preserves Undo and Redo across save boundaries after paragraph insertion and edits (auto=%s)',
    async (auto) => {
      const { editor, ctx, readTextsOnDisk } = await createDocFixture(
        '<w:p><w:r><w:t>First paragraph</w:t></w:r></w:p>',
      )

      // Edit 1: append a new paragraph (changes child count & assigns new docxIndex on save)
      editor.commands.insertContentAt(editor.state.doc.content.size, {
        type: 'docParagraph',
        content: [{ type: 'text', text: 'Second paragraph' }],
      })
      // Edit 2: type into the first paragraph
      editor.view.dispatch(editor.state.tr.insertText('Updated ', 1))

      expect(paragraphTexts(editor)).toEqual(['Updated First paragraph', 'Second paragraph'])
      expect(await save(ctx, false, auto)).toBe(true)
      expect(await readTextsOnDisk()).toEqual(['Updated First paragraph', 'Second paragraph'])

      // Undo Edit 2 (typing) across the save boundary
      expect(editor.can().undo()).toBe(true)
      expect(editor.commands.undo()).toBe(true)
      expect(paragraphTexts(editor)).toEqual(['First paragraph', 'Second paragraph'])

      // Undo Edit 1 (inserted paragraph) across the save boundary
      expect(editor.can().undo()).toBe(true)
      expect(editor.commands.undo()).toBe(true)
      expect(paragraphTexts(editor)).toEqual(['First paragraph'])

      // Redo both edits cleanly and save again
      expect(editor.commands.redo()).toBe(true)
      expect(editor.commands.redo()).toBe(true)
      expect(paragraphTexts(editor)).toEqual(['Updated First paragraph', 'Second paragraph'])
      expect(await save(ctx, false, auto)).toBe(true)
      expect(await readTextsOnDisk()).toEqual(['Updated First paragraph', 'Second paragraph'])
    },
  )

  it.each([false, true])(
    'keeps Undo and Redo when the save gives a copied note mark its own note (auto=%s)',
    async (auto) => {
      const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
      const { editor, ctx, path } = await createDocFixture(
        '<w:p><w:r><w:t>Noted</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r></w:p>' +
          '<w:p><w:r><w:t>Plain</w:t></w:r></w:p>',
        {
          extraRels:
            '<Relationship Id="rId40" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>',
          extraParts: [
            {
              path: 'word/footnotes.xml',
              xml: `<w:footnotes ${ns}><w:footnote w:id="2"><w:p><w:r><w:t>A note</w:t></w:r></w:p></w:footnote></w:footnotes>`,
              contentType:
                'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
            },
          ],
        },
      )
      const idsOnDisk = async () => {
        const zip = await JSZip.loadAsync(await readFile(path))
        const ids = async (part: string, tag: string) =>
          [
            ...(await zip.file(part)!.async('string')).matchAll(
              new RegExp(`<w:${tag} w:id="(\\d+)"`, 'g'),
            ),
          ].map((m) => m[1])
        return [
          await ids('word/document.xml', 'footnoteReference'),
          await ids('word/footnotes.xml', 'footnote'),
        ]
      }

      editor.view.dispatch(editor.state.tr.insertText('Typed ', 1))
      // what dragging the paragraph with Ctrl held leaves: the same paragraph once more
      editor.view.dispatch(
        closeHistory(editor.state.tr).insert(
          editor.state.doc.content.size,
          editor.state.doc.child(0),
        ),
      )
      expect(await save(ctx, false, auto)).toBe(true)
      const split = [
        ['2', '3'],
        ['2', '3'],
      ]
      expect(await idsOnDisk()).toEqual(split)

      // later saves add no further note
      editor.view.dispatch(closeHistory(editor.state.tr).insertText('More ', 1))
      expect(await save(ctx, false, auto)).toBe(true)
      expect(await idsOnDisk()).toEqual(split)

      for (const texts of [
        ['Typed Noted', 'Plain', 'Typed Noted'],
        ['Typed Noted', 'Plain'],
        ['Noted', 'Plain'],
      ]) {
        expect(editor.commands.undo()).toBe(true)
        expect(paragraphTexts(editor)).toEqual(texts)
      }
      expect(await save(ctx, false, auto)).toBe(true)
      expect((await idsOnDisk())[0]).toEqual(['2'])

      expect(editor.commands.redo()).toBe(true)
      expect(editor.commands.redo()).toBe(true)
      expect(await save(ctx, false, auto)).toBe(true)
      expect(await idsOnDisk()).toEqual(split)
    },
  )

  it('prevents stale docxIndex resurrection when undoing a deletion across save and saving again', async () => {
    const alphaXml = '<w:p><w:r><w:t>Alpha</w:t></w:r></w:p>'
    const betaXml = '<w:p><w:r><w:t>Beta</w:t></w:r></w:p>'
    const gammaXml = '<w:p><w:r><w:t>Gamma</w:t></w:r></w:p>'
    const { editor, ctx, readTextsOnDisk, path, state } = await createDocFixture(
      alphaXml + betaXml + gammaXml,
    )

    // Delete middle paragraph "Beta" (at child index 1).
    const betaFrom = editor.state.doc.child(0).nodeSize
    const betaTo = betaFrom + editor.state.doc.child(1).nodeSize
    editor.view.dispatch(editor.state.tr.delete(betaFrom, betaTo))
    expect(paragraphTexts(editor)).toEqual(['Alpha', 'Gamma'])

    // Save #1: disk becomes [Alpha (0), Gamma (1)], and Gamma's live anchor is rebased to index 1 + epoch E.
    expect(await save(ctx, false, false)).toBe(true)
    expect(await readTextsOnDisk()).toEqual(['Alpha', 'Gamma'])

    // Undo deletion: Beta returns carrying its old docxIndex=1 / stale epoch=1.
    // AnchorRebaseExtension must immediately clear Beta's stale anchor in the live doc
    // so zero duplicate docxIndex exists even before Save #2.
    expect(editor.commands.undo()).toBe(true)
    expect(paragraphTexts(editor)).toEqual(['Alpha', 'Beta', 'Gamma'])
    const activeEpoch = anchorEpochOf(state.doc.parsed.blocks)
    expect(activeEpoch).not.toBeNull()
    expect(editor.state.doc.child(0).attrs).toMatchObject({
      docxIndex: 0,
      docxEpoch: activeEpoch,
    })
    expect(editor.state.doc.child(1).attrs).toMatchObject({
      docxIndex: null,
      docxEpoch: null,
    })
    expect(editor.state.doc.child(2).attrs).toMatchObject({
      docxIndex: 1,
      docxEpoch: activeEpoch,
    })

    // Save #2: Gamma must keep its original XML & text, and Beta must be written safely without overwriting Gamma.
    expect(await save(ctx, false, false)).toBe(true)
    expect(await readTextsOnDisk()).toEqual(['Alpha', 'Beta', 'Gamma'])
    const reparsedAfterUndo = await parseDocx(await readFile(path))
    expect(
      reparsedAfterUndo.blocks
        .filter((b) => !b.hidden)
        .map((b) => (b.runs ?? []).map((r) => r.text ?? '').join('')),
    ).toEqual(['Alpha', 'Beta', 'Gamma'])

    // Redo deletion + Save #3 -> ['Alpha', 'Gamma']; Undo again + Save #4 -> ['Alpha', 'Beta', 'Gamma']
    expect(editor.commands.redo()).toBe(true)
    expect(await save(ctx, false, true)).toBe(true)
    expect(await readTextsOnDisk()).toEqual(['Alpha', 'Gamma'])

    expect(editor.commands.undo()).toBe(true)
    expect(await save(ctx, false, true)).toBe(true)
    expect(await readTextsOnDisk()).toEqual(['Alpha', 'Beta', 'Gamma'])
  })

  it.each([false, true])(
    'preserves table CellSelection, cell undo, and viewport scroll across save (auto=%s)',
    async (auto) => {
      const tableXml =
        '<w:tbl>' +
        '<w:tr><w:tc><w:p><w:r><w:t>R1C1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>R1C2</w:t></w:r></w:p></w:tc></w:tr>' +
        '<w:tr><w:tc><w:p><w:r><w:t>R2C1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>R2C2</w:t></w:r></w:p></w:tc></w:tr>' +
        '</w:tbl>'
      const { editor, ctx, readTextsOnDisk, scrollRequests } = await createDocFixture(tableXml)

      // Find cell positions to edit R1C1 and select R1C1..R1C2 as a CellSelection.
      const cellPositions: number[] = []
      editor.state.doc.descendants((node, pos) => {
        if (node.type.name === 'docTableCell') {
          cellPositions.push(pos)
          return false
        }
        return true
      })
      expect(cellPositions).toHaveLength(4)

      // Edit text inside R1C1 and also insert a trailing paragraph so save triggers anchor rebase.
      editor.view.dispatch(editor.state.tr.insertText('Edited ', cellPositions[0]! + 2))
      editor.commands.insertContentAt(editor.state.doc.content.size, {
        type: 'docParagraph',
        content: [{ type: 'text', text: 'After table' }],
      })

      // Re-find cell positions after edits and create a multi-cell CellSelection.
      const updatedCells: number[] = []
      editor.state.doc.descendants((node, pos) => {
        if (node.type.name === 'docTableCell') {
          updatedCells.push(pos)
          return false
        }
        return true
      })
      editor.view.dispatch(
        editor.state.tr.setSelection(
          CellSelection.create(editor.state.doc, updatedCells[0]!, updatedCells[1]!),
        ),
      )
      expect(editor.state.selection).toBeInstanceOf(CellSelection)

      expect(await save(ctx, false, auto)).toBe(true)
      expect(editor.state.selection).toBeInstanceOf(CellSelection)
      expect(scrollRequests()).toBe(0)
      expect(await readTextsOnDisk()).toContain('Edited R1C1')

      // Undo trailing paragraph + Undo cell text edit cleanly
      expect(editor.commands.undo()).toBe(true)
      expect(editor.commands.undo()).toBe(true)
      expect(await save(ctx, false, auto)).toBe(true)
      const finalTexts = await readTextsOnDisk()
      expect(finalTexts).toContain('R1C1')
      expect(finalTexts).not.toContain('Edited R1C1')
      expect(finalTexts).not.toContain('After table')
    },
  )

  it('preserves pending caret storedMarks across an in-place anchor rebase save', async () => {
    const { editor, ctx } = await createDocFixture('<w:p><w:r><w:t>Hello</w:t></w:r></w:p>')

    // Insert a paragraph so save must allocate and rebase a new docxIndex + docxEpoch.
    editor.commands.insertContentAt(editor.state.doc.content.size, {
      type: 'docParagraph',
      content: [{ type: 'text', text: 'Second line' }],
    })
    // Pick a font/size at caret (storedMarks) right before autosave.
    editor
      .chain()
      .setTextSelection(1)
      .setMark('docTextStyle', { fontAscii: 'Arial', sizeHalfPoints: 24 })
      .run()
    expect(editor.state.storedMarks?.some((m) => m.type.name === 'docTextStyle')).toBe(true)

    expect(await save(ctx, false, true)).toBe(true)

    const styleMark = editor.state.storedMarks?.find((m) => m.type.name === 'docTextStyle')
    expect(styleMark).toBeDefined()
    expect(styleMark!.attrs.fontAscii).toBe('Arial')
    expect(styleMark!.attrs.sizeHalfPoints).toBe(24)
    expect(editor.can().undo()).toBe(true)
  })

  it('resets undo history when a non-regenerable docProtected block is deleted before save, but keeps history when untouched', async () => {
    const bodyXml =
      '<w:p><w:r><w:t>Keep me</w:t></w:r></w:p>' +
      '<w:p><m:oMathPara><m:oMath><m:r><m:t>x+y</m:t></m:r></m:oMath></m:oMathPara></w:p>'
    const untouched = await createDocFixture(bodyXml)
    untouched.editor.commands.insertContentAt(0, {
      type: 'docParagraph',
      content: [{ type: 'text', text: 'Above protected' }],
    })
    expect(await save(untouched.ctx, false, false)).toBe(true)
    // Protected block was NOT deleted: undo stays alive
    expect(untouched.editor.can().undo()).toBe(true)

    const deleted = await createDocFixture(bodyXml)
    let protectedFrom = -1
    let protectedTo = -1
    deleted.editor.state.doc.forEach((node, offset) => {
      if (node.type.name === 'docProtected') {
        protectedFrom = offset
        protectedTo = offset + node.nodeSize
      }
    })
    expect(protectedFrom).toBeGreaterThan(-1)
    deleted.editor.view.dispatch(deleted.editor.state.tr.delete(protectedFrom, protectedTo))
    expect(deleted.editor.can().undo()).toBe(true)

    expect(await save(deleted.ctx, false, false)).toBe(true)
    // Non-regenerable protected block was deleted and pruned on disk: history resets for safety
    expect(deleted.editor.can().undo()).toBe(false)
  })

  it('planAnchorRebase patches block attributes and falls back (returns null) on a content, mark or childCount mismatch', () => {
    const editorA = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          {
            type: 'docParagraph',
            attrs: { docxIndex: null, docxEpoch: null, align: 'left' },
            content: [{ type: 'text', text: 'Hello' }],
          },
        ],
      },
    })
    editors.push(editorA)
    const docOf = (attrs: Record<string, unknown>, content: unknown[]) =>
      editorA.schema.nodeFromJSON({
        type: 'doc',
        content: [
          { type: 'docParagraph', attrs: { docxIndex: 0, docxEpoch: 1, ...attrs }, content },
        ],
      })

    expect(
      planAnchorRebase(
        editorA.state.doc,
        docOf({ align: 'left' }, [{ type: 'text', text: 'Hello' }]),
      ),
    ).toEqual([{ pos: 0, attrs: { docxIndex: 0, docxEpoch: 1 } }])

    expect(
      planAnchorRebase(
        editorA.state.doc,
        docOf({ align: 'center' }, [{ type: 'text', text: 'Hello' }]),
      ),
    ).toEqual([{ pos: 0, attrs: { docxIndex: 0, docxEpoch: 1, align: 'center' } }])

    // other marks on the same text: the history could not take them back off
    expect(
      planAnchorRebase(
        editorA.state.doc,
        docOf({ align: 'left' }, [
          { type: 'text', text: 'Hel', marks: [{ type: 'bold' }] },
          { type: 'text', text: 'lo' },
        ]),
      ),
    ).toBeNull()

    // the run properties the file holds are the only difference: the live marks stay
    const fileProps = docOf({ align: 'left' }, [
      {
        type: 'text',
        text: 'Hello',
        marks: [
          { type: 'docTextStyle', attrs: { rawRPr: '<w:rPr><w:lang w:val="en-US"/></w:rPr>' } },
        ],
      },
    ])
    expect(planAnchorRebase(editorA.state.doc, fileProps)).toEqual([
      { pos: 0, attrs: { docxIndex: 0, docxEpoch: 1 } },
    ])

    expect(
      planAnchorRebase(
        editorA.state.doc,
        docOf({ align: 'left' }, [{ type: 'text', text: 'Hello!' }]),
      ),
    ).toBeNull()
    expect(
      planAnchorRebase(
        editorA.state.doc,
        docOf({ align: 'left' }, [{ type: 'text', text: 'Jello' }]),
      ),
    ).toBeNull()
  })

  const RICH_RPR =
    '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="24"/><w:lang w:val="en-US"/></w:rPr>'
  const firstRunRPr = async (path: string, text: string) => {
    const zip = await JSZip.loadAsync(await readFile(path))
    const xml = await zip.file('word/document.xml')!.async('string')
    const run = new RegExp(
      `<w:r>(<w:rPr>(?:(?!</w:rPr>).)*</w:rPr>)?<w:t(?: [^>]*)?>${text}</w:t>`,
    ).exec(xml)
    return run ? (run[1] ?? '') : null
  }

  it.each([
    ['a run with no properties of its own', '', false],
    ['a run with no properties of its own, autosaved', '', true],
    ['a run that has font, size and language', RICH_RPR, false],
  ])('Undo takes back Bold applied before a save: %s', async (_name, rPr, auto) => {
    const { editor, ctx, path, state } = await createDocFixture(
      `<w:p><w:r>${rPr}<w:t>alpha bravo</w:t></w:r></w:p><w:p><w:r><w:t>second</w:t></w:r></w:p>`,
    )
    const isBold = () => {
      let bold = false
      editor.state.doc.nodesBetween(7, 12, (node) => {
        if (node.isText && node.marks.some((mark) => mark.type.name === 'bold')) bold = true
      })
      return bold
    }
    editor.chain().setTextSelection({ from: 7, to: 12 }).toggleMark('bold').run()
    expect(isBold()).toBe(true)
    state.dirtyRef.current = true

    expect(await save(ctx, false, auto)).toBe(true)
    expect(await firstRunRPr(path, 'bravo')).toContain('<w:b/>')
    expect(isBold()).toBe(true)
    expect(editor.state.selection.from).toBe(7)
    expect(editor.state.selection.to).toBe(12)
    expect(editor.can().undo()).toBe(true)

    editor.commands.undo()
    expect(isBold()).toBe(false)
    expect(paragraphTexts(editor)).toEqual(['alpha bravo', 'second'])
    state.dirtyRef.current = true
    expect(await save(ctx, false, auto)).toBe(true)
    // one run again, with the properties it had before Bold
    expect(await firstRunRPr(path, 'alpha bravo')).toBe(rPr)

    editor.commands.redo()
    expect(isBold()).toBe(true)
    state.dirtyRef.current = true
    expect(await save(ctx, false, auto)).toBe(true)
    expect(await firstRunRPr(path, 'bravo')).toContain('<w:b/>')
  })

  it.each([
    ['a run with no properties of its own', ''],
    ['a run that has font, size and language', RICH_RPR],
  ])('Undo takes back a font size applied before a save: %s', async (_name, rPr) => {
    const { editor, ctx, path, state } = await createDocFixture(
      `<w:p><w:r>${rPr}<w:t>alpha bravo</w:t></w:r></w:p>`,
    )
    const sizeAt = (pos: number) =>
      editor.state.doc
        .resolve(pos)
        .marks()
        .find((mark) => mark.type.name === 'docTextStyle')?.attrs.sizeHalfPoints ?? null
    const before = sizeAt(9)
    editor
      .chain()
      .setTextSelection({ from: 7, to: 12 })
      .setMark('docTextStyle', { sizeHalfPoints: 40 })
      .run()
    expect(sizeAt(9)).toBe(40)
    state.dirtyRef.current = true
    expect(await save(ctx, false, false)).toBe(true)
    expect(await firstRunRPr(path, 'bravo')).toContain('<w:sz w:val="40"/>')

    expect(editor.can().undo()).toBe(true)
    editor.commands.undo()
    expect(sizeAt(9)).toBe(before)
    state.dirtyRef.current = true
    expect(await save(ctx, false, false)).toBe(true)
    expect(await firstRunRPr(path, 'alpha bravo')).toBe(rPr)
  })

  it('Save -> Undo -> Save remaps restored docProtected anchor instead of dropping it', async () => {
    const bodyXml =
      '<w:p><w:r><w:t>Keep me</w:t></w:r></w:p>' +
      '<w:p><m:oMathPara><m:oMath><m:r><m:t>x+y</m:t></m:r></m:oMath></m:oMathPara></w:p>'
    const { editor, ctx, path, state } = await createDocFixture(bodyXml)
    const epoch0 = anchorEpochOf(state.doc.parsed.blocks)
    expect(epoch0).toBeNull()

    // Locate docProtected (initially at child 1, docxIndex=1, docxEpoch=epoch0)
    let protectedPos = -1
    let protectedNode = editor.state.doc.child(1)
    editor.state.doc.forEach((node, offset) => {
      if (node.type.name === 'docProtected') {
        protectedPos = offset
        protectedNode = node
      }
    })
    expect(protectedPos).toBeGreaterThan(-1)

    // Undoable setNodeMarkup on docProtected snapshots pre-save { docxIndex: 1, docxEpoch: null } in history.
    editor.view.dispatch(
      closeHistory(
        editor.state.tr.setNodeMarkup(protectedPos, undefined, {
          ...protectedNode.attrs,
          aiChanged: true,
        }),
      ),
    )
    // Also insert a paragraph at top so Save #1 shifts docProtected's docxIndex from 1 to 2.
    editor.commands.insertContentAt(0, {
      type: 'docParagraph',
      content: [{ type: 'text', text: 'Inserted above' }],
    })
    editor.view.dispatch(closeHistory(editor.state.tr))

    expect(await save(ctx, false, false)).toBe(true)
    const epochAfterSave1 = anchorEpochOf(state.doc.parsed.blocks)!
    expect(typeof epochAfterSave1).toBe('number')
    expect(editor.state.doc.child(2).type.name).toBe('docProtected')
    expect(editor.state.doc.child(2).attrs).toMatchObject({
      docxIndex: 2,
      docxEpoch: epochAfterSave1,
    })

    // Undo restores the pre-save docProtected snapshot carrying { docxIndex: 1, docxEpoch: null }.
    // AnchorRebaseExtension must immediately remap it in the live doc to { docxIndex: 2, docxEpoch: epochAfterSave1 }.
    expect(editor.commands.undo()).toBe(true)
    expect(editor.commands.undo()).toBe(true)
    expect(editor.state.doc.childCount).toBe(2)
    expect(editor.state.doc.child(1).type.name).toBe('docProtected')
    expect(editor.state.doc.child(1).attrs).toMatchObject({
      docxIndex: 2,
      docxEpoch: epochAfterSave1,
    })
    expect(Boolean(editor.state.doc.child(1).attrs.aiChanged)).toBe(false)

    // Save #2 must NOT drop docProtected even though disk index shifted on Save #1 and Undo restored epoch 1.
    expect(await save(ctx, false, false)).toBe(true)
    const zip = await JSZip.loadAsync(await readFile(path))
    const xml = await zip.file('word/document.xml')!.async('string')
    expect(xml).toContain('oMathPara')
    const reparsed = await parseDocx(await readFile(path))
    expect(reparsed.blocks.some((b) => !b.hidden && b.type === 'passthrough')).toBe(true)
  })

  it('clears stale docxIndex immediately on Undo of trailing block deletion', async () => {
    const bodyXml =
      '<w:p><w:r><w:t>First</w:t></w:r></w:p>' + '<w:p><w:r><w:t>Trailing</w:t></w:r></w:p>'
    const { editor, ctx, readTextsOnDisk } = await createDocFixture(bodyXml)

    const secondFrom = editor.state.doc.child(0).nodeSize
    const secondTo = secondFrom + editor.state.doc.child(1).nodeSize
    editor.view.dispatch(editor.state.tr.delete(secondFrom, secondTo))
    expect(paragraphTexts(editor)).toEqual(['First'])

    // Save #1 shrinks visible blocks from 2 to 1 and must record a transition dropping old index 1.
    expect(await save(ctx, false, false)).toBe(true)
    expect(await readTextsOnDisk()).toEqual(['First'])

    // Undo restores Trailing; its old docxIndex=1 must be cleared immediately in the live doc.
    expect(editor.commands.undo()).toBe(true)
    expect(paragraphTexts(editor)).toEqual(['First', 'Trailing'])
    expect(editor.state.doc.child(1).attrs).toMatchObject({
      docxIndex: null,
      docxEpoch: null,
    })

    expect(await save(ctx, false, false)).toBe(true)
    expect(await readTextsOnDisk()).toEqual(['First', 'Trailing'])
  })

  it('chains epochs across multiple saves and preserves rawPPr and docTable originalXml on Undo', async () => {
    const bodyXml =
      '<w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:t>KeptPara</w:t></w:r></w:p>' +
      '<w:tbl>' +
      '<w:tblPr><w:tblW w:w="4500" w:type="dxa"/><w:jc w:val="right"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="4500"/></w:tblGrid>' +
      '<w:tr><w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>CellA</w:t></w:r></w:p></w:tc></w:tr>' +
      '</w:tbl>'
    const { editor, ctx, path, state } = await createDocFixture(bodyXml)
    expect(anchorEpochOf(state.doc.parsed.blocks)).toBeNull()

    // Pre-Save #1 edits: replace table attrs (whole-node snapshot has epoch null + originalStructure/Formatting)
    // and insert a paragraph above KeptPara.
    const tblPos = editor.state.doc.child(0).nodeSize
    const tblNode = editor.state.doc.child(1)
    editor.view.dispatch(
      closeHistory(
        editor.state.tr.setNodeMarkup(tblPos, undefined, {
          ...tblNode.attrs,
          tblAlign: 'center',
        }),
      ),
    )
    editor.commands.insertContentAt(0, {
      type: 'docParagraph',
      content: [{ type: 'text', text: 'Intro 1' }],
    })
    editor.view.dispatch(closeHistory(editor.state.tr))
    expect(await save(ctx, false, false)).toBe(true)
    const epoch1 = anchorEpochOf(state.doc.parsed.blocks)!
    expect(typeof epoch1).toBe('number')

    // Save #2: insert another paragraph above Intro 1 -> epoch1 -> epoch2 (KeptPara at 2, Table at 3)
    editor.commands.insertContentAt(0, {
      type: 'docParagraph',
      content: [{ type: 'text', text: 'Intro 2' }],
    })
    editor.view.dispatch(closeHistory(editor.state.tr))
    expect(await save(ctx, false, false)).toBe(true)
    const epoch2 = anchorEpochOf(state.doc.parsed.blocks)!
    expect(epoch2).toBeGreaterThan(epoch1)
    expect(anchorRebaseKey.getState(editor.state)?.currentEpoch).toBe(epoch2)

    // Undo back across BOTH saves (Intro 2 -> Intro 1 -> table tblAlign change):
    // Table snapshot from epoch0 must resolve through epoch0 -> epoch1 -> epoch2 to docxIndex=3, docxEpoch=epoch2
    // and adopt disk's formatting signature at epoch2 so Save #3 detects the undone tblAlign and regenerates!
    expect(editor.commands.undo()).toBe(true)
    expect(editor.commands.undo()).toBe(true)
    expect(editor.commands.undo()).toBe(true)

    expect(editor.state.doc.child(0).attrs).toMatchObject({ docxIndex: 2, docxEpoch: epoch2 })
    expect(editor.state.doc.child(1).type.name).toBe('docTable')
    expect(editor.state.doc.child(1).attrs).toMatchObject({
      docxIndex: 3,
      docxEpoch: epoch2,
    })
    expect(editor.state.doc.child(1).attrs.originalStructure).toEqual(expect.any(String))
    expect(editor.state.doc.child(1).attrs.originalFormatting).toEqual(expect.any(String))
    expect(editor.state.doc.child(1).attrs.tblAlign).toBe('right')

    // Save #3: KeptPara preserves rawPPr <w:keepNext/> and docTable writes undone tblAlign + keeps originalXml
    expect(await save(ctx, false, false)).toBe(true)
    const zip = await JSZip.loadAsync(await readFile(path))
    const xml = await zip.file('word/document.xml')!.async('string')
    expect(xml).toContain('keepNext')
    expect(xml).toContain('CellA')
    expect(xml).toContain('<w:jc w:val="right"/>')
    expect(xml).not.toContain('<w:jc w:val="center"/>')
  })

  it('propagates docxEpoch in inheritFrom, inheritTable, and pictureIntoLine', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          {
            type: 'docParagraph',
            attrs: { docxIndex: 4, docxEpoch: 7, align: 'left' },
            content: [{ type: 'text', text: 'Old' }],
          },
          {
            type: 'docTable',
            attrs: { docxIndex: 5, docxEpoch: 7 },
            content: [
              {
                type: 'docTableRow',
                content: [
                  {
                    type: 'docTableCell',
                    content: [{ type: 'docParagraph', content: [{ type: 'text', text: 'A' }] }],
                  },
                ],
              },
            ],
          },
          {
            type: 'docProtected',
            attrs: {
              blockType: 'image',
              docxIndex: 6,
              docxEpoch: 7,
              imageDataUrl:
                'data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7',
              imageWidthPx: 100,
              imageHeightPx: 100,
              imageDrawingRun: { xml: '<w:drawing/>', rawRPr: '' },
              widthEmu: 9525,
              heightEmu: 9525,
            },
          },
        ],
      },
    })
    editors.push(editor)

    const oldPara = editor.state.doc.child(0)
    const freshJson: PmNode = {
      type: 'docParagraph',
      attrs: { docxIndex: null, styleId: null },
      content: [{ type: 'text', text: 'New' }],
    }
    expect(inheritFrom(oldPara, freshJson, { anchor: true, first: true }).attrs).toMatchObject({
      docxIndex: 4,
      docxEpoch: 7,
    })
    const noAnchorPara = inheritFrom(oldPara, freshJson, { anchor: false, first: false })
    expect(noAnchorPara.attrs?.docxIndex ?? null).toBeNull()
    expect(noAnchorPara.attrs?.docxEpoch ?? null).toBeNull()

    const oldTable = editor.state.doc.child(1)
    const nextTable: PmNode = {
      type: 'docTable',
      attrs: { docxIndex: null },
      content: [
        {
          type: 'docTableRow',
          content: [
            {
              type: 'docTableCell',
              content: [{ type: 'docParagraph', content: [{ type: 'text', text: 'B' }] }],
            },
          ],
        },
      ],
    }
    expect(inheritTableFormatting(oldTable, nextTable, { anchor: true }).attrs).toMatchObject({
      docxIndex: 5,
      docxEpoch: 7,
    })
    expect(inheritTableFormatting(oldTable, nextTable, { anchor: false }).attrs).toMatchObject({
      docxIndex: null,
      docxEpoch: null,
    })

    const picPos = oldPara.nodeSize + oldTable.nodeSize
    const picNode = editor.state.doc.child(2)
    const tr = pictureIntoLine(editor.view, picPos, picNode, 1)
    expect(tr.doc.child(2).attrs).toMatchObject({
      docxIndex: 6,
      docxEpoch: 7,
    })
  })

  it('rebases a 1000-block document with a single BatchTopLevelAttrStep and keeps Undo/Redo working', async () => {
    const paragraphs = Array.from(
      { length: 1000 },
      (_, i) => `<w:p><w:r><w:t>P${i}</w:t></w:r></w:p>`,
    ).join('')
    const { editor, ctx, state } = await createDocFixture(paragraphs)
    expect(anchorEpochOf(state.doc.parsed.blocks)).toBeNull()

    const stepsObserved: unknown[][] = []
    editor.on('transaction', ({ transaction }) => {
      if (transaction.steps.some((s) => s instanceof BatchTopLevelAttrStep)) {
        stepsObserved.push([...transaction.steps])
      }
    })

    // Insert a new block at top so all 1,000 existing paragraphs shift docxIndex + 1 and bump docxEpoch.
    editor.commands.insertContentAt(0, {
      type: 'docParagraph',
      content: [{ type: 'text', text: 'Top inserted' }],
    })
    expect(await save(ctx, false, false)).toBe(true)
    const epochAfter = anchorEpochOf(state.doc.parsed.blocks)!
    expect(typeof epochAfter).toBe('number')

    expect(stepsObserved).toHaveLength(1)
    expect(stepsObserved[0]).toHaveLength(1)
    expect(stepsObserved[0]![0]).toBeInstanceOf(BatchTopLevelAttrStep)
    expect((stepsObserved[0]![0] as BatchTopLevelAttrStep).patches).toHaveLength(1001)
    expect(editor.state.doc.child(1000).attrs).toMatchObject({
      docxIndex: 1000,
      docxEpoch: epochAfter,
    })

    expect(editor.can().undo()).toBe(true)
    expect(editor.commands.undo()).toBe(true)
    expect(editor.state.doc.childCount).toBe(1000)
    expect(editor.commands.redo()).toBe(true)
    expect(editor.state.doc.childCount).toBe(1001)
  })

  it('Blocking A: real Enter split binds first half in buildRebaseIndexMap so Undo across alignment+split+Save preserves original rawPPr', async () => {
    const bodyXml =
      '<w:p><w:pPr><w:jc w:val="right"/><w:keepNext/></w:pPr><w:r><w:t>HelloWorld</w:t></w:r></w:p>'
    const { editor, ctx, path, state } = await createDocFixture(bodyXml)

    // Edit 1: change alignment from right -> left
    const first = editor.state.doc.child(0)
    editor.view.dispatch(
      closeHistory(
        editor.state.tr.setNodeMarkup(0, undefined, {
          ...first.attrs,
          align: 'left',
        }),
      ),
    )

    // Edit 2: real Enter split mid-paragraph (Hello|World); both halves share docxIndex=0
    editor.chain().setTextSelection(6).splitBlock().run()
    editor.view.dispatch(closeHistory(editor.state.tr))
    expect(paragraphTexts(editor)).toEqual(['Hello', 'World'])

    // Edit 3: type into the second half so Save #1 writes [Hello (0), World! (1)]
    const secondEnd = editor.state.doc.child(0).nodeSize + editor.state.doc.child(1).nodeSize - 1
    editor.view.dispatch(closeHistory(editor.state.tr.insertText('!', secondEnd)))
    expect(paragraphTexts(editor)).toEqual(['Hello', 'World!'])

    expect(await save(ctx, false, false)).toBe(true)
    const epoch1 = anchorEpochOf(state.doc.parsed.blocks)!
    expect(typeof epoch1).toBe('number')

    // Undo back past typing, splitBlock, and alignment change -> back to single paragraph "HelloWorld"
    expect(editor.commands.undo()).toBe(true)
    expect(editor.commands.undo()).toBe(true)
    expect(editor.commands.undo()).toBe(true)
    expect(editor.state.doc.childCount).toBe(1)
    expect(paragraphTexts(editor)).toEqual(['HelloWorld'])
    // First half owns original index 0 (not second half's index 1)
    expect(editor.state.doc.child(0).attrs).toMatchObject({
      docxIndex: 0,
      docxEpoch: epoch1,
      align: 'right',
    })

    // Save #2 must preserve original rawPPr (<w:keepNext/> and <w:jc w:val="right"/>)
    expect(await save(ctx, false, false)).toBe(true)
    const zip = await JSZip.loadAsync(await readFile(path))
    const xml = await zip.file('word/document.xml')!.async('string')
    expect(xml).toContain('keepNext')
    expect(xml).toContain('w:val="right"')
    expect(xml).not.toContain('w:val="left"')
  })

  it('Blocking B1: post-shifting-save Enter split on docHeading with _Toc bookmark keeps duplicate anchor on Undo so _Toc is not duplicated on Save', async () => {
    const bodyXml =
      '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>' +
      '<w:bookmarkStart w:id="0" w:name="_Toc12345"/>' +
      '<w:r><w:t>ChapterOne</w:t></w:r>' +
      '<w:bookmarkEnd w:id="0"/></w:p>'
    const { editor, ctx, path, state } = await createDocFixture(bodyXml)

    // Shifting Save #1: insert paragraph at top so Heading shifts from index 0 -> 1 in epoch1
    editor.commands.insertContentAt(0, {
      type: 'docParagraph',
      content: [{ type: 'text', text: 'Preface' }],
    })
    expect(await save(ctx, false, false)).toBe(true)
    const epoch1 = anchorEpochOf(state.doc.parsed.blocks)!
    expect(typeof epoch1).toBe('number')
    expect(editor.state.doc.child(1).type.name).toBe('docHeading')
    expect(editor.state.doc.child(1).attrs).toMatchObject({
      docxIndex: 1,
      docxEpoch: epoch1,
    })

    // Split heading mid-text ("Chapter|One"): both halves carry { docxIndex: 1, docxEpoch: epoch1, hiddenBookmarks: ['_Toc12345'] }
    const headingStart = editor.state.doc.child(0).nodeSize + 1
    editor
      .chain()
      .setTextSelection(headingStart + 7)
      .splitBlock()
      .run()
    editor.view.dispatch(closeHistory(editor.state.tr))
    expect(editor.state.doc.childCount).toBe(3)

    // Edit second half and undo once so same-epoch duplicate is restored via history$
    const secondHalfStart =
      editor.state.doc.child(0).nodeSize + editor.state.doc.child(1).nodeSize + 1
    editor.view.dispatch(closeHistory(editor.state.tr.insertText('!', secondHalfStart)))
    expect(editor.commands.undo()).toBe(true)

    expect(editor.state.doc.child(1).attrs).toMatchObject({ docxIndex: 1, docxEpoch: epoch1 })
    expect(editor.state.doc.child(2).attrs).toMatchObject({ docxIndex: 1, docxEpoch: epoch1 })

    // Save #2 must strip _Toc12345 from the second half instead of emitting a duplicate bookmark
    expect(await save(ctx, false, false)).toBe(true)
    const zip = await JSZip.loadAsync(await readFile(path))
    const xml = await zip.file('word/document.xml')!.async('string')
    const tocMatches = xml.match(/w:name="_Toc12345"/g) ?? []
    expect(tocMatches).toHaveLength(1)
  })

  it('Blocking B2: remapped collision on split docHeading preserves duplicate anchor so _Toc bookmark is not duplicated on Save', async () => {
    const bodyXml =
      '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>' +
      '<w:bookmarkStart w:id="0" w:name="_Toc12345"/>' +
      '<w:r><w:t>ChapterOne</w:t></w:r>' +
      '<w:bookmarkEnd w:id="0"/></w:p>'
    const { editor, ctx, path, state } = await createDocFixture(bodyXml)

    // Split heading BEFORE Save #1: both halves have { docxIndex: 0, docxEpoch: null }
    editor.chain().setTextSelection(8).splitBlock().run()
    editor.view.dispatch(closeHistory(editor.state.tr))
    const secondPos = editor.state.doc.child(0).nodeSize
    const secondNode = editor.state.doc.child(1)
    editor.view.dispatch(
      closeHistory(
        editor.state.tr.setNodeMarkup(secondPos, undefined, {
          ...secondNode.attrs,
          align: 'center',
        }),
      ),
    )

    // Save #1 gives 1st half (0, epoch1) and 2nd half (1, epoch1)
    expect(await save(ctx, false, false)).toBe(true)
    const epoch1 = anchorEpochOf(state.doc.parsed.blocks)!
    expect(typeof epoch1).toBe('number')

    // Undo 2nd half attr edit: restores snapshot carrying { docxIndex: 0, docxEpoch: null },
    // which resolves to 0 and collides with 1st half's (0, epoch1). Must keep (0, epoch1)!
    expect(editor.commands.undo()).toBe(true)
    expect(editor.state.doc.child(0).attrs).toMatchObject({ docxIndex: 0, docxEpoch: epoch1 })
    expect(editor.state.doc.child(1).attrs).toMatchObject({ docxIndex: 0, docxEpoch: epoch1 })

    expect(await save(ctx, false, false)).toBe(true)
    const zip = await JSZip.loadAsync(await readFile(path))
    const xml = await zip.file('word/document.xml')!.async('string')
    const tocMatches = xml.match(/w:name="_Toc12345"/g) ?? []
    expect(tocMatches).toHaveLength(1)
  })

  it('Blocking B3: duplicated docProtected keeps docxIndex on same-epoch undo and remapped collision instead of being dropped on Save', async () => {
    const bodyXml =
      '<w:p><w:r><w:t>Intro</w:t></w:r></w:p>' +
      '<w:p><m:oMathPara><m:oMath><m:r><m:t>x+y</m:t></m:r></m:oMath></m:oMathPara></w:p>'

    // Case 1: same-epoch duplicate after a shifting save
    const sameEpoch = await createDocFixture(bodyXml)
    sameEpoch.editor.commands.insertContentAt(0, {
      type: 'docParagraph',
      content: [{ type: 'text', text: 'Shifter' }],
    })
    expect(await save(sameEpoch.ctx, false, false)).toBe(true)
    const epoch1 = anchorEpochOf(sameEpoch.state.doc.parsed.blocks)!
    expect(typeof epoch1).toBe('number')

    const protectedNode = sameEpoch.editor.state.doc.child(2)
    sameEpoch.editor.view.dispatch(
      sameEpoch.editor.state.tr.insert(sameEpoch.editor.state.doc.content.size, protectedNode),
    )
    sameEpoch.editor.view.dispatch(closeHistory(sameEpoch.editor.state.tr))
    sameEpoch.editor.view.dispatch(
      sameEpoch.editor.state.tr.insert(
        sameEpoch.editor.state.doc.content.size,
        sameEpoch.editor.schema.nodes.docParagraph.create(null, [
          sameEpoch.editor.schema.text('Temp'),
        ]),
      ),
    )
    sameEpoch.editor.view.dispatch(closeHistory(sameEpoch.editor.state.tr))

    // Undo Temp -> both docProtected nodes share { docxIndex: 2, docxEpoch: epoch1 }
    expect(sameEpoch.editor.commands.undo()).toBe(true)
    expect(sameEpoch.editor.state.doc.child(2).attrs).toMatchObject({
      docxIndex: 2,
      docxEpoch: epoch1,
    })
    expect(sameEpoch.editor.state.doc.child(3).attrs).toMatchObject({
      docxIndex: 2,
      docxEpoch: epoch1,
    })
    expect(await save(sameEpoch.ctx, false, false)).toBe(true)
    const zip1 = await JSZip.loadAsync(await readFile(sameEpoch.path))
    const xml1 = await zip1.file('word/document.xml')!.async('string')
    expect(xml1.match(/<m:oMathPara>/g) ?? []).toHaveLength(2)

    // Case 2: remapped collision on Undo across Save
    const collision = await createDocFixture(bodyXml)
    const dupNode0 = collision.editor.state.doc.child(1)
    collision.editor.view.dispatch(
      collision.editor.state.tr.insert(collision.editor.state.doc.content.size, dupNode0),
    )
    collision.editor.view.dispatch(closeHistory(collision.editor.state.tr))
    const dupPos =
      collision.editor.state.doc.child(0).nodeSize + collision.editor.state.doc.child(1).nodeSize
    const dupNode = collision.editor.state.doc.child(2)
    collision.editor.view.dispatch(
      closeHistory(
        collision.editor.state.tr.setNodeMarkup(dupPos, undefined, {
          ...dupNode.attrs,
          aiChanged: true,
        }),
      ),
    )
    expect(await save(collision.ctx, false, false)).toBe(true)
    const collisionEpoch = anchorEpochOf(collision.state.doc.parsed.blocks)!

    // Undo aiChanged -> restores { docxIndex: 1, docxEpoch: null }, colliding with child(1)
    expect(collision.editor.commands.undo()).toBe(true)
    expect(collision.editor.state.doc.child(1).attrs).toMatchObject({
      docxIndex: 1,
      docxEpoch: collisionEpoch,
    })
    expect(collision.editor.state.doc.child(2).attrs).toMatchObject({
      docxIndex: 1,
      docxEpoch: collisionEpoch,
    })
    expect(await save(collision.ctx, false, false)).toBe(true)
    const zip2 = await JSZip.loadAsync(await readFile(collision.path))
    const xml2 = await zip2.file('word/document.xml')!.async('string')
    expect(xml2.match(/<m:oMathPara>/g) ?? []).toHaveLength(2)
  })

  it('AI rollback setContent remaps stale anchors and droppedProtected full reset allocates fresh epoch', async () => {
    // Part A: AI rollback after shifting save remaps stale anchors immediately
    const rollbackCase = await createDocFixture(
      '<w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:t>Anchored</w:t></w:r></w:p>',
    )
    const snapshotBeforeAi = rollbackCase.editor.getJSON()
    rollbackCase.editor.commands.insertContentAt(0, {
      type: 'docParagraph',
      content: [{ type: 'text', text: 'AI added above' }],
    })
    expect(await save(rollbackCase.ctx, false, false)).toBe(true)
    const epochAfterShift = anchorEpochOf(rollbackCase.state.doc.parsed.blocks)!

    // Simulate AiPanel.rollback (setContent without history$)
    rollbackCase.editor
      .chain()
      .setMeta(TABLE_TRAILING_SKIP, true)
      .setMeta(PERM_REGIONS_LOAD, true)
      .setMeta(SECTION_GUARD_PASS, true)
      .setContent(snapshotBeforeAi as never)
      .run()

    expect(rollbackCase.editor.state.doc.child(0).attrs).toMatchObject({
      docxIndex: 1,
      docxEpoch: epochAfterShift,
    })
    expect(await save(rollbackCase.ctx, false, false)).toBe(true)
    const zip = await JSZip.loadAsync(await readFile(rollbackCase.path))
    const xml = await zip.file('word/document.xml')!.async('string')
    expect(xml).toContain('keepNext')

    // Part B: droppedProtected full reset allocates a fresh non-null epoch so AI rollback clears stale index
    const droppedCase = await createDocFixture(
      '<w:p><w:r><w:t>Keep me</w:t></w:r></w:p>' +
        '<w:p><m:oMathPara><m:oMath><m:r><m:t>x+y</m:t></m:r></m:oMath></m:oMathPara></w:p>',
    )
    const snapshotWithProtected = droppedCase.editor.getJSON()
    const delFrom = droppedCase.editor.state.doc.child(0).nodeSize
    const delTo = delFrom + droppedCase.editor.state.doc.child(1).nodeSize
    droppedCase.editor.view.dispatch(droppedCase.editor.state.tr.delete(delFrom, delTo))
    expect(await save(droppedCase.ctx, false, false)).toBe(true)

    const freshEpoch = anchorEpochOf(droppedCase.state.doc.parsed.blocks)
    expect(typeof freshEpoch).toBe('number')
    expect(freshEpoch!).toBeGreaterThan(0)

    droppedCase.editor
      .chain()
      .setMeta(TABLE_TRAILING_SKIP, true)
      .setMeta(PERM_REGIONS_LOAD, true)
      .setMeta(SECTION_GUARD_PASS, true)
      .setContent(snapshotWithProtected as never)
      .run()

    // the paragraph the rewrite kept is found again in the new epoch: the next save reuses
    // its original instead of writing it anew
    expect(droppedCase.editor.state.doc.child(0).attrs).toMatchObject({
      docxIndex: 0,
      docxEpoch: freshEpoch,
    })
    // Protected block was pruned on disk; resurrected snapshot must have its stale anchor cleared
    expect(droppedCase.editor.state.doc.child(1).attrs).toMatchObject({
      docxIndex: null,
      docxEpoch: null,
    })
  })

  it('preserves unchanged docTable signatures across stale-epoch remap so originalXml survives', async () => {
    const bodyXml =
      '<w:tbl>' +
      '<w:tblPr><w:tblW w:w="5000" w:type="dxa"/><w:bidiVisual/></w:tblPr>' +
      '<w:tr><w:tc><w:p><w:r><w:t>CellA</w:t></w:r></w:p></w:tc></w:tr>' +
      '</w:tbl>'
    const { editor, ctx, path, state } = await createDocFixture(bodyXml)
    const snapshot = editor.getJSON()

    // Insert paragraph at top so Save #1 shifts table from index 0 -> 1
    editor.commands.insertContentAt(0, {
      type: 'docParagraph',
      content: [{ type: 'text', text: 'Shifter' }],
    })
    expect(await save(ctx, false, false)).toBe(true)
    const epoch1 = anchorEpochOf(state.doc.parsed.blocks)!

    // Roll back to pre-save snapshot (or undo) carrying stale epoch null & originalStructure/Formatting
    editor
      .chain()
      .setMeta(TABLE_TRAILING_SKIP, true)
      .setMeta(PERM_REGIONS_LOAD, true)
      .setMeta(SECTION_GUARD_PASS, true)
      .setContent(snapshot as never)
      .run()

    const tableAttrs = editor.state.doc.child(0).attrs
    expect(tableAttrs.docxIndex).toBe(1)
    expect(tableAttrs.docxEpoch).toBe(epoch1)
    expect(tableAttrs.originalStructure).toEqual(expect.any(String))
    expect(tableAttrs.originalFormatting).toEqual(expect.any(String))

    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, state.doc.parsed.blocks, epoch1)
    expect(plan.saveBlocks[0]).toEqual({ kind: 'original', docxIndex: 1 })

    expect(await save(ctx, false, false)).toBe(true)
    const zip = await JSZip.loadAsync(await readFile(path))
    const xml = await zip.file('word/document.xml')!.async('string')
    expect(xml).toContain('bidiVisual')
  })
})
