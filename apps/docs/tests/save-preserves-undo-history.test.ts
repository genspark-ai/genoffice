import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { Editor } from '@tiptap/core'
import { CellSelection } from '@tiptap/pm/tables'
import { parseDocx, readSections } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { blocksToPmDoc, pmDocOptions } from '../src/renderer/editor/convert'
import { planAnchorRebase } from '../src/renderer/editor/anchor-rebase'
import { noteDocumentSwapped, save, type FileActionContext } from '../src/renderer/file-actions'
import { EMPTY_HF_VARIANTS } from '../src/renderer/doc-state'

;(globalThis as { CSS?: unknown }).CSS ??= { escape: (s: string) => s }

const dirs: string[] = []
const editors: Editor[] = []

afterEach(async () => {
  for (const editor of editors.splice(0)) editor.destroy()
  for (const dir of dirs.splice(0)) await rm(dir, { recursive: true, force: true })
})

async function createDocFixture(bodyXml: string) {
  noteDocumentSwapped()
  const bytes = await buildDocx({ bodyXml })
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

  it('prevents stale docxIndex resurrection when undoing a deletion across save and saving again', async () => {
    const alphaXml = '<w:p><w:r><w:t>Alpha</w:t></w:r></w:p>'
    const betaXml = '<w:p><w:r><w:t>Beta</w:t></w:r></w:p>'
    const gammaXml = '<w:p><w:r><w:t>Gamma</w:t></w:r></w:p>'
    const { editor, ctx, readTextsOnDisk, path } = await createDocFixture(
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

    // Undo deletion: Beta returns carrying its old docxIndex=1 / stale epoch=null.
    // Without epoch validation, Beta's stale docxIndex=1 would collide with Gamma's new docxIndex=1!
    expect(editor.commands.undo()).toBe(true)
    expect(paragraphTexts(editor)).toEqual(['Alpha', 'Beta', 'Gamma'])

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

  it('planAnchorRebase falls back (returns null) on content, mark, non-anchor attr, or childCount mismatch', () => {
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

    const rebasedDoc = editorA.schema.nodeFromJSON({
      type: 'doc',
      content: [
        {
          type: 'docParagraph',
          attrs: { docxIndex: 0, docxEpoch: 1, align: 'left' },
          content: [{ type: 'text', text: 'Hello' }],
        },
      ],
    })
    expect(planAnchorRebase(editorA.state.doc, rebasedDoc)).toEqual([
      { pos: 0, key: 'docxIndex', value: 0 },
      { pos: 0, key: 'docxEpoch', value: 1 },
    ])

    // Differ in non-anchor attr (`align`) -> null (fallback to full rewrite)
    const alignMismatch = editorA.schema.nodeFromJSON({
      type: 'doc',
      content: [
        {
          type: 'docParagraph',
          attrs: { docxIndex: 0, docxEpoch: 1, align: 'center' },
          content: [{ type: 'text', text: 'Hello' }],
        },
      ],
    })
    expect(planAnchorRebase(editorA.state.doc, alignMismatch)).toBeNull()

    // Differ in text content -> null
    const textMismatch = editorA.schema.nodeFromJSON({
      type: 'doc',
      content: [
        {
          type: 'docParagraph',
          attrs: { docxIndex: 0, docxEpoch: 1, align: 'left' },
          content: [{ type: 'text', text: 'Hello!' }],
        },
      ],
    })
    expect(planAnchorRebase(editorA.state.doc, textMismatch)).toBeNull()
  })
})
