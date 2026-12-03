import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { Editor } from '@tiptap/core'
import { parseDocx, readSections } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { blocksToPmDoc, pmDocOptions } from '../src/renderer/editor/convert'
import { noteDocumentSwapped, save, type FileActionContext } from '../src/renderer/file-actions'
import { EMPTY_HF_VARIANTS } from '../src/renderer/doc-state'

;(globalThis as { CSS?: unknown }).CSS ??= { escape: (s: string) => s }

const dirs: string[] = []
const editors: Editor[] = []
afterEach(async () => {
  for (const editor of editors.splice(0)) editor.destroy()
  for (const dir of dirs.splice(0)) await rm(dir, { recursive: true, force: true })
})

const first = '<w:p><w:r><w:t>Unchanged first page.</w:t></w:r></w:p>'
const second =
  '<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Unchanged second page.</w:t></w:r></w:p>'

async function fixture(changed: boolean) {
  noteDocumentSwapped()
  const bytes = await buildDocx({ bodyXml: first + second })
  const parsed = await parseDocx(bytes)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-save-viewport-'))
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
  if (changed) {
    // A newly inserted paragraph has no saved docxIndex until the save rebases it.
    editor.commands.insertContentAt(editor.state.doc.content.size, {
      type: 'docParagraph',
      content: [{ type: 'text', text: 'New ending.' }],
    })
  }
  editor.commands.setTextSelection({ from: 2, to: 7 })
  scrollRequests = 0
  const state = {
    editor,
    doc: { parsed, filePath: path, fileName: 'fixture.docx', hash: 'fixture' },
    dirtyRef: { current: changed },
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
        return (update: (prev: typeof state.doc) => typeof state.doc) => {
          target.doc = update(target.doc)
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
  return { editor, ctx, path, bytes, scrollRequests: () => scrollRequests }
}

describe('saving preserves the reading viewport instead of revealing the caret', () => {
  it.each([false, true])(
    'a rewritten document does not request a selection scroll (auto=%s)',
    async (auto) => {
      const view = await fixture(true)
      const before = view.editor.state.doc
      expect(await save(view.ctx, false, auto)).toBe(true)
      expect(view.editor.state.doc).not.toBe(before)
      expect(view.editor.state.selection.anchor).toBe(2)
      expect(view.editor.state.selection.head).toBe(7)
      expect(view.scrollRequests()).toBe(0)
    },
  )

  it('an unchanged manual save also keeps the selection without scrolling', async () => {
    const view = await fixture(false)
    expect(await save(view.ctx, false, false)).toBe(true)
    expect(view.editor.state.selection.anchor).toBe(2)
    expect(view.editor.state.selection.head).toBe(7)
    expect(view.scrollRequests()).toBe(0)
  })

  it('round-trips untouched paragraphs and package parts while saving the new paragraph', async () => {
    const view = await fixture(true)
    expect(await save(view.ctx, false, false)).toBe(true)
    const before = await JSZip.loadAsync(view.bytes)
    const after = await JSZip.loadAsync(await readFile(view.path))
    const body = await after.file('word/document.xml')!.async('string')
    expect(body).toContain(first)
    expect(body).toContain(second)
    expect(body).toContain('New ending.')
    for (const [name, part] of Object.entries(before.files)) {
      if (part.dir || name === 'word/document.xml') continue
      expect(await after.file(name)!.async('uint8array'), name).toEqual(
        await part.async('uint8array'),
      )
    }
  })
})
