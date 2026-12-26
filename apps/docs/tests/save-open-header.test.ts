/**
 * A header or footer edited around a save. The app keeps its text in React state, not in the
 * editor's document: the save has to render what an open header hands over before it reads the
 * state, and an edit that comes while the file is written must outlive the reload after it.
 */
import { createElement, useState } from 'react'
import { flushSync } from 'react-dom'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { Editor } from '@tiptap/core'
import { parseDocx, readSections, type HeaderFooter } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { blocksToPmDoc, pmDocOptions } from '../src/renderer/editor/convert'
import { mountHfEditor } from '../src/renderer/editor/hf-editor'
import { noteDocumentSwapped, save, type FileActionContext } from '../src/renderer/file-actions'
import { EMPTY_HF_VARIANTS } from '../src/renderer/doc-state'
import { editKey } from '../src/renderer/hf-sections'

;(globalThis as { CSS?: unknown }).CSS ??= { escape: (s: string) => s }

const roots: Root[] = []
const editors: Editor[] = []
afterEach(() => {
  for (const root of roots.splice(0)) root.unmount()
  for (const editor of editors.splice(0)) editor.destroy()
  document.body.replaceChildren()
})

/** a document with an empty header and footer, held by a component as the app holds it */
async function openDocument() {
  noteDocumentSwapped()
  const parsed = await parseDocx(
    await buildDocx({ bodyXml: '<w:p><w:r><w:t>Body</w:t></w:r></w:p>' }),
  )
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks, readSections(parsed), pmDocOptions(parsed)),
  })
  editors.push(editor)
  const sections = readSections(parsed)
  const written: Uint8Array[] = []
  let whileWriting = () => {}
  window.desktop = {
    saveDocx: async (_path: string, data: ArrayBuffer) => {
      written.push(new Uint8Array(data))
      whileWriting()
      whileWriting = () => {}
      return { ok: true }
    },
  } as unknown as typeof window.desktop

  const untouched = {
    editor,
    dirtyRef: { current: true },
    saveInFlightRef: { current: false },
    saveIncompleteRef: { current: false },
    inkAnnotations: [],
    sections,
    sectionsDirty: [],
    pgNumDirtySections: [],
    hfVariants: EMPTY_HF_VARIANTS,
    hfVariantsDirty: [],
    hfLinks: {},
    styleUpserts: {},
    pendingNumbering: { newDefs: [], restartNums: [] },
  }
  let ctx!: FileActionContext
  let commit!: (key: string, next: HeaderFooter) => void
  function App() {
    const [doc, setDoc] = useState({ parsed, filePath: '/letter.docx', fileName: 'letter.docx' })
    const [sectionHfEdits, setSectionHfEdits] = useState<Record<string, HeaderFooter>>({})
    commit = (key, next) => setSectionHfEdits((edits) => ({ ...edits, [key]: next }))
    const state = {
      ...untouched,
      doc,
      setDoc,
      sectionHfEdits,
      setSectionHfEdits,
      settleFontSettings: async () => ctx,
    }
    ctx = new Proxy(state, {
      get: (target, prop) => {
        if (prop in target) return Reflect.get(target, prop)
        return /^(set|on|end)[A-Z]/.test(String(prop)) ? () => {} : undefined
      },
    }) as unknown as FileActionContext
    return null
  }
  const root = createRoot(document.createElement('div'))
  roots.push(root)
  flushSync(() => root.render(createElement(App)))

  /** double-click a header or footer and type, without the pause after which it commits by itself */
  const typeInto = (kind: 'header' | 'footer', text: string) => {
    const host = document.body.appendChild(document.createElement('div'))
    const strip = mountHfEditor(host, {
      value: { text: '' },
      pageNo: '1',
      pageTotal: '1',
      spellcheck: false,
      onCommit: (next) => commit(editKey(sections[0].lastBlockIndex, kind, 'default'), next),
      onExit: () => host.remove(),
    })
    strip.editor.commands.insertContent(text)
    return strip
  }
  /** the text of the headers and footers in the file that was written last */
  const saved = async () => {
    const zip = await JSZip.loadAsync(written[written.length - 1])
    const parts = zip.file(/^word\/(header|footer)\d+\.xml$/)
    const texts = await Promise.all(parts.map((part) => part.async('string')))
    return texts.map((xml) => xml.replace(/<[^>]+>/g, '').trim()).filter(Boolean)
  }
  return {
    save: () => save(ctx, false),
    typeInto,
    saved,
    /** what the user does while the next save writes the file */
    whileWriting: (edit: () => void) => {
      whileWriting = () => flushSync(edit)
    },
  }
}

describe('a save while a header or footer is open', () => {
  it.each(['header', 'footer'] as const)('writes what was just typed into the %s', async (kind) => {
    const { save, typeInto, saved } = await openDocument()
    typeInto(kind, 'Report 2026')
    expect(await save()).toBe(true)
    expect(await saved()).toEqual(['Report 2026'])
  })
})

describe('a header edited while a save writes the file', () => {
  it('is kept, and the next save writes it', async () => {
    const { save, typeInto, saved, whileWriting } = await openDocument()
    whileWriting(() => typeInto('header', 'Report 2026').exit())
    expect(await save()).toBe(true)
    expect(await saved()).toEqual([])
    expect(await save()).toBe(true)
    expect(await saved()).toEqual(['Report 2026'])
  })
})
