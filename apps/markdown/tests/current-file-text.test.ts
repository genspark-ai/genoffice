import { afterAll, describe, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import { buildExtensions } from '../src/renderer/editor/extensions'
import { serializeCurrentDocument } from '../src/renderer/current-file-text'
import {
  parseDocText,
  stripLegacyFencedDivs,
  type DocEnvelope,
} from '../src/renderer/markdown/docText'
import { captureMarkdownSource } from '../src/renderer/markdown/roundtripSerializer'
import { spliceMarkdown, buildSourceMap } from '../src/renderer/markdown/sourceSplice'
import { applySourceText } from '../src/renderer/markdown/sourceView'
import { readSourceText, type SourceTextFormat } from '../src/shared/source-text'

const editors: Editor[] = []
afterAll(() => {
  for (const e of editors) e.destroy()
})

function createEditor(): Editor {
  const editor = new Editor({
    extensions: buildExtensions({
      slashController: {
        onOpen: () => {},
        onUpdate: () => {},
        onKeyDown: () => false,
        onClose: () => {},
      },
      slashItems: () => [],
    }),
    content: '',
  })
  editors.push(editor)
  return editor
}

const DEFAULT_ENVELOPE: DocEnvelope = {
  frontmatter: '',
  body: '',
  eol: '\n',
  trailingNewline: true,
  bom: false,
}

const DEFAULT_FORMAT: SourceTextFormat = {
  bom: false,
  eol: '\n',
  trailingNewline: true,
}

describe('serializeCurrentDocument', () => {
  it('returns null when status is loading or error without flushing pending source', () => {
    const editor = createEditor()
    const flushPendingSource = vi.fn()
    for (const status of ['loading', 'error'] as const) {
      expect(
        serializeCurrentDocument({
          status,
          textMode: 'markdown',
          sourceText: '',
          sourceFormat: DEFAULT_FORMAT,
          editor,
          getEnvelope: () => DEFAULT_ENVELOPE,
          bodyMarkdown: () => 'ignored',
          flushPendingSource,
        }),
      ).toBeNull()
      expect(
        serializeCurrentDocument({
          status,
          textMode: 'json',
          sourceText: '{"a":1}',
          sourceFormat: DEFAULT_FORMAT,
          editor: null,
          getEnvelope: () => DEFAULT_ENVELOPE,
          bodyMarkdown: () => 'ignored',
          flushPendingSource,
        }),
      ).toBeNull()
    }
    expect(flushPendingSource).not.toHaveBeenCalled()
  })

  it('returns formatted source text in plain/json mode even when editor is null or empty', () => {
    const emptyEditor = createEditor()
    const flushPendingSource = vi.fn()
    const bodyMarkdown = vi.fn(() => '')
    const raw = '\uFEFF{\r\n  "ok": true\r\n}'
    const { text, format } = readSourceText(raw)

    expect(
      serializeCurrentDocument({
        status: 'ready',
        textMode: 'json',
        sourceText: text,
        sourceFormat: format,
        editor: null,
        getEnvelope: () => DEFAULT_ENVELOPE,
        bodyMarkdown,
        flushPendingSource,
      }),
    ).toBe(raw)

    const editedText = text.replace('true', 'false')
    expect(
      serializeCurrentDocument({
        status: 'ready',
        textMode: 'plain',
        sourceText: editedText,
        sourceFormat: format,
        editor: emptyEditor,
        getEnvelope: () => DEFAULT_ENVELOPE,
        bodyMarkdown,
        flushPendingSource,
      }),
    ).toBe('\uFEFF{\r\n  "ok": false\r\n}')

    expect(flushPendingSource).not.toHaveBeenCalled()
    expect(bodyMarkdown).not.toHaveBeenCalled()
  })

  it('preserves empty and BOM-only source buffers byte for byte', () => {
    for (const raw of ['', '\uFEFF']) {
      const { text, format } = readSourceText(raw)
      expect(
        serializeCurrentDocument({
          status: 'ready',
          textMode: 'plain',
          sourceText: text,
          sourceFormat: format,
          editor: null,
          getEnvelope: () => DEFAULT_ENVELOPE,
          bodyMarkdown: () => '',
        }),
      ).toBe(raw)
    }
  })

  it('returns null in markdown mode when editor is null', () => {
    expect(
      serializeCurrentDocument({
        status: 'ready',
        textMode: 'markdown',
        sourceText: '',
        sourceFormat: DEFAULT_FORMAT,
        editor: null,
        getEnvelope: () => DEFAULT_ENVELOPE,
        bodyMarkdown: () => '',
      }),
    ).toBeNull()
  })

  it('flushes pending source view edits before reading envelope and editor state', () => {
    const editor = createEditor()
    const initialRaw = '# Initial\n\nBody\n'
    let envelope = parseDocText(initialRaw)
    const initialBody = stripLegacyFencedDivs(envelope.body)
    editor
      .chain()
      .setMeta('addToHistory', false)
      .setContent(initialBody, { contentType: 'markdown' })
      .run()
    let sourceMap = buildSourceMap(editor, editor.state.doc, initialBody)

    const pendingSource =
      '\uFEFF---\r\ntitle: Updated\r\n---\r\n\r\n# Pending Title\r\n\r\nEdited body'
    let pending: string | null = pendingSource
    const flushPendingSource = () => {
      if (pending === null) return
      const text = pending
      pending = null
      const applied = applySourceText(editor, text)
      envelope = applied.envelope
      sourceMap = applied.sourceMap
    }

    const result = serializeCurrentDocument({
      status: 'ready',
      textMode: 'markdown',
      sourceText: '',
      sourceFormat: DEFAULT_FORMAT,
      editor,
      getEnvelope: () => envelope,
      bodyMarkdown: (current) =>
        sourceMap ? spliceMarkdown(current, current.state.doc, sourceMap) : current.getMarkdown(),
      flushPendingSource,
    })

    expect(pending).toBeNull()
    expect(result).toBe(
      '\uFEFF---\r\ntitle: Updated\r\n---\r\n\r\n# Pending Title\r\n\r\nEdited body',
    )
  })

  it('preserves unedited markdown verbatim when originalSource matches', () => {
    const editor = createEditor()
    const raw = 'Title\r\n=====\r\n\r\n* item\r\n'
    const envelope = parseDocText(raw)
    editor
      .chain()
      .setMeta('addToHistory', false)
      .setContent(stripLegacyFencedDivs(envelope.body), { contentType: 'markdown' })
      .run()
    const original = captureMarkdownSource(raw, envelope, editor.state.doc)
    const bodyMarkdown = vi.fn(() => editor.getMarkdown())

    expect(
      serializeCurrentDocument({
        status: 'ready',
        textMode: 'markdown',
        sourceText: '',
        sourceFormat: DEFAULT_FORMAT,
        editor,
        getEnvelope: () => envelope,
        bodyMarkdown,
        getOriginalSource: () => original,
      }),
    ).toBe(raw)
    expect(bodyMarkdown).not.toHaveBeenCalled()
  })
})
