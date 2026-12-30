/**
 * A bitmap pasted or an image file dropped into a text box, a header or a
 * footer goes into its text at the caret; the document's own editor leaves
 * both to its paste and drop lanes.
 */
import { Editor, type AnyExtension } from '@tiptap/core'
import { Slice } from '@tiptap/pm/model'
import { NodeSelection, type Plugin } from '@tiptap/pm/state'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { editorExtensions, textboxSubExtensions } from '../src/renderer/editor/extensions'
import { heldPictureInputPlugin } from '../src/renderer/editor/held-picture-input'
import { hfSubExtensions } from '../src/renderer/editor/hf-editor'

const inserted = vi.hoisted(() => ({
  calls: [] as Array<{ editor: unknown; url: string; caret: number }>,
  ok: true,
  put: null as ((editor: unknown) => void) | null,
}))
vi.mock('../src/renderer/components/ribbon-tabs', () => ({
  insertImageFromDataUrl: async (
    editor: { state: { selection: { from: number } } },
    url: string,
  ) => {
    inserted.calls.push({ editor, url, caret: editor.state.selection.from })
    if (inserted.ok && inserted.put) inserted.put(editor)
    return inserted.ok
  },
}))

const PNG = Uint8Array.from(
  atob(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
  ),
  (ch) => ch.charCodeAt(0),
)
const png = (name = 'a.png') => new File([PNG], name, { type: 'image/png' })
const notes = () => new File(['notes'], 'notes.txt', { type: 'text/plain' })

const transfer = (files: File[], strings: Record<string, string> = {}) =>
  ({ files, getData: (type: string) => strings[type] ?? '' }) as unknown as DataTransfer

const editors: Editor[] = []
afterEach(() => {
  for (const editor of editors.splice(0)) editor.destroy()
  inserted.calls.length = 0
  inserted.ok = true
  inserted.put = null
  vi.restoreAllMocks()
})

function open(extensions: AnyExtension[]) {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions,
    content: {
      type: 'doc',
      content: [{ type: 'docParagraph', content: [{ type: 'text', text: 'Some text' }] }],
    },
  })
  editors.push(editor)
  const plugin: Plugin = heldPictureInputPlugin(editor)
  const paste = (data: DataTransfer | null) =>
    plugin.props.handlePaste!.call(
      plugin,
      editor.view,
      { clipboardData: data } as ClipboardEvent,
      Slice.empty,
    )
  const drop = (data: DataTransfer | null, hit: number | null = 3) => {
    vi.spyOn(editor.view, 'posAtCoords').mockReturnValue(
      hit === null ? null : { pos: hit, inside: -1 },
    )
    const event = { dataTransfer: data, clientX: 10, clientY: 10, preventDefault: vi.fn() }
    const taken = plugin.props.handleDrop!.call(
      plugin,
      editor.view,
      event as unknown as DragEvent,
      Slice.empty,
      false,
    )
    return { taken, prevented: event.preventDefault.mock.calls.length > 0 }
  }
  return { editor, paste, drop }
}

/** the reads of the files and the inserts that follow them */
const settled = async (count: number) => {
  await vi.waitFor(() => expect(inserted.calls).toHaveLength(count))
  await new Promise((resolve) => setTimeout(resolve, 0))
}

const HELD: Array<[string, AnyExtension[]]> = [
  ['a text box', textboxSubExtensions],
  ['a header or footer', hfSubExtensions],
]

describe.each(HELD)('a paste into %s', (_, extensions) => {
  it('takes a bitmap that comes with no text, at the caret', async () => {
    const { editor, paste } = open(extensions)
    expect(editor.schema.nodes.docProtected).toBeUndefined()
    editor.commands.setTextSelection(5)
    expect(paste(transfer([png()]))).toBe(true)
    await settled(1)
    expect(inserted.calls[0]).toMatchObject({ editor, caret: 5 })
    expect(inserted.calls[0].url).toMatch(/^data:image\/png;base64,iVBOR/)
  })

  it('takes one picture of several, and blank text does not count as text', async () => {
    const { paste } = open(extensions)
    expect(paste(transfer([png('a.png'), png('b.png')], { 'text/plain': ' \n' }))).toBe(true)
    await settled(1)
  })

  it('leaves text, a file that is no picture, and a picture copied here to the markup', async () => {
    const { editor, paste } = open(extensions)
    expect(paste(transfer([png()], { 'text/plain': 'Words' }))).toBe(false)
    expect(
      paste(transfer([png()], { 'text/html': '<p><img data-inline-image="1" src="x"></p>' })),
    ).toBe(false)
    expect(paste(transfer([notes()]))).toBe(false)
    expect(paste(transfer([]))).toBe(false)
    expect(paste(null)).toBe(false)
    editor.setEditable(false)
    expect(paste(transfer([png()]))).toBe(false)
    await new Promise((resolve) => setTimeout(resolve, 0))
    expect(inserted.calls).toHaveLength(0)
  })
})

describe.each(HELD)('a drop onto %s', (_, extensions) => {
  it('takes every image file, at the place under the pointer', async () => {
    const { editor, drop } = open(extensions)
    editor.commands.setTextSelection(1)
    expect(drop(transfer([png('a.png'), notes(), png('b.png')]), 6)).toEqual({
      taken: true,
      prevented: true,
    })
    expect(editor.state.selection.from).toBe(6)
    await settled(2)
    expect(inserted.calls.map((call) => call.editor)).toEqual([editor, editor])
  })

  it('leaves the last dropped picture selected, as a drop into the document does; a paste leaves the caret', async () => {
    const { editor, drop, paste } = open(extensions)
    inserted.put = () =>
      editor.commands.insertContent({
        type: 'docInlineImage',
        attrs: { dataUrl: 'data:image/png;base64,AA==', widthPx: 10, heightPx: 10 },
      })
    drop(transfer([png('a.png'), png('b.png')]), 3)
    await settled(2)
    expect(editor.state.selection).toBeInstanceOf(NodeSelection)
    expect(editor.state.selection.from).toBe(4)
    editor.commands.setTextSelection(1)
    paste(transfer([png()]))
    await settled(3)
    expect(editor.state.selection.empty).toBe(true)
  })

  it('leaves a drop with no image file, off the text, or on a read-only editor alone', async () => {
    const { editor, drop } = open(extensions)
    const idle = { taken: false, prevented: false }
    expect(drop(transfer([notes()]))).toEqual(idle)
    expect(drop(transfer([]))).toEqual(idle)
    expect(drop(null)).toEqual(idle)
    expect(drop(transfer([png()]), null)).toEqual(idle)
    editor.setEditable(false)
    expect(drop(transfer([png()]))).toEqual(idle)
    await new Promise((resolve) => setTimeout(resolve, 0))
    expect(inserted.calls).toHaveLength(0)
    expect(editor.state.selection.from).toBe(1)
  })
})

describe('what follows a picture put into held text', () => {
  const commits = () => {
    const seen = vi.fn()
    window.addEventListener('ai-docs-commit-tables', seen)
    return { seen, stop: () => window.removeEventListener('ai-docs-commit-tables', seen) }
  }

  it('a text box hands its text to the document at once; a header keeps its own', async () => {
    const { seen, stop } = commits()
    const box = open(textboxSubExtensions)
    expect(box.paste(transfer([png()]))).toBe(true)
    await settled(1)
    expect(seen).toHaveBeenCalledTimes(1)
    const header = open(hfSubExtensions)
    expect(header.drop(transfer([png()])).taken).toBe(true)
    await settled(2)
    expect(seen).toHaveBeenCalledTimes(1)
    stop()
  })

  it('nothing is handed over when no picture went in', async () => {
    const { seen, stop } = commits()
    inserted.ok = false
    const box = open(textboxSubExtensions)
    expect(box.paste(transfer([png()]))).toBe(true)
    await settled(1)
    expect(seen).not.toHaveBeenCalled()
    stop()
  })
})

describe('the editors themselves', () => {
  it('the document editor declines both: its own paste and drop lanes take pictures', async () => {
    const { editor, paste, drop } = open(editorExtensions)
    expect(editor.schema.nodes.docProtected).toBeDefined()
    expect(paste(transfer([png()]))).toBe(false)
    expect(drop(transfer([png()]))).toEqual({ taken: false, prevented: false })
    await new Promise((resolve) => setTimeout(resolve, 0))
    expect(inserted.calls).toHaveLength(0)
    expect(editor.state.selection.from).toBe(1)
  })

  it.each(HELD)('the paste of the editor of %s reaches the plugin', async (_, extensions) => {
    const { editor } = open(extensions)
    const event = { clipboardData: transfer([png()]) } as ClipboardEvent
    expect(editor.view.someProp('handlePaste', (f) => f(editor.view, event, Slice.empty))).toBe(
      true,
    )
    await settled(1)
    expect(inserted.calls[0].editor).toBe(editor)
  })
})
