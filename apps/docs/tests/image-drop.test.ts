import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import { setToastEmitter } from '../src/renderer/components/toast-bus'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { imageFileMime } from '../src/renderer/editor/picture-decode'
import {
  imageFilesFromDataTransfer,
  insertImageFilesAt,
  isImageFileDrag,
  nearestTextSelection,
} from '../src/renderer/editor/image-drop'

const PNG_BYTES = Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 0])

function fakeTransfer(files: File[]): DataTransfer {
  return {
    files,
    items: files.map((f) => ({ kind: 'file', type: f.type })),
  } as unknown as DataTransfer
}

/** paragraph, TOC-like atom, paragraph */
function openDoc(): Editor {
  return new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: [
        { type: 'docParagraph', content: [{ type: 'text', text: 'Hello' }] },
        { type: 'docProtected', attrs: { blockType: 'toc', label: 'TOC' } },
        { type: 'docParagraph', content: [{ type: 'text', text: 'World' }] },
      ],
    },
  })
}

describe('image file drops', () => {
  it('takes every image file, typed or named, and leaves other files alone', () => {
    const png = new File([PNG_BYTES], 'a.png', { type: 'image/png' })
    const webp = new File([PNG_BYTES], 'c.webp', { type: 'image/webp' })
    const svg = new File(['<svg/>'], 'd.svg', { type: 'image/svg+xml' })
    const heic = new File([PNG_BYTES], 'e.heic', { type: 'image/heic' })
    const pdf = new File([PNG_BYTES], 'f.pdf', { type: 'application/pdf' })
    const untyped = new File([PNG_BYTES], 'g.GIF', { type: '' })
    const untypedWebp = new File([PNG_BYTES], 'h.WebP', { type: '' })
    const untypedText = new File([PNG_BYTES], 'i.txt', { type: '' })
    expect(
      imageFilesFromDataTransfer(
        fakeTransfer([png, webp, svg, heic, pdf, untyped, untypedWebp, untypedText]),
      ),
    ).toEqual([png, webp, svg, heic, untyped, untypedWebp])
    expect(imageFileMime(untyped)).toBe('image/gif')
    expect(imageFileMime(untypedWebp)).toBe('image/webp')
    expect(imageFileMime({ name: 'logo.svg', type: '' })).toBe('image/svg+xml')
    expect(imageFilesFromDataTransfer(null)).toEqual([])
  })

  it('recognises an image file drag from the item types alone', () => {
    const dt = {
      items: [{ kind: 'file', type: 'image/png' }],
      files: [],
    } as unknown as DataTransfer
    expect(isImageFileDrag(dt)).toBe(true)
    expect(
      isImageFileDrag(fakeTransfer([new File([], 'x.pdf', { type: 'application/pdf' })])),
    ).toBe(false)
    // a file the system has no type for may be a picture: the drop is let through to see its name
    expect(isImageFileDrag(fakeTransfer([new File([], 'x.webp', { type: '' })]))).toBe(true)
    expect(
      isImageFileDrag({
        items: [{ kind: 'string', type: 'image/png' }],
      } as unknown as DataTransfer),
    ).toBe(false)
  })

  it('resolves a drop inside a read-only block to the nearest text position', () => {
    const editor = openDoc()
    const doc = editor.state.doc
    const tocPos = doc.child(0).nodeSize
    const sel = nearestTextSelection(doc, tocPos + 1)
    expect(sel).not.toBeNull()
    expect(sel!.$from.parent.type.name).toBe('docParagraph')
    expect(nearestTextSelection(doc, 99999)?.$from.parent.textContent).toBe('World')
    editor.destroy()
  })

  describe('insertion', () => {
    class FakeImage {
      onload: (() => void) | null = null
      onerror: (() => void) | null = null
      naturalWidth = 120
      naturalHeight = 60
      set src(_v: string) {
        queueMicrotask(() => this.onload?.())
      }
    }
    let savedImage: typeof Image
    beforeEach(() => {
      savedImage = globalThis.Image
      globalThis.Image = FakeImage as unknown as typeof Image
    })
    afterEach(() => {
      globalThis.Image = savedImage
    })

    it('inserts pictures into the line at the drop point and leaves the last one selected', async () => {
      const editor = openDoc()
      const files = [
        new File([PNG_BYTES], 'one.png', { type: 'image/png' }),
        new File([PNG_BYTES], 'two.png', { type: 'image/png' }),
      ]
      const inserted = await insertImageFilesAt(editor, files, 3)
      expect(inserted).toBe(2)
      const names = editor.state.doc.content.content.map((n) =>
        n.type.name === 'docProtected' ? `${n.type.name}:${n.attrs.blockType}` : n.type.name,
      )
      expect(names).toEqual(['docParagraph', 'docProtected:toc', 'docParagraph'])
      const paragraph = editor.state.doc.child(0)
      const inLine: string[] = []
      paragraph.forEach((n) => inLine.push(n.isText ? n.text! : n.type.name))
      expect(inLine).toEqual(['He', 'docInlineImage', 'docInlineImage', 'llo'])
      const image = paragraph.child(1)
      expect(image.attrs.dataUrl).toMatch(/^data:image\/png;base64,/)
      expect(image.attrs.widthPx).toBe(120)
      expect(image.attrs.heightPx).toBe(60)
      const { selection } = editor.state
      expect(selection).toBeInstanceOf(NodeSelection)
      expect(selection.from).toBe(4)
      expect((selection as NodeSelection).node).toBe(paragraph.child(2))
      editor.destroy()
    })

    it('leaves the last picture that went in selected when a later file is none', async () => {
      setToastEmitter(() => {})
      const editor = openDoc()
      const files = [
        new File([PNG_BYTES], 'one.png', { type: 'image/png' }),
        new File([PNG_BYTES], 'x.heic', { type: 'image/heic' }),
      ]
      expect(await insertImageFilesAt(editor, files, 3)).toBe(1)
      setToastEmitter(null)
      const { selection } = editor.state
      expect(selection).toBeInstanceOf(NodeSelection)
      expect((selection as NodeSelection).node).toBe(editor.state.doc.child(0).child(1))
      editor.destroy()
    })

    it('says so when a dropped image is in a format the document cannot hold', async () => {
      const toasts: string[] = []
      setToastEmitter((toast) => toasts.push(toast.kind))
      const editor = openDoc()
      const inserted = await insertImageFilesAt(
        editor,
        [new File([PNG_BYTES], 'x.heic', { type: 'image/heic' })],
        1,
      )
      setToastEmitter(null)
      expect(inserted).toBe(0)
      expect(editor.state.doc.childCount).toBe(3)
      expect(toasts).toEqual(['error'])
      editor.destroy()
    })
  })
})
