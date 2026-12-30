/** A WebP or an SVG goes in wherever a PNG does; a file that is no picture is said so (genoffice#3456, genoffice#3429). */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import type { Node as PmDocNode } from '@tiptap/pm/model'
import {
  insertImageFromDataUrl,
  insertImageViaDialog,
} from '../src/renderer/components/ribbon-tabs'
import { setToastEmitter } from '../src/renderer/components/toast-bus'
import { pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { insertImageFilesAt } from '../src/renderer/editor/image-drop'
import { pickStorablePicture } from '../src/renderer/editor/pick-picture'
import { readClipboardPicture } from '../src/renderer/editor/paste-actions'
import { imageFileMime, imageFileUrl, storablePicture } from '../src/renderer/editor/picture-decode'
import { pictureVectorOf } from '../src/renderer/editor/picture-vectors'
import { PICTURE_FILE_MIME, pictureFileMime } from '../src/shared/picture-files'

const PNG =
  'iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAYAAAD0In+KAAAAEElEQVR42mNkYGD4z8DAwAAABQABAfmB5wAAAABJRU5ErkJggg=='
const PNG_URL = `data:image/png;base64,${PNG}`
const SVG = '<svg xmlns="http://www.w3.org/2000/svg" width="200" height="100"><rect/></svg>'
const SVG_URL = `data:image/svg+xml;base64,${btoa(SVG)}`
const WEBP_URL = `data:image/webp;base64,${btoa('RIFF....WEBP')}`

const env = globalThis as unknown as Record<string, unknown>
const kept = {
  bitmap: env.createImageBitmap,
  offscreen: env.OffscreenCanvas,
  image: env.Image,
  context: HTMLCanvasElement.prototype.getContext,
  toDataURL: HTMLCanvasElement.prototype.toDataURL,
}
const canvases: { width: number; height: number }[] = []

/** jsdom decodes nothing: a browser that reads every picture not marked broken, an SVG at 200 x 100 */
class StandInImage {
  onload: (() => void) | null = null
  onerror: (() => void) | null = null
  naturalWidth = 0
  naturalHeight = 0
  private broken = false
  set src(url: string) {
    this.broken = atob(url.slice(url.indexOf(',') + 1)).startsWith('broken')
    const svg = url.startsWith('data:image/svg+xml')
    this.naturalWidth = svg ? 200 : 2
    this.naturalHeight = svg ? 100 : 1
    queueMicrotask(() => (this.broken ? this.onerror?.() : this.onload?.()))
  }
  async decode() {
    if (this.broken) throw new Error('cannot decode')
  }
}

beforeEach(() => {
  env.Image = StandInImage
  env.createImageBitmap = async (blob: Blob) => {
    if ((await blob.text()).startsWith('broken')) throw new Error('cannot decode')
    return { width: 2, height: 1, close: () => {} }
  }
  env.OffscreenCanvas = class {
    getContext = () => ({ drawImage: () => {} })
    convertToBlob = async () =>
      new Blob([Uint8Array.from(atob(PNG), (ch) => ch.charCodeAt(0)) as BlobPart], {
        type: 'image/png',
      })
  }
  HTMLCanvasElement.prototype.getContext = function (this: HTMLCanvasElement) {
    canvases.push(this)
    return { drawImage: () => {} }
  } as unknown as typeof kept.context
  HTMLCanvasElement.prototype.toDataURL = () => PNG_URL
})

afterEach(() => {
  env.Image = kept.image
  env.createImageBitmap = kept.bitmap
  env.OffscreenCanvas = kept.offscreen
  HTMLCanvasElement.prototype.getContext = kept.context
  HTMLCanvasElement.prototype.toDataURL = kept.toDataURL
  canvases.length = 0
  setToastEmitter(null)
  vi.unstubAllGlobals()
})

function openDoc(): Editor {
  return new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: [{ type: 'docParagraph', content: [{ type: 'text', text: 'Hello' }] }],
    },
  })
}

/** the pictures in the lines of text, in document order */
const pictures = (editor: Editor) => {
  const found: PmDocNode[] = []
  editor.state.doc.descendants((node) => {
    if (node.type.name === 'docInlineImage') found.push(node)
  })
  return found
}

/** the bytes the save writes for the pictures put in this session */
const savedBytes = (editor: Editor) =>
  Object.values(pmDocToSavePlan(editor.getJSON() as PmNode, []).newPictures)

function toasts(): string[] {
  const seen: string[] = []
  setToastEmitter((toast) => seen.push(toast.kind))
  return seen
}

describe('the picture files that can be picked', () => {
  it('names WebP and SVG next to the formats a document holds as they are', () => {
    expect(Object.keys(PICTURE_FILE_MIME)).toEqual(
      expect.arrayContaining(['png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp', 'tif', 'tiff', 'svg']),
    )
  })

  it('reads the format from the extension of a Windows or a POSIX path', () => {
    expect(pictureFileMime('C:\\Users\\me\\Pictures\\photo.WEBP')).toBe('image/webp')
    expect(pictureFileMime('/home/me/logo.v2.svg')).toBe('image/svg+xml')
    expect(pictureFileMime('C:\\Users\\me\\notes.txt')).toBeNull()
    expect(pictureFileMime('constructor')).toBeNull()
    expect(pictureFileMime('a.constructor')).toBeNull()
  })
})

describe('an SVG as a picture', () => {
  it('is the PNG drawn from it at four times its size, with the SVG kept for the page and the save', async () => {
    const picture = await storablePicture(SVG_URL)
    expect(picture).toEqual({
      dataUrl: PNG_URL,
      vectorUrl: SVG_URL,
      shown: { width: 200, height: 100 },
    })
    expect(canvases.map(({ width, height }) => [width, height])).toEqual([[800, 400]])
    expect(pictureVectorOf(PNG)).toBe(btoa(SVG))
  })

  it('is nothing when it cannot be read', async () => {
    expect(await storablePicture(`data:image/svg+xml;base64,${btoa('broken')}`)).toBeNull()
  })
})

describe('inserting a picture', () => {
  it('takes a WebP as the PNG it is drawn again as', async () => {
    const editor = openDoc()
    const seen = toasts()
    expect(await insertImageFromDataUrl(editor, WEBP_URL)).toBe(true)
    const [picture] = pictures(editor)
    expect(picture.attrs.dataUrl).toBe(PNG_URL)
    expect(savedBytes(editor)).toMatchObject([{ base64: PNG, mime: 'image/png' }])
    expect(seen).toEqual([])
    editor.destroy()
  })

  it('takes an SVG at the size it states, drawn from the SVG', async () => {
    const editor = openDoc()
    expect(await insertImageFromDataUrl(editor, SVG_URL)).toBe(true)
    const [picture] = pictures(editor)
    expect(picture.attrs.dataUrl).toBe(PNG_URL)
    expect(picture.attrs.vector).toEqual({ for: PNG_URL, url: SVG_URL })
    expect([picture.attrs.widthPx, picture.attrs.heightPx]).toEqual([200, 100])
    expect(savedBytes(editor)).toEqual([{ base64: PNG, mime: 'image/png', svgBase64: btoa(SVG) }])
    editor.destroy()
  })

  it('takes a WebP and an SVG dropped on the page, typed or not', async () => {
    const editor = openDoc()
    const inserted = await insertImageFilesAt(
      editor,
      [
        new File(['RIFF....WEBP'], 'photo.webp', { type: '' }),
        new File([SVG], 'logo.svg', { type: 'image/svg+xml' }),
      ],
      3,
    )
    expect(inserted).toBe(2)
    expect(pictures(editor).map((picture) => !!picture.attrs.vector)).toEqual([false, true])
    editor.destroy()
  })

  it('says so, and inserts nothing, when the picture cannot be read or is no picture', async () => {
    const editor = openDoc()
    const seen = toasts()
    expect(await insertImageFromDataUrl(editor, `data:image/webp;base64,${btoa('broken')}`)).toBe(
      false,
    )
    expect(await insertImageFromDataUrl(editor, `data:image/heic;base64,${btoa('ftyp')}`)).toBe(
      false,
    )
    expect(await insertImageFromDataUrl(editor, 'data:null;base64,AAAA')).toBe(false)
    expect(pictures(editor)).toEqual([])
    expect(seen).toEqual(['error', 'error', 'error'])
    editor.destroy()
  })
})

describe('a picture file with no type', () => {
  it('is typed by its extension, wherever it comes from', async () => {
    expect(imageFileMime({ type: '', name: 'photo.WEBP' })).toBe('image/webp')
    expect(imageFileMime({ type: 'image/avif', name: 'x.avif' })).toBe('image/avif')
    expect(imageFileMime({ type: 'text/plain', name: 'x.svg' })).toBeNull()
    expect(imageFileMime({ type: '' })).toBeNull()
    expect(await imageFileUrl(new File([SVG], 'logo.svg', { type: '' }))).toBe(SVG_URL)
    expect(await imageFileUrl(new File(['x'], 'notes.txt', { type: '' }))).toBeNull()
  })
})

describe('a picture on the clipboard, for Change Picture', () => {
  afterEach(() =>
    Object.defineProperty(navigator, 'clipboard', { value: undefined, configurable: true }),
  )

  it('an SVG comes with the SVG it is drawn from, as one picked from a file does', async () => {
    Object.defineProperty(navigator, 'clipboard', {
      configurable: true,
      value: {
        read: async () => [
          {
            types: ['image/svg+xml'],
            getType: async () => new Blob([SVG], { type: 'image/svg+xml' }),
          },
        ],
      },
    })
    expect(await readClipboardPicture()).toEqual({
      dataUrl: PNG_URL,
      vectorUrl: SVG_URL,
      shown: { width: 200, height: 100 },
    })
  })
})

describe('a picture picked from a file', () => {
  const pick = (mime: string | null, base64: string, name: string) =>
    vi.stubGlobal('desktop', {
      pickImage: async () => ({
        base64,
        mime,
        name,
        path: `C:\\p\\${name}`,
        url: `file:///C:/p/${name}`,
      }),
    })

  it('comes as bytes the save can write, an SVG with its size and its vector', async () => {
    pick('image/webp', btoa('RIFF....WEBP'), 'photo.webp')
    expect(await pickStorablePicture()).toEqual({
      dataUrl: PNG_URL,
      base64: PNG,
      mime: 'image/png',
      widthPx: 2,
      heightPx: 1,
      name: 'photo.webp',
    })
    pick('image/svg+xml', btoa(SVG), 'logo.svg')
    expect(await pickStorablePicture()).toMatchObject({
      dataUrl: PNG_URL,
      vectorUrl: SVG_URL,
      widthPx: 200,
      heightPx: 100,
    })
  })

  it('is said to be unreadable when the file is no picture, to the caller that asks to be told', async () => {
    const seen = toasts()
    pick(null, btoa('hello'), 'notes.txt')
    expect(await pickStorablePicture()).toBeNull()
    expect(seen).toEqual(['error'])
    const told = vi.fn()
    pick('image/webp', btoa('broken'), 'bad.webp')
    expect(await pickStorablePicture(told)).toBeNull()
    expect(told).toHaveBeenCalledTimes(1)
    expect(seen).toEqual(['error'])
  })

  it('Insert > Picture puts a picked WebP on the page, and reports a file that is no picture before asking anything', async () => {
    const editor = openDoc()
    const seen = toasts()
    const ask = vi.fn(async () => ({ link: false }))
    pick('image/webp', btoa('RIFF....WEBP'), 'photo.webp')
    await insertImageViaDialog(editor, ask)
    expect(pictures(editor)).toHaveLength(1)
    pick(null, btoa('hello'), 'notes.txt')
    await insertImageViaDialog(editor, ask)
    expect(ask).toHaveBeenCalledTimes(1)
    expect(pictures(editor)).toHaveLength(1)
    expect(seen).toEqual(['error'])
    editor.destroy()
  })
})
