import { Editor } from '@tiptap/core'
import { afterEach, expect, it, vi } from 'vitest'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { publishImagePageLayout } from '../src/renderer/runtime/image-page-layout'
import { queryDocument } from '../src/renderer/runtime/document-query'

let editor: Editor | undefined

afterEach(() => editor?.destroy())

it('keeps distinct occurrence IDs through attribute and position edits', () => {
  editor = new Editor({ element: document.createElement('div'), extensions: editorExtensions })
  const { schema, tr } = editor.state
  const picture = schema.nodes.docProtected.create({
    blockType: 'image',
    imageDataUrl: 'data:image/png;base64,AAAA',
    imageWidthPx: 100,
    imageHeightPx: 100,
  })
  editor.view.dispatch(tr.replaceWith(0, editor.state.doc.content.size, [picture, picture]))

  const images = (revision: number, documentId = 'doc') =>
    queryDocument(editor!, documentId, revision, { domain: 'images' }).items

  const refreshView = () => {
    editor!.off('transaction', refreshView)
    editor!.view.dispatch(editor!.state.tr.setMeta('addToHistory', false))
  }
  editor.on('transaction', refreshView)
  const initial = images(1)
  const [first, second] = initial.map((item) => item.imageId)
  expect(first).toEqual(expect.any(String))
  expect(second).toEqual(expect.any(String))
  expect(first).not.toBe(second)
  expect(initial[0].imageLayout?.pageRect).toBeNull()

  editor.view.dispatch(
    editor.state.tr
      .setNodeAttribute(0, 'imageWidthPx', 80)
      .insert(0, schema.nodes.docParagraph.create()),
  )
  const edited = images(2)
  expect(edited.map((item) => item.imageId)).toEqual([first, second])
  expect(edited[0].imageLayout?.widthPx).toBe(80)
  expect(edited[0].target).toMatchObject({ revision: 2, range: { from: 2 } })

  const { from, to } = edited[0].target.range
  editor.view.dispatch(editor.state.tr.replaceWith(from, to, picture))
  const replaced = images(3)
  expect(replaced[0].imageId).toEqual(expect.any(String))
  expect(replaced[0].imageId).not.toBe(first)
  expect(replaced[1].imageId).toBe(second)
  expect(images(1, 'different-generation').map((item) => item.imageId)).not.toContain(second)
})

it.each([false, true])('reports the current physical page bounds (cropped: %s)', (cropped) => {
  const wrap = document.createElement('div')
  const page = document.createElement('div')
  wrap.append(page)
  editor = new Editor({
    element: page,
    extensions: editorExtensions,
    editorProps: { attributes: { class: 'doc-page' } },
    content: cropped
      ? {
          type: 'doc',
          content: [
            {
              type: 'docProtected',
              attrs: {
                blockType: 'image',
                imageDataUrl: 'data:image/png;base64,AAAA',
                imageWidthPx: 140,
                imageHeightPx: 90,
                imageCrop: { l: 0.2, t: 0.2, r: 0, b: 0 },
              },
            },
          ],
        }
      : '<p><img src="data:image/png;base64,AAAA" width="140" height="90"></p>',
  })
  const zoom = 0.75
  const readPageWrap = vi
    .spyOn(wrap, 'getBoundingClientRect')
    .mockReturnValue(new DOMRect(100, 200, 600, 900))
  vi.spyOn(editor.view.dom, 'getBoundingClientRect').mockReturnValue(
    new DOMRect(130, 200, 500, 900),
  )
  const image = editor.view.dom.querySelector('img')!
  const displayedImage = cropped ? image.closest<HTMLElement>('.doc-img-crop')! : image
  if (cropped)
    vi.spyOn(image, 'getBoundingClientRect').mockReturnValue(new DOMRect(144, 215, 112, 75))
  vi.spyOn(displayedImage, 'getBoundingClientRect').mockReturnValue(new DOMRect(166, 230, 90, 60))
  publishImagePageLayout(editor, wrap, zoom, { left: 8, width: 660 }, [])
  expect(readPageWrap).not.toHaveBeenCalled()

  const pageRect = (revision: number) =>
    queryDocument(editor!, 'doc', revision, { domain: 'images' }).items[0].imageLayout?.pageRect
  expect(pageRect(1)).toEqual({ pageNumber: 1, leftPx: 40, topPx: 40, widthPx: 120, heightPx: 80 })

  editor.view.dispatch(editor.state.tr.insert(0, editor.schema.nodes.docParagraph.create()))
  expect(pageRect(2)).toBeNull()
})
