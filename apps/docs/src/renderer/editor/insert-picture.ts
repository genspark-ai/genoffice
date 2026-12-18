import type { Editor } from '@tiptap/core'
import type { ResolvedPos } from '@tiptap/pm/model'

export interface NewPicture {
  dataUrl: string
  base64: string
  mime: string
  widthPx: number
  heightPx: number
  label: string
  altText?: string
}

export function inlinePictureNode(
  picture: Pick<NewPicture, 'dataUrl' | 'widthPx' | 'heightPx' | 'label' | 'altText'>,
  bodyPicture = true,
) {
  return { type: 'docInlineImage', attrs: { ...picture, bodyPicture } }
}

function cellDepthOf($pos: ResolvedPos): number {
  for (let depth = $pos.depth; depth > 0; depth--) {
    const name = $pos.node(depth).type.name
    if (name === 'docTableCell' || name === 'docTableHeader') return depth
  }
  return -1
}

/** usable width of the cell's box, from its live DOM (0 when not rendered) */
function cellContentWidthPx(editor: Editor, cellPos: number): number {
  const dom = editor.view.nodeDOM(cellPos)
  if (!(dom instanceof HTMLElement)) return 0
  const style = getComputedStyle(dom)
  const pad = parseFloat(style.paddingLeft) + parseFloat(style.paddingRight)
  return Math.floor(dom.clientWidth - (Number.isFinite(pad) ? pad : 0))
}

/**
 * Embed a picture in the paragraph at the caret. Inside a cell it is scaled
 * to the cell width.
 */
export function insertPictureAtSelection(editor: Editor, picture: NewPicture): boolean {
  const { $from } = editor.state.selection
  const cellDepth = cellDepthOf($from)
  const cellWidth = cellDepth > 0 ? cellContentWidthPx(editor, $from.before(cellDepth)) : 0
  const scale = cellWidth > 0 ? Math.min(1, cellWidth / picture.widthPx) : 1
  const image = inlinePictureNode(
    {
      dataUrl: picture.dataUrl,
      widthPx: Math.max(1, Math.round(picture.widthPx * scale)),
      heightPx: Math.max(1, Math.round(picture.heightPx * scale)),
      label: picture.label,
      altText: picture.altText,
    },
    cellDepth === -1,
  )
  return editor
    .chain()
    .focus()
    .insertContent($from.parent.isTextblock ? image : { type: 'docParagraph', content: [image] })
    .run()
}
