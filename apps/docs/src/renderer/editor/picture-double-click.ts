import type { TextboxDisplay } from '@genoffice/docx-engine'
import type { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import { arrangeEditor } from './arrange-target'
import { selectedBoxIndex } from './selected-box'

/** the selected picture where it shows; null when something else is selected */
function selectedPictureDom(editor: Editor): HTMLElement | null {
  const sel = editor.state.selection
  if (!(sel instanceof NodeSelection)) return null
  const dom = editor.view.nodeDOM(sel.from)
  if (!(dom instanceof HTMLElement)) return null
  const { type, attrs } = sel.node
  if (type.name === 'docInlineImage') {
    if (attrs.rule || !attrs.dataUrl) return null
    return dom.matches('img') ? dom : dom.querySelector('img')
  }
  if (type.name !== 'docProtected') return null
  if (attrs.blockType === 'image' && attrs.imageDataUrl) return dom.querySelector('.doc-img-wrap')
  // a photo that shares its paragraph with text boxes is drawn as a box of its own
  const index = selectedBoxIndex(editor.state)
  if (!(attrs.textboxes as TextboxDisplay[] | null)?.[index]?.picture) return null
  return dom.querySelectorAll<HTMLElement>('.doc-textbox')[index] ?? null
}

type Point = Pick<MouseEvent, 'clientX' | 'clientY'>

function onSelectedPicture(target: Editor, at: Point): boolean {
  if (!target.isEditable || document.body.classList.contains('docs-crop-active')) return false
  const box = selectedPictureDom(target)?.getBoundingClientRect()
  return (
    !!box &&
    at.clientX >= box.left &&
    at.clientX <= box.right &&
    at.clientY >= box.top &&
    at.clientY <= box.bottom
  )
}

/**
 * Whether a double-click is on a picture that can be edited. The first press
 * selected it already. By the point, not by the element: a picture behind the
 * text has that text on top of it.
 */
export function doubleClickedPicture(
  editor: Editor,
  sub: Editor | null,
  event: Point & Pick<MouseEvent, 'target'>,
): boolean {
  const target = arrangeEditor(editor, sub)
  const on = event.target as HTMLElement
  if (!target.view.dom.contains(on) || on.closest('.img-resize-handle')) return false
  return onSelectedPicture(target, event)
}

/**
 * The first press puts the Ask AI button on the picture, maybe right under the
 * pointer: the second one is still part of the double-click on the picture.
 */
export function watchDoubleClickOnAskButton(editor: Editor, open: () => void): () => void {
  const onClick = (event: MouseEvent) => {
    if (event.detail < 2 || !(event.target as HTMLElement).closest?.('.ai-ask-trigger')) return
    if (!onSelectedPicture(editor, event)) return
    event.stopPropagation()
    open()
  }
  window.addEventListener('click', onClick, true)
  return () => window.removeEventListener('click', onClick, true)
}
