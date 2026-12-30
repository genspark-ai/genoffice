import type { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import type { Node as PmNode } from '@tiptap/pm/model'
import { insertImageFromDataUrl } from '../components/ribbon-tabs'
import { t } from '../i18n/locale'
import { selectPictureBeforeCaret } from './insert-picture'
import { imageFileMime, imageFileUrl } from './picture-decode'

export function imageFilesFromDataTransfer(dt: DataTransfer | null | undefined): File[] {
  if (!dt) return []
  return [...dt.files].filter((file) => imageFileMime(file) !== null)
}

/**
 * dragover sees no File objects yet, only the item kinds and types. A file with no
 * type may be a picture the system has no type for: its name is known at the drop.
 */
export function isImageFileDrag(dt: DataTransfer | null | undefined): boolean {
  if (!dt) return false
  return [...dt.items].some(
    (item) => item.kind === 'file' && (!item.type || item.type.startsWith('image/')),
  )
}

export function nearestTextSelection(doc: PmNode, pos: number): TextSelection | null {
  const clamped = Math.max(0, Math.min(pos, doc.content.size))
  const sel = TextSelection.near(doc.resolve(clamped))
  return sel instanceof TextSelection ? sel : null
}

export async function insertImageFilesAt(
  editor: Editor,
  files: File[],
  pos: number,
): Promise<number> {
  const sel = nearestTextSelection(editor.state.doc, pos)
  if (!sel) return 0
  editor.view.dispatch(editor.state.tr.setSelection(sel))
  let inserted = 0
  for (const file of files) {
    const dataUrl = await imageFileUrl(file)
    if (!dataUrl) continue
    const label = t('ribbonPictureLabel', { name: file.name })
    if (await insertImageFromDataUrl(editor, dataUrl, label)) inserted++
  }
  // the last picture that went in stays selected, as after Insert > Picture
  if (inserted) selectPictureBeforeCaret(editor)
  return inserted
}

export function insertImageFilesAtCoords(
  editor: Editor,
  files: File[],
  coords: { left: number; top: number },
): boolean {
  if (!editor.isEditable || files.length === 0) return false
  const hit = editor.view.posAtCoords(coords)
  if (!hit) return false
  insertImageFilesAt(editor, files, hit.pos).catch((err) => console.error('image drop failed', err))
  return true
}
