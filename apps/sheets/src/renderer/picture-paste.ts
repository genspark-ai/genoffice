/**
 * Clipboard / drag-and-drop bitmaps become floating pictures anchored at a
 * cell, the way Excel handles a pasted screenshot. Univer's own paste path
 * (hidden editor -> SheetPasteShortKeyCommand -> drawing-ui float image)
 * would otherwise insert a drawing this app never journals or saves, so the
 * window-capture listener claims image-only transfers before it runs.
 */
import { isFormulaBarKeyTarget, isGridKeyTarget } from './clear-selection-keyboard'
import { isModalOpen } from './global-shortcuts'
export const PICTURE_MAX_BYTES = 20 * 1024 * 1024
const PICTURE_MEDIA_TYPES = new Set(['image/png', 'image/jpeg', 'image/gif'])

export interface PictureAnchor {
  readonly row: number
  readonly column: number
}

export interface TransferItemLike {
  readonly kind: string
  readonly type: string
  getAsFile(): File | null
}

export interface TransferLike {
  readonly items: ArrayLike<TransferItemLike>
  getData(format: string): string
}

/// Whether the transfer carries an image file at all (drag-over exposes item
/// types but not the files themselves).
export function transferHasImage(data: Pick<TransferLike, 'items'>): boolean {
  return Array.from(data.items).some(
    (item) => item.kind === 'file' && item.type.startsWith('image/'),
  )
}

/**
 * Whether a transfer's HTML comes from Excel.
 *
 * The engine's own rule (sheets-ui's htmlIsFromExcel, which its clipboard
 * service uses to decide what a transfer pastes as): a copy from Excel carries
 * a bitmap of the cells next to the table markup, and there the cells are
 * pasted and the bitmap is incidental. Mirrored here because the app has to
 * claim exactly the transfers the engine would paste as a file — the picture
 * the engine inserts is a drawing in its own model, which the save path never
 * sees (genoffice#2566).
 */
export function htmlIsFromExcel(html: string): boolean {
  if (!html) return false
  return [
    /<td[^>]*class=".*?xl.*?"[^>]*>/i,
    /xmlns:x="urn:schemas-microsoft-com:office:excel"/i,
    /ProgId="Excel.Sheet"/i,
    /xmlns:o="urn:schemas-microsoft-com:office:office"/i,
    /@mso-|mso-excel/i,
    /<x:ExcelWorkbook>/i,
  ].some((marker) => marker.test(html))
}

/// The image to insert when the transfer is a picture rather than cell data:
/// the engine pastes the file of every transfer that carries one, so the app
/// claims it too — otherwise the picture lands in the engine's drawing model,
/// where nothing saves it, and it is gone after the next save.
export function pickTransferImage(data: TransferLike): File | null {
  if (!transferHasImage(data)) return null
  // The engine's Excel markers include the generic Office namespace, and it
  // pastes such HTML itself, never the file: there only a transfer that is a
  // picture (no cells, no text of its own) is claimed.
  const html = data.getData('text/html')
  if (htmlIsFromExcel(html)) {
    if (/<(table|tr|td|th)\b/i.test(html)) return null
    if (data.getData('text/plain').trim() && !/<img\b/i.test(html)) return null
  }
  for (const item of Array.from(data.items)) {
    if (item.kind !== 'file' || !item.type.startsWith('image/')) continue
    const file = item.getAsFile()
    if (file) return file
  }
  return null
}

/// Whether the transfer is text that merely comes with a bitmap of itself: it
/// has plain text and markup without a picture in it. A copied image file or a
/// browser's "Copy image" has a name or an <img>, not text of its own.
export function transferIsTextWithBitmap(data: Pick<TransferLike, 'getData'>): boolean {
  const html = data.getData('text/html')
  return data.getData('text/plain').trim() !== '' && html !== '' && !/<img\b/i.test(html)
}

export function pictureMediaType(fileType: string): string {
  return fileType === 'image/jpg' ? 'image/jpeg' : fileType
}

export function pictureFileProblem(
  file: Pick<File, 'size' | 'type'>,
): 'too-large' | 'bad-type' | null {
  if (file.size > PICTURE_MAX_BYTES) return 'too-large'
  if (!PICTURE_MEDIA_TYPES.has(pictureMediaType(file.type))) return 'bad-type'
  return null
}

/// Frame size in grid cells for a picture of the given natural pixel size:
/// ~80px per column, ~22px per row, scaled down to a <=480px-wide frame.
export function fitPictureFrame(
  naturalWidth: number,
  naturalHeight: number,
): { columns: number; rows: number } {
  const scale = Math.min(1, 480 / Math.max(1, naturalWidth))
  return {
    columns: Math.min(16, Math.max(2, Math.round((naturalWidth * scale) / 80))),
    rows: Math.min(40, Math.max(2, Math.round((naturalHeight * scale) / 22))),
  }
}

export function pointInRect(
  x: number,
  y: number,
  rect: { left: number; top: number; right: number; bottom: number },
): boolean {
  return x >= rect.left && x < rect.right && y >= rect.top && y < rect.bottom
}

export interface PictureTransferHost {
  isCellEditing(): boolean
  cellAtPoint(clientX: number, clientY: number): PictureAnchor | null
  insert(file: File, anchor: PictureAnchor | null): void
}

export interface EngineFilePaste {
  _pasteFiles(files: File[], pasteType: unknown): Promise<boolean>
}

/// The ribbon's and the right-click menu's Paste read the clipboard themselves
/// and never fire a paste event, so the engine's own picture paste is the one
/// place every route passes: it inserts the app's picture instead.
export function installEnginePicturePaste(
  service: EngineFilePaste,
  insert: (file: File) => void,
): () => void {
  const engine = service._pasteFiles
  service._pasteFiles = async function (files, pasteType) {
    const images = files.filter((file) => file.type.startsWith('image/'))
    if (images.length === 0) return engine.call(service, files, pasteType)
    for (const image of images) insert(image)
    return true
  }
  return () => {
    service._pasteFiles = engine
  }
}

interface EditorPaste {
  readonly html: string
  readonly text: string
  readonly files: readonly File[]
}

export interface EngineCellPaste {
  paste(items: readonly ClipboardItem[]): Promise<boolean>
  legacyPaste(data: EditorPaste): Promise<boolean>
}

const PICTURE_MARKUP = /<img\b/i

/// A cell open for editing has a clipboard of its own: `legacyPaste` takes the
/// paste event, `paste` the ribbon's button, which reads the clipboard itself.
/// Both would keep a picture in the cell's rich text, which the save writes as
/// "_x0008_", and the button does the same to the marks of a table.
export function installOpenCellPaste(
  service: EngineCellPaste,
  insert: (file: File) => void,
): () => void {
  const { paste, legacyPaste } = service
  service.legacyPaste = async function (data) {
    const html = PICTURE_MARKUP.test(data.html) ? '' : data.html
    return legacyPaste.call(service, { ...data, html, files: [] })
  }
  service.paste = async function (items) {
    const read = async (type: string): Promise<Blob | undefined> =>
      items.find((item) => item.types.includes(type))?.getType(type)
    const html = (await (await read('text/html'))?.text()) ?? ''
    const text = (await (await read('text/plain'))?.text()) ?? ''
    const hasPicture = PICTURE_MARKUP.test(html)
    // copied cells bring a bitmap of themselves; what else marks them as Excel's
    // or Word's is gone from the markup by the time the browser hands it over
    const hasTable = /<table\b/i.test(html)
    const isText = hasTable || (text.trim() !== '' && !hasPicture)
    const image = isText ? undefined : await read('image/png')
    if (image) insert(new File([image], 'clipboard-image.png', { type: 'image/png' }))
    else if (hasTable || hasPicture) await service.legacyPaste({ html: '', text, files: [] })
    else await paste.call(service, items)
    // "nothing pasted" would hand the clipboard on to the grid behind the cell
    return true
  }
  return () => {
    service.paste = paste
    service.legacyPaste = legacyPaste
  }
}

export function installPictureTransfer(
  gridHost: HTMLElement,
  host: PictureTransferHost,
): () => void {
  const onPaste = (event: ClipboardEvent): void => {
    if (event.defaultPrevented || !event.clipboardData) return
    // an open cell would keep the picture in its rich text, which no save writes
    const inFormulaBar = host.isCellEditing() && isFormulaBarKeyTarget(event.target)
    if (!isGridKeyTarget(event.target) && !inFormulaBar) return
    const file = pickTransferImage(event.clipboardData)
    if (!file) return
    if (host.isCellEditing() && transferIsTextWithBitmap(event.clipboardData)) return
    event.preventDefault()
    event.stopImmediatePropagation()
    // a press beside an open dialog leaves the focus on the page
    if (isModalOpen()) return
    host.insert(file, null)
  }
  const onDragOver = (event: DragEvent): void => {
    if (host.isCellEditing()) return
    if (!event.dataTransfer || !transferHasImage(event.dataTransfer)) return
    event.preventDefault()
    event.dataTransfer.dropEffect = 'copy'
  }
  const onDrop = (event: DragEvent): void => {
    if (host.isCellEditing()) return
    const file = event.dataTransfer ? pickTransferImage(event.dataTransfer) : null
    if (!file) return
    event.preventDefault()
    event.stopPropagation()
    host.insert(file, host.cellAtPoint(event.clientX, event.clientY))
  }
  window.addEventListener('paste', onPaste, true)
  gridHost.addEventListener('dragover', onDragOver, true)
  gridHost.addEventListener('drop', onDrop, true)
  return () => {
    window.removeEventListener('paste', onPaste, true)
    gridHost.removeEventListener('dragover', onDragOver, true)
    gridHost.removeEventListener('drop', onDrop, true)
  }
}
