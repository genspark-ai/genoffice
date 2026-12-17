/**
 * Browser versions of the desktop helpers the PDF back end called. Paths are
 * the page's in-memory files (src/browser/files.ts); preferences live in the
 * host's preference store.
 */
import { getHost } from '@genoffice/host'
import type { PdfDefaultZoom } from '../shared/ipc'
import type { Dialog, OpenDialogOptions, OpenDialogReturnValue } from './electron'

export { safeExternalUrl } from '../shared/safe-external-url'

export function showOpenDialogWithMemory(
  dialog: Dialog,
  _parent: unknown,
  options: OpenDialogOptions,
): Promise<OpenDialogReturnValue> {
  return dialog.showOpenDialog(options)
}

/** comment and stamp author: the host's user name, read once at startup */
let authorName = 'Author'
export async function loadAuthorName(): Promise<void> {
  try {
    authorName = (await getHost().userName()) || authorName
  } catch {
    /* keep the default */
  }
}
export const configuredAuthorName = (): string => authorName

export const PREF_DEFAULT_ZOOM = 'pdf.defaultZoom'
const ZOOMS: readonly PdfDefaultZoom[] = ['width', 'page', 'last']

/** how a PDF opens: fit width (the default), whole page, or as last left */
export function readPdfDefaultZoom(): PdfDefaultZoom {
  const value = getHost().prefs.get<unknown>(PREF_DEFAULT_ZOOM, 'width')
  return ZOOMS.includes(value as PdfDefaultZoom) ? (value as PdfDefaultZoom) : 'width'
}
