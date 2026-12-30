import { basename, extname } from 'node:path'
import { OPENABLE_FAMILIES, extensionPattern } from '@genoffice/electron-utils/openable-files'
import { importKind } from '../../../whiteboard/src/shared/mind-map'
import type { DocumentTabKind } from '../shared/tabs-api'

// shared by the open route, the open-dialog filter and the rename gate so they cannot drift
// .odt/.odp (and the .ott/.ots/.otp templates), legacy Word .doc/.dot, PowerPoint .ppt
// and .hwp/.hwpx open through the docs/slides/sheets import filters (converted copies)
const DOCX_RE = extensionPattern(OPENABLE_FAMILIES.docx)
const XLSX_RE = extensionPattern(OPENABLE_FAMILIES.xlsx)
const PPTX_RE = extensionPattern(OPENABLE_FAMILIES.pptx)
const PDF_RE = extensionPattern(OPENABLE_FAMILIES.pdf)
// Visio drawings and mind maps of other apps open in the whiteboard as an unsaved import; the
// file itself is never written
export const WHITEBOARD_RE = extensionPattern(OPENABLE_FAMILIES.whiteboard)
const HTML_RE = extensionPattern(OPENABLE_FAMILIES.html)

const TEXT_RE = extensionPattern(OPENABLE_FAMILIES.md)

export { DOCX_RE, XLSX_RE, PPTX_RE, PDF_RE, HTML_RE, TEXT_RE }

export function appForPath(path: string): DocumentTabKind | undefined {
  if (DOCX_RE.test(path)) return 'docs'
  if (XLSX_RE.test(path)) return 'sheets'
  if (PPTX_RE.test(path)) return 'slides'
  if (PDF_RE.test(path)) return 'pdf'
  if (TEXT_RE.test(path)) return 'markdown'
  if (HTML_RE.test(path)) return 'html'
  if (WHITEBOARD_RE.test(path)) return 'whiteboard'
  return undefined
}

// an imported drawing or mind map is not the tab's own file, so its extension stays out of the title
export function fileTitle(path: string): string {
  return importKind(path) ? basename(path, extname(path)) : basename(path)
}

/** A legal name in an extension no app routes to would turn an openable file into an unopenable one. */
export function renameStaysInApp(from: string, newName: string): boolean {
  const current = appForPath(from)
  if (!current) return true
  // a Visio drawing or a mind map under a board's name (or the reverse) is routed but cannot be read
  return appForPath(newName) === current && importKind(from) === importKind(newName)
}
