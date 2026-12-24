// PDF's ribbon / status-bar glyphs taken from Fluent UI System Icons: the keys
// it uses from the suite's shared dictionary. Regenerate the table with
//   node packages/ui/scripts/build-fluent-icons.mjs apps/pdf/scripts/fluent-icons.mjs
import { pick } from '../../../packages/ui/scripts/fluent-dictionary.mjs'

export const OUT = '../src/renderer/ribbon/fluent-pdf-icons.ts'
export const EXPORT = 'FLUENT_PDF_ICONS'
export const TYPE = 'FluentPdfIconName'

export const ICONS = pick([
  'preview',
  'delete',
  'signaturePanel',
  'zoomOut',
  'zoomIn',
  'rotateRight',
  'rotateLeft',
  'flipHorizontal',
  'flipVertical',
  'crop',
  'transparency',
  'changePicture',
  'bringToFront',
  'sendToBack',
  'removeBackground',
  'edit',
  'download',
  'restore',
  'previous',
  'next',
  'collapsePane',
  'hidePassword',
  'alert',
])
