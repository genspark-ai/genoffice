// Sheets' ribbon / status-bar glyphs taken from Fluent UI System Icons: the
// keys it uses from the suite's shared dictionary (one Fluent icon per
// meaning, the same one Docs draws). Regenerate the table with
//   node packages/ui/scripts/build-fluent-icons.mjs apps/sheets/scripts/fluent-icons.mjs
import { pick } from '../../../packages/ui/scripts/fluent-dictionary.mjs'

export const OUT = '../src/renderer/fluent-ribbon-icons.ts'
export const EXPORT = 'FLUENT_RIBBON_ICONS'
export const TYPE = 'FluentRibbonIconName'

export const ICONS = pick([
  'cut',
  'copy',
  'search',
  'textAlignTop',
  'textAlignMiddle',
  'textAlignBottom',
  'textOrientation',
  'wrapText',
  'mergeCells',
  'accounting',
  'decimalInc',
  'decimalDec',
  'autosum',
  'sortAscending',
  'sortDescending',
  'filter',
  'filterClear',
  'filterReapply',
  'screenshot',
  'delete',
  'switchRowCol',
  'resize',
  'altText',
  'zoomOut',
  'zoomIn',
])
