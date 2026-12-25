// Slides' ribbon / status-bar glyphs taken from Fluent UI System Icons: the keys
// it uses from the suite's shared dictionary (the same meaning wears the same
// Fluent glyph as in Docs). Regenerate the table with
//   node packages/ui/scripts/build-fluent-icons.mjs apps/slides/scripts/fluent-icons.mjs
import { pick } from '../../../packages/ui/scripts/fluent-dictionary.mjs'

export const OUT = '../src/renderer/components/fluent-ribbon-icons.ts'
export const EXPORT = 'FLUENT_RIBBON_ICONS'
export const TYPE = 'FluentRibbonIconName'

// Fluent sits only in the 16 / 20px slots (stacked small buttons, the Font /
// Paragraph rows, menus, the status bar): every 32px big button wears a
// hand-drawn glyph (slides-glyphs.tsx or @genoffice/ui/office-glyphs).
export const ICONS = pick([
  // only the meanings Docs itself draws with Fluent (cut, copy, text
  // direction, zoom); the commands Docs draws with its own line art come from
  // @genoffice/ui/office-glyphs, so a command wears the same glyph in both
  'cut',
  'copy',
  'dirLtr',
  'dirRtl',
  'zoomIn',
  'zoomOut',
  // presentation
  'shapeFill',
  'shapeOutline',
  'formatPane',
  // contextual tabs
  'flipHorizontal',
  'flipVertical',
  'objAlignLeft',
  'objAlignCenter',
  'objAlignRight',
  'objAlignTop',
  'objAlignMiddle',
  'objAlignBottom',
  'distributeH',
  'distributeV',
  'rowHeight',
  'colWidth',
  'delete',
  'pictureColor',
  'pictureEffects',
  'changePicture',
  'mergeShapes',
  'bordersAll',
  'bordersNone',
  'reorderObjects',
  'textAlignTop',
  'textAlignMiddle',
  'textAlignBottom',
  'reset',
])
