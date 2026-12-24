// HTML's ribbon / status-bar / element-toolbar glyphs taken from Fluent UI
// System Icons. Meanings HTML shares with Docs come from the suite's shared
// dictionary, so the same command wears the same glyph in both apps (Find,
// zoom); the rest are meanings only HTML has so far (packages/ui's dictionary
// takes a meaning once a second app needs it). Regenerate the table with
//   node packages/ui/scripts/build-fluent-icons.mjs apps/html/scripts/fluent-icons.mjs
import { pick } from '../../../packages/ui/scripts/fluent-dictionary.mjs'

export const OUT = '../src/renderer/components/fluent-ribbon-icons.ts'
export const EXPORT = 'FLUENT_RIBBON_ICONS'
export const TYPE = 'FluentRibbonIconName'

export const ICONS = {
  ...pick(['search', 'zoomOut', 'zoomIn']),
  // the element toolbar over the preview
  changePicture: ['image_arrow_counterclockwise', 'regular'],
  crop: ['crop', 'regular'],
  flipHorizontal: ['flip_horizontal', 'regular'],
  flipVertical: ['flip_vertical', 'regular'],
  rotateLeft: ['arrow_rotate_counterclockwise', 'regular'],
  rotateRight: ['arrow_rotate_clockwise', 'regular'],
  moveUp: ['arrow_up', 'regular'],
  moveDown: ['arrow_down', 'regular'],
  delete: ['delete', 'regular'],
  // open the style panel: the palette, as on the whiteboard's selection bar
  stylePanel: ['color', 'regular'],
  lockAspect: ['lock_closed', 'regular'],
  // Present menu
  presentInTab: ['play', 'regular'],
  presentNewWindow: ['window_new', 'regular'],
}
