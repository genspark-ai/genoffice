// Whiteboard's toolbar / panel glyphs taken from Fluent UI System Icons: the
// meanings it shares with the other apps come from the suite's dictionary (so
// Cut, Copy, Bold, Find, Zoom In... wear the same glyph as in Docs); the
// meanings only the board has are listed below and move into the dictionary
// when a second app needs them. Regenerate the table with
//   node packages/ui/scripts/build-fluent-icons.mjs apps/whiteboard/scripts/fluent-icons.mjs
import { pick } from '../../../packages/ui/scripts/fluent-dictionary.mjs'

export const OUT = '../src/renderer/fluent-board-icons.ts'
export const EXPORT = 'FLUENT_BOARD_ICONS'
export const TYPE = 'FluentBoardIconName'

export const ICONS = {
  ...pick([
    'cut',
    'copy',
    'search',
    'selectAll',
    'zoomIn',
    'zoomOut',
    'handTool',
    'objAlignLeft',
    'objAlignCenter',
    'objAlignRight',
    'objAlignTop',
    'objAlignMiddle',
    'objAlignBottom',
  ]),
  // ---- the board's own meanings ----
  // drawing tools
  select: ['cursor', 'regular'],
  note: ['note', 'regular'],
  rectangle: ['rectangle_landscape', 'regular'],
  ellipse: ['circle', 'regular'],
  arrow: ['arrow_up_right', 'regular'],
  frame: ['frame', 'regular'],
  // history and file
  exportBoard: ['arrow_export_ltr', 'regular'],
  more: ['more_horizontal', 'regular'],
  // session
  timer: ['timer', 'regular'],
  present: ['slide_play', 'regular'],
  // view
  fit: ['zoom_fit', 'regular'],
  map: ['map', 'regular'],
  pagePrevious: ['chevron_left', 'regular'],
  pageNext: ['chevron_right', 'regular'],
  help: ['question_circle', 'regular'],
  // selection
  // open the style panel: the palette, as on HTML's element toolbar
  stylePanel: ['color', 'regular'],
  arrange: ['layer', 'regular'],
  lock: ['lock_closed', 'regular'],
  unlock: ['lock_open', 'regular'],
  editText: ['rename', 'regular'],
  delete: ['delete', 'regular'],
  // arrange panel
  distributeH: ['align_space_evenly_horizontal', 'regular'],
  distributeV: ['align_space_evenly_vertical', 'regular'],
  rotateLeft: ['arrow_rotate_counterclockwise', 'regular'],
  rotateRight: ['arrow_rotate_clockwise', 'regular'],
  relayout: ['flowchart', 'regular'],
  relayoutDown: ['organization', 'regular'],
  relayoutRight: ['organization_horizontal', 'regular'],
  // the AI pane's insert button and its done state
  insert: ['add_circle', 'regular'],
  inserted: ['whiteboard', 'regular'],
}
