// The suite's one dictionary of ribbon meanings -> Fluent UI System Icons
// (@fluentui/svg-icons), so the same command wears the same glyph in every
// app: Bold in Docs, Sheets and Slides is one icon. Each value is
// [fluent icon name, style]. An app's own map (apps/<app>/scripts/fluent-icons.mjs)
// picks its keys from here with `pick()` and adds what only it has; add a
// meaning here when a second app needs it, never fork a key with another icon.
//
// Only meanings the Fluent glyph really carries belong here; a command Fluent
// has no matching icon for is hand-drawn (packages/ui/src/word-glyph.tsx).
export const FLUENT_DICTIONARY = {
  // clipboard
  paste: ['clipboard_paste', 'regular'],
  cut: ['cut', 'regular'],
  copy: ['copy', 'regular'],
  formatPainter: ['paint_brush', 'regular'],
  // font
  growFont: ['font_increase', 'regular'],
  shrinkFont: ['font_decrease', 'regular'],
  changeCase: ['text_change_case', 'regular'],
  clearFormat: ['text_clear_formatting', 'regular'],
  bold: ['text_bold', 'regular'],
  italic: ['text_italic', 'regular'],
  underline: ['text_underline', 'regular'],
  strike: ['text_strikethrough', 'regular'],
  subscript: ['text_subscript', 'regular'],
  superscript: ['text_superscript', 'regular'],
  textEffects: ['text_effects', 'regular'],
  highlight: ['highlight', 'regular'],
  highlightAccent: ['highlight_accent', 'filled'],
  fontColor: ['text_color', 'regular'],
  fontColorAccent: ['text_color_accent', 'filled'],
  // paragraph
  bullets: ['text_bullet_list_ltr', 'regular'],
  numbering: ['text_number_list_ltr', 'regular'],
  multilevel: ['text_bullet_list_tree', 'regular'],
  indentDec: ['text_indent_decrease_ltr', 'regular'],
  indentInc: ['text_indent_increase_ltr', 'regular'],
  sort: ['text_sort_ascending', 'regular'],
  pilcrow: ['text_paragraph', 'regular'],
  alignLeft: ['text_align_left', 'regular'],
  alignCenter: ['text_align_center', 'regular'],
  alignRight: ['text_align_right', 'regular'],
  alignJustify: ['text_align_justify', 'regular'],
  alignDistributed: ['text_align_distributed', 'regular'],
  dirLtr: ['text_paragraph_direction_right', 'regular'],
  dirRtl: ['text_paragraph_direction_left', 'regular'],
  lineSpacing: ['text_line_spacing', 'regular'],
  shading: ['color_fill', 'regular'],
  borders: ['border_bottom', 'regular'],
  // styles / editing
  styles: ['text_edit_style', 'regular'],
  stylesPane: ['panel_right', 'regular'],
  search: ['search', 'regular'],
  replace: ['arrow_swap', 'regular'],
  selectAll: ['select_all_on', 'regular'],
  // insert
  picture: ['image', 'regular'],
  // file conversion
  convert: ['arrow_sync', 'regular'],
  // status bar views and zoom
  viewPrint: ['document_one_page', 'filled'],
  viewWeb: ['globe', 'regular'],
  viewOutline: ['text_bullet_list_ltr', 'regular'],
  viewDraft: ['document_edit', 'regular'],
  viewStory: ['document_text', 'regular'],
  viewRead: ['book_open', 'regular'],
  zoomOut: ['subtract', 'regular'],
  zoomIn: ['add', 'regular'],
  // presentation (Slides): one meaning each, shared with any app that gains it
  newSlide: ['slide_add', 'regular'],
  textDirection: ['text_direction_rotate_90_ltr', 'regular'],
  alignText: ['textbox_align_middle', 'regular'],
  textColumns: ['text_column_two', 'regular'],
  shapeFill: ['color_fill', 'regular'],
  shapeOutline: ['color_line', 'regular'],
  formatPane: ['panel_right', 'regular'],
  model3d: ['cube', 'regular'],
  select: ['cursor', 'regular'],
  lasso: ['lasso', 'regular'],
  video: ['video', 'regular'],
  audio: ['speaker_2', 'regular'],
  dateTimeField: ['calendar_clock', 'regular'],
  addAnimation: ['star_add', 'regular'],
  presenterView: ['presenter', 'regular'],
  rehearseTimings: ['timer', 'regular'],
  translate: ['translate', 'regular'],
  hideInk: ['pen_off', 'regular'],
  // object arrangement and picture / table / chart tools
  crop: ['crop', 'regular'],
  rotateRight: ['arrow_rotate_clockwise', 'regular'],
  rotateLeft: ['arrow_rotate_counterclockwise', 'regular'],
  flipHorizontal: ['flip_horizontal', 'regular'],
  flipVertical: ['flip_vertical', 'regular'],
  objAlignLeft: ['align_left', 'regular'],
  objAlignCenter: ['align_center_horizontal', 'regular'],
  objAlignRight: ['align_right', 'regular'],
  objAlignTop: ['align_top', 'regular'],
  objAlignMiddle: ['align_center_vertical', 'regular'],
  objAlignBottom: ['align_bottom', 'regular'],
  distributeH: ['align_space_evenly_horizontal', 'regular'],
  distributeV: ['align_space_evenly_vertical', 'regular'],
  insertRowAbove: ['table_stack_above', 'regular'],
  insertRowBelow: ['table_stack_below', 'regular'],
  insertColLeft: ['table_stack_left', 'regular'],
  insertColRight: ['table_stack_right', 'regular'],
  mergeCells: ['table_cells_merge', 'regular'],
  splitCells: ['table_cells_split', 'regular'],
  rowHeight: ['table_resize_row', 'regular'],
  colWidth: ['table_resize_column', 'regular'],
  altText: ['image_alt_text', 'regular'],
  transparency: ['transparency_square', 'regular'],
  corrections: ['brightness_high', 'regular'],
  pictureColor: ['color', 'regular'],
  pictureEffects: ['image_shadow', 'regular'],
  shapeEffects: ['square_shadow', 'regular'],
  changePicture: ['image_arrow_counterclockwise', 'regular'],
  mergeShapes: ['shape_union', 'regular'],
  bordersAll: ['border_all', 'regular'],
  bordersNone: ['border_none', 'regular'],
  switchRowCol: ['table_switch', 'regular'],
  editData: ['table_edit', 'regular'],
  changeChartType: ['chart_multiple', 'regular'],
  bringToFront: ['position_to_front', 'regular'],
  bringForward: ['position_forward', 'regular'],
  sendToBack: ['position_to_back', 'regular'],
  sendBackward: ['position_backward', 'regular'],
  groupObjects: ['group', 'regular'],
  ungroupObjects: ['group_dismiss', 'regular'],
  regroupObjects: ['group_return', 'regular'],
  reorderObjects: ['layer_diagonal', 'regular'],
  // text inside a box or cell: vertical alignment (not object alignment)
  textAlignTop: ['textbox_align_top', 'regular'],
  textAlignMiddle: ['textbox_align_middle', 'regular'],
  textAlignBottom: ['textbox_align_bottom', 'regular'],
  reset: ['arrow_reset', 'regular'],
  // spreadsheet cells (Excel's Home ▸ Alignment / Number / Editing)
  textOrientation: ['text_direction_rotate_45_right', 'regular'],
  wrapText: ['text_wrap', 'regular'],
  accounting: ['money', 'regular'],
  // Excel's Increase Decimal points left (.0 -> .00), Decrease right
  decimalInc: ['decimal_arrow_left', 'regular'],
  decimalDec: ['decimal_arrow_right', 'regular'],
  autosum: ['autosum', 'regular'],
  // filtering
  // Data ▸ Sort A to Z / Z to A (Docs has no such command; its paragraph
  // sort is a drawn glyph)
  sortAscending: ['text_sort_ascending', 'regular'],
  sortDescending: ['text_sort_descending', 'regular'],
  filter: ['filter', 'regular'],
  filterClear: ['filter_dismiss', 'regular'],
  filterReapply: ['filter_sync', 'regular'],
  // objects (pictures, shapes, charts)
  screenshot: ['screenshot', 'regular'],
  delete: ['delete', 'regular'],
  resize: ['resize', 'regular'],
  // status bar views of a grid app (Normal, Page Break Preview; Page Layout is viewPrint)
  viewGrid: ['table_simple', 'regular'],
  viewPageBreak: ['document_page_break', 'regular'],
  // file / document (first used by PDF)
  print: ['print', 'regular'],
  documentProperties: ['info', 'regular'],
  attachments: ['attach', 'regular'],
  recognizeText: ['scan_text', 'regular'],
  // signing and protection (first used by PDF)
  sign: ['signature', 'regular'],
  certificate: ['certificate', 'regular'],
  signaturePanel: ['shield_checkmark', 'regular'],
  // tools (first used by PDF)
  measure: ['ruler', 'regular'],
  handTool: ['hand_left', 'regular'],
  lineWidth: ['line_thickness', 'regular'],
  // form fields (first used by PDF)
  checkMark: ['checkmark', 'regular'],
  crossMark: ['dismiss', 'regular'],
  dateField: ['calendar_ltr', 'regular'],
  insertText: ['text_add_t', 'regular'],
  preview: ['eye', 'regular'],
  commentsPane: ['comment_multiple', 'regular'],
  // pane and list row actions (first used by PDF)
  edit: ['edit', 'regular'],
  download: ['arrow_download', 'regular'],
  restore: ['arrow_undo', 'regular'],
  previous: ['chevron_left', 'regular'],
  next: ['chevron_right', 'regular'],
  collapsePane: ['panel_left_contract', 'regular'],
  removeBackground: ['image_sparkle', 'regular'],
  // password field (first used by PDF)
  hidePassword: ['eye_off', 'regular'],
  alert: ['error_circle', 'regular'],
}

/** an app's map: these dictionary keys, in this order (the generated table keeps it) */
export function pick(keys) {
  const out = {}
  for (const key of keys) {
    const entry = FLUENT_DICTIONARY[key]
    if (!entry) throw new Error(`"${key}" is not in packages/ui/scripts/fluent-dictionary.mjs`)
    out[key] = entry
  }
  return out
}
