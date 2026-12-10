/**
 * Every Slides command, whichever of the menu bar and the ribbon offers it:
 * its menu label key and accelerator live here once. A command without a menu
 * key has no menu item.
 */
export interface CommandDef {
  /** key into the main-process menu dictionary */
  menuKey?: string
  /** one chord for every platform, or a chord per platform; a platform left out has none */
  accelerator?: string | { mac?: string; other?: string }
  /** shown with a check mark that follows the renderer's state */
  toggle?: true
}

export const COMMANDS = {
  open: { menuKey: 'menuOpen', accelerator: 'CmdOrCtrl+O' },
  // the path picked from Open Recent rides as the payload
  'open-recent': {},
  save: { menuKey: 'menuSave', accelerator: 'CmdOrCtrl+S' },
  'new-from-template': { menuKey: 'menuNewFromTemplate', accelerator: { mac: 'Shift+Cmd+P' } },
  'save-as': { menuKey: 'menuSaveAs', accelerator: 'CmdOrCtrl+Shift+S' },
  'save-as-template': { menuKey: 'menuSaveAsTemplate' },
  'name-with-ai': { menuKey: 'menuNameWithAi' },
  'export-pdf': { menuKey: 'menuExportPdf' },
  'export-images': { menuKey: 'menuExportImages' },
  'export-images-jpg': { menuKey: 'menuExportImagesJpg' },
  'export-video': { menuKey: 'menuExportVideo' },
  'file-move': { menuKey: 'menuMove' },
  'file-rename': { menuKey: 'menuRename' },
  'always-read-only': { menuKey: 'menuAlwaysOpenReadOnly', toggle: true },
  'page-setup': { menuKey: 'menuPageSetup' },
  print: { menuKey: 'menuPrint', accelerator: 'CmdOrCtrl+P' },
  properties: { menuKey: 'menuProperties' },

  undo: { menuKey: 'menuUndo', accelerator: 'CmdOrCtrl+Z' },
  redo: { menuKey: 'menuRedo', accelerator: 'Shift+CmdOrCtrl+Z' },
  cut: { menuKey: 'menuCut', accelerator: 'CmdOrCtrl+X' },
  copy: { menuKey: 'menuCopy', accelerator: 'CmdOrCtrl+C' },
  paste: { menuKey: 'menuPaste', accelerator: 'CmdOrCtrl+V' },
  'paste-special': { menuKey: 'menuPasteSpecial', accelerator: { mac: 'Ctrl+Cmd+V' } },
  'paste-match-formatting': {
    menuKey: 'menuPasteMatchFormatting',
    accelerator: { mac: 'Alt+Shift+Cmd+V' },
  },
  clear: { menuKey: 'menuClear' },
  duplicate: { menuKey: 'menuDuplicate', accelerator: { mac: 'Cmd+D' } },
  'delete-slide': { menuKey: 'menuDeleteSlide' },
  'remove-section': { menuKey: 'menuRemoveSection' },
  'rename-section': { menuKey: 'menuRenameSection' },
  find: { menuKey: 'menuFind', accelerator: { mac: 'Cmd+F' } },
  // PowerPoint's Replace: ⇧⌘H on the Mac, Ctrl+H on Windows
  replace: { menuKey: 'menuReplace', accelerator: { mac: 'Shift+Cmd+H', other: 'Ctrl+H' } },
  'replace-fonts': { menuKey: 'menuReplaceFonts' },
  'theme-colors': { menuKey: 'menuThemeColors' },

  'view-normal': { menuKey: 'menuNormal', toggle: true, accelerator: { mac: 'Cmd+1' } },
  'view-sorter': { menuKey: 'menuSlideSorter', toggle: true, accelerator: { mac: 'Cmd+2' } },
  'view-notes': { menuKey: 'menuNotesPage', toggle: true, accelerator: { mac: 'Cmd+3' } },
  'view-outline': { menuKey: 'menuOutlineView', toggle: true, accelerator: { mac: 'Cmd+4' } },
  'view-reading': { menuKey: 'menuReadingView', toggle: true, accelerator: { mac: 'Cmd+5' } },
  'slide-master': { menuKey: 'menuSlideMaster', toggle: true, accelerator: { mac: 'Alt+Cmd+1' } },
  'handout-master': {
    menuKey: 'menuHandoutMaster',
    toggle: true,
    accelerator: { mac: 'Alt+Cmd+2' },
  },
  'notes-master': { menuKey: 'menuNotesMaster', toggle: true, accelerator: { mac: 'Alt+Cmd+3' } },
  'header-footer': { menuKey: 'menuHeaderFooter' },
  'toggle-ruler': { menuKey: 'menuRuler', toggle: true },
  'toggle-guides': { menuKey: 'menuGuides', toggle: true, accelerator: { mac: 'Ctrl+Alt+Cmd+G' } },
  'toggle-smart-guides': { menuKey: 'menuSmartGuides', toggle: true },
  'toggle-gridlines': { menuKey: 'menuGridlines', toggle: true, accelerator: { mac: "Cmd+'" } },
  'toggle-snap-to-grid': { menuKey: 'menuSnapToGrid', toggle: true },
  'grid-options': { menuKey: 'menuGridOptions' },
  // the right-click menu's guide picks: `v` or `h` to add, the guide's index to delete
  'add-guide': {},
  'delete-guide': {},
  // `<index>:<#RRGGBB>`
  'guide-color': {},
  'zoom-fit': { menuKey: 'menuFitToWindow', accelerator: { mac: 'Alt+Cmd+O' } },
  'zoom-in': { menuKey: 'menuZoomIn', accelerator: 'CmdOrCtrl+=' },
  'zoom-out': { menuKey: 'menuZoomOut', accelerator: 'CmdOrCtrl+-' },
  'zoom-reset': { menuKey: 'menuActualSize', accelerator: 'CmdOrCtrl+0' },
  'zoom-dialog': { menuKey: 'menuZoomDialog' },

  'new-slide': { menuKey: 'menuNewSlide', accelerator: { mac: 'Shift+Cmd+N' } },
  'duplicate-slide': { menuKey: 'menuDuplicateSlide', accelerator: { mac: 'Shift+Cmd+D' } },
  'reuse-slides': { menuKey: 'menuReuseSlides' },
  'import-outline': { menuKey: 'menuOutline' },
  'add-section': { menuKey: 'menuSection' },
  'new-comment': { menuKey: 'menuComment', accelerator: { mac: 'Shift+Cmd+M' } },
  'insert-text-box': { menuKey: 'menuTextBox' },
  'insert-wordart': { menuKey: 'menuWordArt' },
  'insert-date-time': { menuKey: 'menuDateTime' },
  'insert-slide-number': { menuKey: 'menuSlideNumber' },
  'insert-table': { menuKey: 'menuTable' },
  'insert-chart': { menuKey: 'menuChart' },
  'insert-smartart': { menuKey: 'menuSmartArt' },
  'insert-picture': { menuKey: 'menuPictureFromFile' },
  'insert-audio': { menuKey: 'menuAudioFromFile' },
  'insert-video': { menuKey: 'menuMovieFromFile' },
  'insert-equation': { menuKey: 'menuEquation' },
  'insert-symbol': { menuKey: 'menuSymbol' },
  'insert-shape': { menuKey: 'menuShape' },
  'insert-3d-model': { menuKey: 'menuThisDevice' },
  'insert-zoom': { menuKey: 'menuZoom' },
  // the button's preset shape is the payload
  'insert-action-button': { menuKey: 'menuActionButtons' },
  'action-settings': { menuKey: 'menuActionSettings' },
  'insert-object': { menuKey: 'menuObject' },
  'record-audio': { menuKey: 'menuRecordAudio' },
  'insert-screenshot': {},
  hyperlink: { menuKey: 'menuHyperlink' },

  'font-dialog': { menuKey: 'menuFont', accelerator: { mac: 'Cmd+T' } },
  'paragraph-dialog': { menuKey: 'menuParagraph', accelerator: { mac: 'Alt+Cmd+M' } },
  'columns-dialog': { menuKey: 'menuColumns' },
  // the payload is the direction (bodyPr vert), or `options` for the Format pane
  'text-direction': {},
  // Align Text: top / middle / bottom, or `options`
  'text-anchor': {},
  // the ribbon's One / Two / Three picks; the count is the payload
  columns: {},
  // the layout is the payload
  'convert-to-smartart': {},
  // the SmartArt Design tab, on the selected diagram and the item picked in it
  // after / before / above / below / assistant
  'smartart-add-shape': {},
  'smartart-right-to-left': {},
  'smartart-add-bullet': {},
  'smartart-text-pane': {},
  'smartart-promote': {},
  'smartart-demote': {},
  'smartart-move-before': {},
  'smartart-move-after': {},
  'smartart-branch': {},
  // the layout, the colour choice, the style and shapes / text are the payloads
  'smartart-layout': {},
  'smartart-colors': {},
  'smartart-recolor-pictures': {},
  'smartart-style': {},
  'smartart-reset': {},
  'smartart-convert': {},
  'align-left': { menuKey: 'menuAlignLeft', accelerator: { mac: 'Cmd+L' } },
  'align-center': { menuKey: 'menuCenter', accelerator: { mac: 'Cmd+E' } },
  'align-right': { menuKey: 'menuAlignRight', accelerator: { mac: 'Cmd+R' } },
  'align-justify': { menuKey: 'menuJustify' },
  'pick-up-style': { menuKey: 'menuPickUpStyle', accelerator: { mac: 'Shift+Cmd+C' } },
  'apply-style': { menuKey: 'menuApplyStyle', accelerator: { mac: 'Shift+Cmd+V' } },
  'animation-painter': {
    menuKey: 'menuAnimationPainter',
    toggle: true,
    accelerator: { mac: 'Alt+Shift+Cmd+C' },
  },
  'slide-background': { menuKey: 'menuSlideBackground' },
  crop: { menuKey: 'menuCrop' },
  'format-object': { menuKey: 'menuFormatObject', accelerator: { mac: 'Shift+Cmd+1' } },

  'bring-to-front': { menuKey: 'menuBringToFront', accelerator: { mac: 'Shift+Cmd+F' } },
  'send-to-back': { menuKey: 'menuSendToBack', accelerator: { mac: 'Shift+Cmd+B' } },
  'bring-forward': { menuKey: 'menuBringForward', accelerator: { mac: 'Alt+Shift+Cmd+F' } },
  'send-backward': { menuKey: 'menuSendBackward', accelerator: { mac: 'Alt+Shift+Cmd+B' } },
  group: { menuKey: 'menuGroup', accelerator: { mac: 'Alt+Cmd+G' } },
  ungroup: { menuKey: 'menuUngroup', accelerator: { mac: 'Alt+Shift+Cmd+G' } },
  regroup: { menuKey: 'menuRegroup', accelerator: { mac: 'Alt+Cmd+J' } },
  'selection-pane': { menuKey: 'menuSelectionPane', accelerator: { mac: 'Alt+Cmd+U' } },
  'rotate-left': { menuKey: 'menuRotateLeft' },
  'rotate-right': { menuKey: 'menuRotateRight' },
  'flip-horizontal': { menuKey: 'menuFlipHorizontal' },
  'flip-vertical': { menuKey: 'menuFlipVertical' },
  'align-objects': { menuKey: 'menuAlignOrDistribute' },
  'align-to-slide': { menuKey: 'menuAlignToSlide', toggle: true },
  'align-selected-objects': { menuKey: 'menuAlignSelectedObjects', toggle: true },
  'reorder-objects': {},
  'reorder-overlapping-objects': {},
  'toggle-lock': {},

  // Draw > Eraser: the kind is the payload
  'ink-eraser': {},
  'ink-lasso': {},
  'hide-ink': {},
  // Delete All Ink: `slide` or `presentation`
  'delete-ink': {},

  spelling: { menuKey: 'menuSpelling' },
  thesaurus: { menuKey: 'menuThesaurus', accelerator: { mac: 'Ctrl+Alt+Cmd+R' } },
  translate: { menuKey: 'menuTranslate' },
  'proofing-language': { menuKey: 'menuSetProofingLanguage' },
  'autocorrect-options': { menuKey: 'menuAutoCorrectOptions' },

  'play-from-start': { menuKey: 'menuPlayFromStart', accelerator: { mac: 'Shift+Cmd+Enter' } },
  'play-from-current': { menuKey: 'menuPlayFromCurrent', accelerator: { mac: 'Cmd+Enter' } },
  'custom-shows': { menuKey: 'menuCustomShows' },
  'presenter-view': { menuKey: 'menuPresenterView' },
  'rehearse-timings': { menuKey: 'menuRehearseTimings' },
  'record-slide-show': { menuKey: 'menuRecordSlideShow' },
  'hide-slide': { menuKey: 'menuHideSlide', toggle: true },
  'set-up-show': { menuKey: 'menuSetUpShow' },

  'reset-slide': {},
  'preview-transition': {},
  'remove-all-sections': {},
  'collapse-sections': {},
  'expand-sections': {},

  'table-insert-row-above': {},
  'table-insert-row-below': {},
  'table-insert-col-left': {},
  'table-insert-col-right': {},
  'table-delete-row': {},
  'table-delete-col': {},
  'table-delete': {},
  'table-merge-cells': {},
  'table-split-cell': {},
  'table-cell-top': {},
  'table-cell-middle': {},
  'table-cell-bottom': {},
  // Cell Margins: the preset is the payload
  'table-cell-margins': {},
  'table-distribute-rows': {},
  'table-distribute-cols': {},
  'table-select': {},
  'table-view-gridlines': {},
} as const satisfies Record<string, CommandDef>

export type CommandId = keyof typeof COMMANDS

export function isCommandId(value: unknown): value is CommandId {
  return typeof value === 'string' && Object.hasOwn(COMMANDS, value)
}

export function acceleratorFor(id: CommandId, mac: boolean): string | undefined {
  const def: CommandDef = COMMANDS[id]
  const chord = def.accelerator
  if (typeof chord === 'string' || chord === undefined) return chord
  return mac ? chord.mac : chord.other
}

/** what the renderer tells the menu bar about its toggles */
export interface CommandMenuState {
  checked: CommandId[]
  /** commands that would do nothing now: an id, or `id:payload` for one pick of it */
  disabled?: string[]
}

const isCommandKey = (value: unknown): value is string =>
  typeof value === 'string' && isCommandId(value.split(':', 1)[0])

/** keeps only real command ids from a value that crossed the IPC boundary */
export function toCommandMenuState(value: unknown): CommandMenuState {
  const { checked, disabled } = (value ?? {}) as { checked?: unknown; disabled?: unknown }
  return {
    checked: Array.isArray(checked) ? checked.filter(isCommandId) : [],
    disabled: Array.isArray(disabled) ? disabled.filter(isCommandKey) : [],
  }
}
