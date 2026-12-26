/**
 * Every Docs command, whichever of the menu bar and the ribbon offers it: its
 * menu label key and accelerator live here once. A command without a menu key
 * has no menu item yet.
 */
export interface CommandDef {
  /** key into the main-process menu dictionary */
  menuKey?: string
  /** one chord for every platform, or a chord per platform; a platform left out has none */
  accelerator?: string | { mac?: string; other?: string }
  /** shown with a check mark that follows the renderer's state */
  toggle?: true
  /** Word has it and it is not built yet: listed in Word's place, shown nowhere */
  planned?: true
  /** carried out natively by the focused text target, never sent to the renderer */
  role?: 'cut' | 'copy' | 'paste' | 'pasteAndMatchStyle' | 'selectAll'
}

export const COMMANDS = {
  new: { menuKey: 'menuNewDoc', accelerator: 'CmdOrCtrl+N' },
  open: { menuKey: 'menuOpen', accelerator: 'CmdOrCtrl+O' },
  'open-path': {},
  save: { menuKey: 'menuSave', accelerator: 'CmdOrCtrl+S' },
  'save-as': { menuKey: 'menuSaveAs', accelerator: 'Shift+CmdOrCtrl+S' },
  'name-with-ai': {},
  undo: { menuKey: 'menuUndo', accelerator: 'CmdOrCtrl+Z' },
  redo: { menuKey: 'menuRedo', accelerator: 'Shift+CmdOrCtrl+Z' },
  // the menu shows it as Redo, Repeat or Can't Repeat, by what it would do
  repeat: { menuKey: 'menuCantRepeat', accelerator: 'CmdOrCtrl+Y' },
  cut: { menuKey: 'menuCut', role: 'cut' },
  copy: { menuKey: 'menuCopy', role: 'copy' },
  paste: { menuKey: 'menuPaste', role: 'paste' },
  // not built as a native role item: the main process arms the renderer's
  // plain-paste flag before running the role's own paste, so the editor
  // inserts the text literally instead of parsing it as Markdown (genoffice#2856).
  // The role still keeps the command out of the Customize Keyboard catalog
  // and out of the command ids sent to the renderer.
  'paste-match-style': { menuKey: 'menuPasteMatch', role: 'pasteAndMatchStyle' },
  'select-all': { menuKey: 'menuSelectAll', role: 'selectAll' },
  'zoom-in': { menuKey: 'menuZoomIn', accelerator: 'CmdOrCtrl+=' },
  'zoom-out': { menuKey: 'menuZoomOut', accelerator: 'CmdOrCtrl+-' },
  'zoom-100': { menuKey: 'menuZoom100', accelerator: 'CmdOrCtrl+0' },
  'zoom-set': {},
  'zoom-page-width': { menuKey: 'menuPageWidth' },
  'zoom-whole-page': { menuKey: 'menuWholePage' },
  'zoom-multi-page': { menuKey: 'menuMultiPage' },
  'header-footer': {},
  'edit-header-footer': {},
  'remove-header-footer': {},
  'page-number': {},
  'page-number-format': {},
  'page-number-remove': {},
  'ink-tool': {},
  'ink-clear': {},
  'view-print-layout': { menuKey: 'menuPrintLayout', toggle: true },
  'view-web-layout': { menuKey: 'menuWebLayout', toggle: true },
  'view-outline': { menuKey: 'menuOutline', toggle: true },
  'view-draft': { menuKey: 'menuDraft', toggle: true },
  'view-focus': { menuKey: 'menuFocus', toggle: true, accelerator: { mac: 'Ctrl+Shift+Cmd+F' } },
  'view-ribbon': { menuKey: 'menuRibbon', toggle: true, accelerator: { mac: 'Alt+Cmd+R' } },
  'view-thumbnails': { menuKey: 'menuThumbnail', toggle: true },
  'view-header-footer': { menuKey: 'menuHeaderFooter' },
  'view-footnotes': { menuKey: 'menuFootnotes' },
  'view-markup': { menuKey: 'menuMarkup', toggle: true },
  'view-reveal-formatting': { menuKey: 'menuRevealFormatting' },
  'view-mode': {},
  'read-mode': {},
  'page-preview': {},
  'zoom-dialog': { menuKey: 'menuZoomDialog' },
  'toggle-ruler': { menuKey: 'menuRuler', toggle: true },
  'toggle-grid': { menuKey: 'menuGridlines', toggle: true },
  'toggle-navigation': { menuKey: 'menuNavigation', toggle: true },
  'split-view': { menuKey: 'menuSplit', toggle: true },
  'new-window': {},
  'toggle-ai': { menuKey: 'menuAiSidebar', toggle: true },
  'toggle-dark': { menuKey: 'menuDarkMode', toggle: true },
  'insert-table': { menuKey: 'menuInsertTable' },
  'insert-image': { menuKey: 'menuInsertImage' },
  'insert-page-break': { menuKey: 'menuInsertPageBreak' },
  'insert-blank-page': {},
  'insert-chart': { menuKey: 'menuChart' },
  'insert-chart-bar': { menuKey: 'menuChartBar' },
  'insert-chart-area': { menuKey: 'menuChartArea' },
  'insert-chart-treemap': { menuKey: 'menuChartTreemap' },
  'insert-chart-sunburst': { menuKey: 'menuChartSunburst' },
  'insert-chart-histogram': { menuKey: 'menuChartHistogram' },
  'insert-chart-pareto': { menuKey: 'menuChartPareto' },
  'insert-chart-box-whisker': { menuKey: 'menuChartBoxWhisker' },
  'insert-chart-scatter': { menuKey: 'menuChartScatter' },
  'insert-chart-waterfall': { menuKey: 'menuChartWaterfall' },
  'insert-chart-funnel': { menuKey: 'menuChartFunnel' },
  'insert-chart-stock': { menuKey: 'menuChartStock' },
  'insert-chart-surface': { menuKey: 'menuChartSurface' },
  'insert-chart-radar': { menuKey: 'menuChartRadar' },
  'insert-footnote': {},
  'insert-footnote-dialog': { menuKey: 'menuFootnote' },
  'insert-icons': { menuKey: 'menuIcons' },
  'insert-icon': {},
  'insert-horizontal-line': {},
  'insert-caption': { menuKey: 'menuCaption' },
  'insert-index-tables': { menuKey: 'menuIndexAndTables' },
  'insert-watermark': { menuKey: 'menuWatermark' },
  'insert-page-numbers': { menuKey: 'menuPageNumbers' },
  'insert-vertical-text-box': { menuKey: 'menuVerticalTextBox' },
  'insert-autotext': { menuKey: 'menuAutoTextDialog' },
  'insert-autotext-new': { menuKey: 'menuAutoTextNew' },
  'insert-date-time': { menuKey: 'menuDateAndTime' },
  // Word embeds OLE objects here; an object Word could open cannot be made, so it holds its place
  'insert-object': { menuKey: 'menuObject', planned: true },
  'insert-file': { menuKey: 'menuInsertFile' },
  'insert-field-dialog': { menuKey: 'menuField' },
  'insert-advanced-symbol': { menuKey: 'menuAdvancedSymbol' },
  'insert-endnote': {},
  'insert-toc': {},
  'update-toc': {},
  'insert-citation': {},
  'insert-bibliography': {},
  'insert-index': {},
  'insert-cover-page': {},
  'remove-cover-page': {},
  'insert-table-grid': {},
  'insert-shape': {},
  'insert-text-box': {},
  'insert-wordart': {},
  'drop-cap': {},
  'insert-field': {},
  'insert-date-field': {},
  'insert-symbol': {},
  'insert-font-symbol': {},
  'insert-bookmark': { menuKey: 'menuBookmark' },
  'insert-cross-reference': { menuKey: 'menuCrossReference' },
  'insert-link': { menuKey: 'menuInsertLink', accelerator: 'CmdOrCtrl+K' },
  'insert-equation': { menuKey: 'menuInsertEquation', accelerator: { mac: 'Ctrl+=' } },
  'insert-comment': { menuKey: 'menuComment' },
  'tools-spelling': { menuKey: 'menuSpellingDialog', accelerator: 'Alt+CmdOrCtrl+L' },
  'toggle-spellcheck': {},
  // the same switch as toggle-spellcheck, ticked while checking is off, as Word words it
  'tools-hide-spelling': { menuKey: 'menuHideSpellingErrors', toggle: true },
  'tools-hide-grammar': { menuKey: 'menuHideGrammarErrors', toggle: true },
  'delete-comment': {},
  'comment-resolve': {},
  'comment-reply': {},
  'comment-edit': {},
  'comment-reopen': {},
  'delete-comments': {},
  'comment-previous': {},
  'comment-next': {},
  'show-comments': {},
  'show-versions': { menuKey: 'menuVersions' },
  'track-changes': {},
  'revision-display': {},
  'markup-filter': {},
  'balloon-mode': {},
  'track-changes-options': {},
  'tools-highlight-changes': { menuKey: 'menuHighlightChanges' },
  'format-document': { menuKey: 'menuDocument' },
  'accept-revision': {},
  'reject-revision': {},
  'revision-previous': {},
  'revision-next': {},
  'review-pane': { menuKey: 'menuReviewing', toggle: true },
  'compare-documents': { menuKey: 'menuCompareDocuments' },
  'protect-document': { menuKey: 'menuProtectDocument' },
  'tools-reset-ignored': { menuKey: 'menuResetIgnoredWords' },
  'tools-thesaurus': { menuKey: 'menuThesaurus', accelerator: { mac: 'Ctrl+Alt+Cmd+R' } },
  'tools-hyphenation': { menuKey: 'menuHyphenation' },
  'tools-translate-selection': { menuKey: 'menuTranslateSelection' },
  'tools-translate-document': { menuKey: 'menuTranslateDocument' },
  'tools-translation-language': { menuKey: 'menuSetTranslationLanguage' },
  'tools-language': { menuKey: 'menuLanguage' },
  'tools-combine-documents': { menuKey: 'menuCombineDocuments' },
  'tools-envelopes': { menuKey: 'menuEnvelopes' },
  'tools-labels': { menuKey: 'menuLabels' },
  'tools-style-organizer': { menuKey: 'menuOrganizer' },
  'tools-customize-keyboard': { menuKey: 'menuCustomizeKeyboard' },
  'font-dialog': { menuKey: 'menuFont', accelerator: 'CmdOrCtrl+D' },
  'format-text-effects': { menuKey: 'menuTextEffects' },
  'format-bullets-numbering': { menuKey: 'menuBulletsAndNumbering' },
  'format-borders-shading': { menuKey: 'menuBordersAndShading' },
  'format-columns': { menuKey: 'menuColumns' },
  'format-tabs': { menuKey: 'menuTabs' },
  'format-drop-cap': { menuKey: 'menuDropCap' },
  'format-text-direction': { menuKey: 'menuTextDirection' },
  'format-change-case': { menuKey: 'menuChangeCase' },
  'format-phonetic-guide': { menuKey: 'menuPhoneticGuide' },
  'format-enclose-characters': { menuKey: 'menuEncloseCharacters' },
  'format-horizontal-in-vertical': { menuKey: 'menuHorizontalInVertical' },
  'format-combine-characters': { menuKey: 'menuCombineCharacters' },
  'format-two-lines-in-one': { menuKey: 'menuTwoLinesInOne' },
  'format-fit-text': { menuKey: 'menuFitText' },
  'format-font-substitution': { menuKey: 'menuFontSubstitution' },
  'format-object': { menuKey: 'menuFormatObject', accelerator: { mac: 'Shift+Cmd+1' } },
  'format-equation-options': { menuKey: 'menuEquationOptions' },
  'format-selection-pane': { menuKey: 'menuSelectionPane', accelerator: { mac: 'Alt+Cmd+U' } },
  'paragraph-dialog': { menuKey: 'menuParagraph', accelerator: 'Alt+CmdOrCtrl+M' },
  bold: { menuKey: 'menuBold', accelerator: 'CmdOrCtrl+B' },
  italic: { menuKey: 'menuItalic', accelerator: 'CmdOrCtrl+I' },
  underline: { menuKey: 'menuUnderline', accelerator: 'CmdOrCtrl+U' },
  strikethrough: {},
  'all-caps': {},
  'small-caps': {},
  'double-underline': {},
  'word-underline': {},
  'hidden-text': {},
  subscript: {},
  superscript: {},
  'indent-decrease': {},
  'indent-increase': {},
  'show-marks': {},
  'font-family': {},
  'font-size': {},
  'font-color': {},
  highlight: {},
  'line-spacing': {},
  'space-before': {},
  'space-after': {},
  'paragraph-shading': {},
  'paragraph-borders': {},
  // on Word's other ribbon tabs and not built yet
  'insert-number': {},
  'view-arrange-all': { menuKey: 'menuArrangeAll' },
  // no Word counterpart: Word has no tab strip to return windows to
  'view-merge-windows': { menuKey: 'menuMergeAllWindows' },
  'design-paragraph-spacing': {},
  'design-custom-paragraph-spacing': {},
  'design-set-default': {},
  'design-style-set': {},
  'design-style-set-reset': {},
  'design-style-set-save': {},
  'design-style-set-delete': {},
  'layout-line-numbers': {},
  'layout-suppress-line-numbers': {},
  'layout-line-numbering-options': {},
  'arrange-align': {},
  'arrange-group': {},
  'toc-add-text': {},
  'footnote-next': {},
  'citations-pane': {},
  // the Zotero tab's own controls, beside Zotero's integration commands
  'zotero-quick-cite': {},
  'zotero-library': {},
  'zotero-auto-refresh': {},
  'insert-table-of-figures': {},
  'update-table-of-figures': {},
  'citation-style': {},
  'mark-index-entry': {},
  'index-automark': {},
  'update-index': {},
  'toa-mark-citation': {},
  'toa-insert': {},
  'toa-update': {},
  'mailings-start': {},
  'mailings-select-recipients': {},
  'mailings-edit-recipients': {},
  'mailings-filter-recipients': {},
  'mailings-rules': {},
  'mailings-update-labels': {},
  'mailings-preview-results': {},
  'mailings-find-recipient': {},
  'mailings-finish-merge': {},
  // on Word's Home tab and not built yet: they hold their place there, greyed out
  'character-border': {},
  'character-shading': {},
  sort: {},
  'align-distributed': {},
  'font-grow': {},
  'font-shrink': {},
  'change-case': {},
  'clear-formatting': { menuKey: 'menuClearFormatting' },
  bullets: {},
  'list-none': {},
  'list-level': {},
  'list-preset': {},
  'list-style': {},
  'list-style-add': {},
  'list-style-modify': {},
  'list-style-delete': {},
  'list-dialog': {},
  'apply-style': {},
  'ai-preset': {},
  'synonym-replace': {},
  'grammar-replace': {},
  'grammar-ignore': {},
  'grammar-dialog': {},
  // the right-click items on a misspelled word
  'spell-replace': {},
  'spell-ignore-once': {},
  'spell-ignore-all': {},
  'spell-add-word': {},
  'spell-autocorrect': {},
  // the right-click items on a note's text or its reference mark
  'note-goto': {},
  'note-convert': {},
  numbering: {},
  'direction-ltr': {},
  'direction-rtl': {},
  'paste-as': {},
  'styles-pane': {},
  'align-left': { menuKey: 'menuAlignLeft' },
  'align-center': { menuKey: 'menuAlignCenter' },
  'align-right': { menuKey: 'menuAlignRight' },
  'align-justify': { menuKey: 'menuAlignJustify' },
  'page-setup': { menuKey: 'menuPageSetup' },
  'document-theme': {},
  'theme-fonts': {},
  'theme-colors': {},
  'theme-reset': {},
  'theme-browse': {},
  'theme-save-current': {},
  'theme-custom-delete': {},
  'page-color': {},
  watermark: {},
  'page-border': {},
  'page-margins': {},
  'document-settings': {},
  'page-orientation': {},
  'page-size': {},
  'page-columns': {},
  'columns-settings': {},
  'insert-column-break': { menuKey: 'menuColumnBreak' },
  'insert-text-wrapping-break': {},
  'insert-section-break': {},
  'text-effects-preset': {},
  'shape-text-direction': {},
  'picture-graphics-fill': {},
  'picture-wrap': {},
  'picture-rotate': {},
  'picture-flip': {},
  'picture-replace': {},
  'picture-replace-icon': {},
  'picture-replace-clipboard': {},
  'picture-edit': {},
  'picture-position': {},
  'picture-alt-text': {},
  'picture-auto-crop': {},
  'picture-size-position': {},
  'arrange-order': {},
  find: { menuKey: 'menuFind', accelerator: 'CmdOrCtrl+F' },
  replace: { menuKey: 'menuReplace', accelerator: { mac: 'Shift+Cmd+H' } },
  // keys only: the caret and selection moves, word deletion and the clipboard keys Word has beside the usual ones
  'caret-move': {},
  'delete-word': {},
  'edit-text': {},
  // keys only, as in Word: the selection mode of F8, fields, outline levels, table ends, the Spike, Go Back
  'extend-selection': {},
  'field-lock': {},
  'field-unlink': {},
  'field-go': {},
  'outline-level': {},
  'outline-fold': {},
  // the triangle beside a heading and the right-click Expand/Collapse submenu
  'heading-collapse': {},
  'table-cell-go': {},
  spike: {},
  'go-back': {},
  // keys only, as in Word: Browse Next / Previous, sections, windows, the split pane, Outline levels, field braces
  browse: {},
  'section-go': {},
  'window-go': {},
  'close-pane': {},
  'outline-show': {},
  'field-insert-chars': {},
  // keys only, as in Word: Normal style, Link to Previous, Insert Merge Field, Mark Table of Contents Entry, Next Misspelling, Copy Text
  'style-normal': {},
  'hf-link-previous': {},
  'insert-merge-field': {},
  'mark-toc-entry': {},
  'spell-next': {},
  'copy-text': {},
  'edit-paste-special': { menuKey: 'menuPasteSpecial', accelerator: { mac: 'Ctrl+Cmd+V' } },
  'edit-clear-contents': { menuKey: 'menuClearContents' },
  'edit-find-next': { menuKey: 'menuFindNext', accelerator: { mac: 'Cmd+G' } },
  'edit-find-previous': { menuKey: 'menuFindPrevious', accelerator: { mac: 'Shift+Cmd+G' } },
  'edit-advanced-find': { menuKey: 'menuAdvancedFind' },
  'edit-links': { menuKey: 'menuLinks' },
  'edit-select-data': { menuKey: 'menuSelectData' },
  'edit-toggle-drawing': { menuKey: 'menuToggleDrawing', accelerator: { mac: 'Ctrl+Cmd+Z' } },
  'file-new-from-template': { menuKey: 'menuNewFromTemplate', accelerator: { mac: 'Shift+Cmd+P' } },
  'file-save-as-template': { menuKey: 'menuSaveAsTemplate' },
  'file-move': { menuKey: 'menuMove' },
  'file-rename': { menuKey: 'menuRename' },
  'file-always-read-only': { menuKey: 'menuAlwaysOpenReadOnly', toggle: true },
  'file-reduce-size': { menuKey: 'menuReduceFileSize' },
  'file-properties': { menuKey: 'menuProperties' },
  goto: { menuKey: 'menuGoTo', accelerator: { mac: 'Alt+Cmd+G', other: 'Ctrl+G' } },
  print: { menuKey: 'menuPrint', accelerator: 'CmdOrCtrl+P' },
  'export-pdf': { menuKey: 'menuExportPdf' },
  'export-html': { menuKey: 'menuExportHtml' },
  'export-markdown': { menuKey: 'menuExportMarkdown' },
  'export-images': { menuKey: 'menuExportImages' },
  'word-count': { menuKey: 'menuWordCount' },
  'autocorrect-options': { menuKey: 'menuAutoCorrect' },
  preferences: {},
  'table-insert-cells': { menuKey: 'menuTableCells' },
  'table-insert-rows-above': { menuKey: 'menuTableRowsAbove' },
  'table-insert-rows-below': { menuKey: 'menuTableRowsBelow' },
  'table-insert-cols-left': { menuKey: 'menuTableColsLeft' },
  'table-insert-cols-right': { menuKey: 'menuTableColsRight' },
  'table-delete-table': { menuKey: 'menuTableDeleteTable' },
  'table-delete-columns': { menuKey: 'menuTableDeleteColumns' },
  'table-delete-rows': { menuKey: 'menuTableDeleteRows', accelerator: { mac: 'Ctrl+Cmd+X' } },
  'table-delete-cells': { menuKey: 'menuTableCells' },
  'table-select-table': { menuKey: 'menuTableSelectTable' },
  'table-select-column': { menuKey: 'menuTableSelectColumn' },
  'table-select-row': { menuKey: 'menuTableSelectRow' },
  'table-select-cell': { menuKey: 'menuTableSelectCell' },
  'table-merge-cells': { menuKey: 'menuTableMergeCells' },
  'table-split-cells': { menuKey: 'menuTableSplitCells' },
  'table-split-table': { menuKey: 'menuTableSplitTable' },
  'table-autofit-contents': { menuKey: 'menuTableAutoFitContents' },
  'table-autofit-window': { menuKey: 'menuTableAutoFitWindow' },
  'table-autofit-fixed': { menuKey: 'menuTableFixedWidth' },
  'table-distribute-rows': { menuKey: 'menuTableDistributeRows' },
  'table-distribute-columns': { menuKey: 'menuTableDistributeColumns' },
  'table-repeat-header': { menuKey: 'menuTableRepeatHeader' },
  'convert-text-to-table': { menuKey: 'menuTableConvertTextToTable' },
  'table-convert-to-text': { menuKey: 'menuTableConvertTableToText' },
  'table-formula': { menuKey: 'menuTableFormula' },
  'table-gridlines': { menuKey: 'menuTableGridlines' },
  'table-properties': { menuKey: 'menuTableProperties' },
  'table-cell-align': {},
  'table-text-direction': {},
  'table-style': {},
  'table-look': {},
  'table-border-painter': {},
  'table-pen': {},
  'ai-proofread': { menuKey: 'menuAiProofread' },
  shortcuts: { menuKey: 'menuShortcuts', accelerator: 'CmdOrCtrl+/' },
} as const satisfies Record<string, CommandDef>

export type CommandId = keyof typeof COMMANDS

/** a payload that names "no value": no highlight, the automatic colour, no shading, no wrapping */
export const NONE = 'none'

/** commands the menu carries out itself through a native role */
export type RoleCommandId = {
  [K in CommandId]: (typeof COMMANDS)[K] extends { role: string } ? K : never
}[CommandId]

export function isPlanned(id: string): boolean {
  return Object.hasOwn(COMMANDS, id) && !!(COMMANDS as Record<string, CommandDef>)[id]!.planned
}

/** commands that are not built yet */
export type PlannedCommandId = {
  [K in CommandId]: (typeof COMMANDS)[K] extends { planned: true } ? K : never
}[CommandId]

/** commands sent to the renderer to run */
export type ActionCommandId = Exclude<CommandId, RoleCommandId | PlannedCommandId>

/** what the renderer tells the menu bar about its commands: which are checked, which unavailable */
export interface CommandMenuState {
  checked: CommandId[]
  disabled: CommandId[]
  /** what Edit > Repeat would do, which is also its label; absent when nothing */
  repeat?: RepeatMode
  /** the step Edit > Undo and Edit > Redo would take, as the menu names it ("Typing"); absent, the bare word */
  undoName?: string
  redoName?: string
}

export type RepeatMode = 'redo' | 'repeat'

const MENU_LABEL_MAX = 80

/** keeps only real command ids from a value that crossed the IPC boundary */
export function toCommandMenuState(value: unknown): CommandMenuState {
  const ids = (list: unknown): CommandId[] =>
    Array.isArray(list)
      ? list.filter((id): id is CommandId => typeof id === 'string' && Object.hasOwn(COMMANDS, id))
      : []
  const state = value as {
    checked?: unknown
    disabled?: unknown
    repeat?: unknown
    undoName?: unknown
    redoName?: unknown
  } | null
  const repeat = state?.repeat
  const label = (text: unknown): string | null =>
    typeof text === 'string' && text.trim() ? text.trim().slice(0, MENU_LABEL_MAX) : null
  const undoName = label(state?.undoName)
  const redoName = label(state?.redoName)
  return {
    checked: ids(state?.checked),
    disabled: ids(state?.disabled),
    ...(repeat === 'redo' || repeat === 'repeat' ? { repeat } : {}),
    ...(undoName ? { undoName } : {}),
    ...(redoName ? { redoName } : {}),
  }
}
