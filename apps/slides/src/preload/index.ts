import type { AiPanelPrefs } from '@genoffice/ui'
import { MEASUREMENT_UNIT_CHANNELS } from '@genoffice/ui/measurement'
import { contextBridge, ipcRenderer, webUtils } from 'electron'
import type { IpcRendererEvent } from 'electron'
import { toCommandMenuState, type CommandMenuState } from '../shared/commands'
import { CREATE_DOCUMENT_CHANNEL } from '../shared/create-document'
import type { PictureAlternates } from '../shared/picture-alternates'
import type { ProjectApi } from '@genoffice/project-store'
import type { SpeechMeasure } from '@genoffice/pptx-engine'
import { installDropOpenBridge } from '@genoffice/electron-utils/drop-open'
import type {
  DeckChange,
  AddChartOp,
  AddElementOp,
  InsertEquationOp,
  EquationPlace,
  ExternalPictureRequest,
  AiRunFailure,
  ApplyEditScriptOp,
  ApplyTxnOp,
  AddImageBytesOp,
  AddInkOp,
  AddMediaBytesOp,
  ReplacePictureBytesOp,
  AddModel3dOp,
  SetModel3dViewOp,
  AddSmartArtOp,
  ApplyThemeOp,
  ReplaceFontOp,
  SetThemeColorsOp,
  DeckPropertyChanges,
  ShowSetup,
  StoredCustomShow,
  AddBlankSlideOp,
  AddSlideOp,
  PasteSlideOp,
  RepasteSlideOp,
  CopySlidesOp,
  DeleteSlidesOp,
  DuplicateSlidesOp,
  MoveSlidesOp,
  SetSlidesHiddenOp,
  AddSlideWithLayoutOp,
  AddTableOp,
  HeaderFooterOp,
  PageHeaderFooter,
  SetLinkOp,
  AiSettings,
  CopyElementsOp,
  PasteElementsOp,
  DuplicateElementsOp,
  EditTableCellOp,
  EditTableStyleOp,
  EditChartOp,
  EditPictureSrcRectOp,
  EditPictureSrcRectsOp,
  EditPictureOpacityOp,
  GroupElementsOp,
  UngroupElementOp,
  UndoneTextOp,
  BatchEditTransformOp,
  SetTableColWidthOp,
  SetTableRowHeightOp,
  SetTableCellAnchorOp,
  SetTableCellMarginsOp,
  SetTableCellVertOp,
  DistributeTableOp,
  TableStructureIpcOp,
  TableMergeIpcOp,
  ReorderElementOp,
  EditGroupMemberOp,
  MoveObjectOp,
  RenameObjectOp,
  SetObjectOrderOp,
  SetObjectsLockedOp,
  SetViewSettingsOp,
  ViewGuide,
  FormatPictureOp,
  CompressPicturesOp,
  PictureTargetRef,
  SetAltTextOp,
  SetObjectsHiddenOp,
  SaveRecordingOp,
  FilmPictureOp,
  FilmSpeechOp,
  NarrationEdit,
  NarrationProgress,
  NarrationOwnVoice,
  NarrationVoiceOp,
  SetAdvanceTimesOp,
  SetAnimationsOp,
  SetSlideHiddenOp,
  SetTransitionOp,
  SetTransitionOptionsOp,
  SetTransitionSoundOp,
  SectionInfo,
  AddSectionOp,
  RenameSectionOp,
  RemoveSectionOp,
  RemoveSectionSlidesOp,
  MoveSectionOp,
  MoveSlideOp,
  AiStreamChunk,
  AiStreamRequest,
  AudienceNavAction,
  ShowInkEvent,
  ShowSyncState,
  DeleteElementOp,
  DeleteElementsOp,
  DesktopFilesApi,
  EditBackgroundOp,
  EditFillOp,
  EditFillImageOp,
  EditStrokeOp,
  FlipElementOp,
  EditTextOp,
  EditTransformOp,
  EditTransformMultiOp,
  EditConnectorEndpointsOp,
  SetShapeGeometryOp,
  SetElementFontOp,
  SetElementParagraphFormatOp,
  FindReplaceOp,
  SetSlideLayoutOp,
  SetSlideSizeOp,
  MasterEditTextOp,
  MasterSetPlaceholderOp,
  HandoutSetup,
  MasterViewKind,
  MasterEditTransformOp,
  MasterEditFillOp,
  MasterEditStrokeOp,
  MasterDeleteElementOp,
  MasterAddElementOp,
  ExportImagesOp,
  SavePictureOp,
  ExportPdfOp,
  VideoFileWrite,
  PrintSlidesOp,
  PrinterInfo,
  PrinterOption,
  MenuCommand,
  OpenResult,
  SlidesApi,
  AutoSaveDefault,
  UiTheme,
  SetEffectsOp,
  SetTextEffectsOp,
} from '../shared/ipc'

const api: SlidesApi = {
  getLanguage: () => ipcRenderer.invoke('app:get-language'),
  onLanguageChanged: (handler) => {
    const listener = (
      _event: IpcRendererEvent,
      lang: 'zh' | 'en' | 'ja' | 'ko' | 'fr' | 'de' | 'es' | 'th' | 'id' | 'ru' | 'ar',
    ) => handler(lang)
    ipcRenderer.on('app:language-changed', listener)
    return () => ipcRenderer.removeListener('app:language-changed', listener)
  },
  getTheme: () => ipcRenderer.invoke('app:get-theme'),
  onThemeChanged: (handler) => {
    const listener = (_event: IpcRendererEvent, theme: UiTheme) => handler(theme)
    ipcRenderer.on('app:theme-changed', listener)
    return () => ipcRenderer.removeListener('app:theme-changed', listener)
  },
  getMeasurementUnit: () => ipcRenderer.invoke(MEASUREMENT_UNIT_CHANNELS.get),
  onMeasurementUnitChanged: (handler) => {
    const listener = (_event: IpcRendererEvent, state: unknown) => handler(state)
    ipcRenderer.on(MEASUREMENT_UNIT_CHANNELS.changed, listener)
    return () => ipcRenderer.removeListener(MEASUREMENT_UNIT_CHANNELS.changed, listener)
  },
  getAutoSaveDefault: () => ipcRenderer.invoke('app:get-auto-save-default'),
  onAutoSaveDefaultChanged: (handler) => {
    const listener = (_event: IpcRendererEvent, value: AutoSaveDefault) => handler(value)
    ipcRenderer.on('app:auto-save-default-changed', listener)
    return () => ipcRenderer.removeListener('app:auto-save-default-changed', listener)
  },
  getAiPanelPrefs: () => ipcRenderer.invoke('app:get-ai-panel-prefs'),
  setAiPanelPrefs: (patch) => ipcRenderer.invoke('app:set-ai-panel-prefs', patch),
  onAiPanelPrefsChanged: (handler) => {
    const listener = (_event: IpcRendererEvent, prefs: AiPanelPrefs) => handler(prefs)
    ipcRenderer.on('app:ai-panel-prefs-changed', listener)
    return () => ipcRenderer.removeListener('app:ai-panel-prefs-changed', listener)
  },
  onChromePressed: (handler) => {
    const listener = () => handler()
    ipcRenderer.on('app:chrome-pressed', listener)
    return () => ipcRenderer.removeListener('app:chrome-pressed', listener)
  },
  setShowFullScreen: (on) => ipcRenderer.invoke('slides:show-fullscreen', on),
  privateFontFaces: () => ipcRenderer.invoke('slides:private-font-faces'),
  privateFontData: (id) => ipcRenderer.invoke('slides:private-font-data', id),
  fontCatalog: () => ipcRenderer.invoke('slides:font-catalog'),
  fontDownload: (family) => ipcRenderer.invoke('slides:font-download', family),
  fontInstallLocal: () => ipcRenderer.invoke('slides:font-install-local'),
  fontMissing: () => ipcRenderer.invoke('slides:font-missing'),
  onFontsChanged: (handler) => {
    const listener = () => handler()
    ipcRenderer.on('slides:fonts-changed', listener)
    return () => ipcRenderer.removeListener('slides:fonts-changed', listener)
  },
  openPptx: (fitWidthPx) => ipcRenderer.invoke('slides:open', fitWidthPx),
  openPptxPath: (path, fitWidthPx) => ipcRenderer.invoke('slides:open-path', path, fitWidthPx),
  consumePendingOpen: (fitWidthPx) => ipcRenderer.invoke('slides:consume-pending-open', fitWidthPx),
  consumeHeadlessExport: () => ipcRenderer.invoke('slides:consume-headless-export'),
  headlessExportDone: (result: { ok: boolean; error?: string }) =>
    ipcRenderer.send('slides:headless-export-done', result),
  newBlank: (fitWidthPx, size, grid) =>
    ipcRenderer.invoke('slides:new-blank', fitWidthPx, size, grid),
  landGeneratedPages: (
    pageMarkers: string[],
    fitWidthPx: number,
    mode?: 'replace' | 'append' | 'replace_at' | 'insert_at',
    atIndex?: number,
    deckName?: string,
  ) =>
    ipcRenderer.invoke(
      'slides:land-generated-pages',
      pageMarkers,
      fitWidthPx,
      mode,
      atIndex,
      deckName,
    ),
  imageThumbs: (urls: string[]) => ipcRenderer.invoke('slides:image-thumbs', urls),
  localGeneratePage: (op: {
    specJson: string
    size?: { cx: number; cy: number }
    style?: string
    imageAlternates?: PictureAlternates
  }) => ipcRenderer.invoke('slides:local-page-generate', op),
  localPageDraft: (op: {
    partial: string
    have: number
    fitWidthPx: number
    size?: { cx: number; cy: number }
    style?: string
  }) => ipcRenderer.invoke('slides:local-page-draft', op),
  editText: (op: EditTextOp) => ipcRenderer.invoke('slides:edit-text', op),
  keepUndoneText: (op: UndoneTextOp) => ipcRenderer.invoke('slides:keep-undone-text', op),
  setElementFont: (op: SetElementFontOp) => ipcRenderer.invoke('slides:set-element-font', op),
  setElementParagraphFormat: (op: SetElementParagraphFormatOp) =>
    ipcRenderer.invoke('slides:set-element-paragraph-format', op),
  findReplace: (op: FindReplaceOp) => ipcRenderer.invoke('slides:find-replace', op),
  setSlideLayout: (op: SetSlideLayoutOp) => ipcRenderer.invoke('slides:set-slide-layout', op),
  setSlideSize: (op: SetSlideSizeOp) => ipcRenderer.invoke('slides:set-slide-size', op),
  getSlideSize: () => ipcRenderer.invoke('slides:get-slide-size'),
  editTransform: (op: EditTransformOp) => ipcRenderer.invoke('slides:edit-transform', op),
  cancelTransformPreview: (op: { slideIndex: number }) =>
    ipcRenderer.invoke('slides:cancel-transform-preview', op),
  editTransformMulti: (op: EditTransformMultiOp) =>
    ipcRenderer.invoke('slides:edit-transform-multi', op),
  editConnectorEndpoints: (op: EditConnectorEndpointsOp) =>
    ipcRenderer.invoke('slides:edit-connector-endpoints', op),
  editPictureSrcRect: (op: EditPictureSrcRectOp) =>
    ipcRenderer.invoke('slides:edit-picture-src-rect', op),
  editPictureSrcRects: (op: EditPictureSrcRectsOp) =>
    ipcRenderer.invoke('slides:edit-picture-src-rects', op),
  editPictureOpacity: (op: EditPictureOpacityOp) =>
    ipcRenderer.invoke('slides:edit-picture-opacity', op),
  editImageFill: (op: EditFillImageOp) => ipcRenderer.invoke('slides:edit-image-fill', op),
  changeShape: (op: { slideIndex: number; sourceId: string; prst: string; groupId?: string }) =>
    ipcRenderer.invoke('slides:change-shape', op),
  setShapeAdjust: (op: {
    slideIndex: number
    sourceId: string
    adjust: Record<string, number>
    groupId?: string
    preview?: boolean
  }) => ipcRenderer.invoke('slides:set-shape-adjust', op),
  setShapeGeometry: (op: SetShapeGeometryOp) => ipcRenderer.invoke('slides:set-shape-geometry', op),
  setTextAnchor: (op: {
    slideIndex: number
    sourceId: string
    sourceIds?: string[]
    members?: Array<{ sourceId: string; groupId: string }>
    anchor: 'top' | 'middle' | 'bottom'
  }) => ipcRenderer.invoke('slides:set-text-anchor', op),
  setTextBodyProps: (op: {
    slideIndex: number
    sourceId: string
    groupId?: string
    targets?: Array<{ sourceId: string; groupId?: string }>
    props: {
      vert?: 'horz' | 'eaVert' | 'vert' | 'vert270' | 'wordArtVert'
      autofit?: 'none' | 'shrink' | 'resize'
      insets?: Partial<{ l: number; t: number; r: number; b: number }>
      wrap?: boolean
      numCol?: number
      /** Gap between columns (EMU) */
      spcCol?: number
    }
  }) => ipcRenderer.invoke('slides:set-text-body-props', op),
  setEffects: (op: SetEffectsOp) => ipcRenderer.invoke('slides:set-effects', op),
  setTextEffects: (op: SetTextEffectsOp) => ipcRenderer.invoke('slides:set-text-effects', op),
  mergeShapes: (op) => ipcRenderer.invoke('slides:merge-shapes', op),
  convertToSmartArt: (op) => ipcRenderer.invoke('slides:convert-to-smartart', op),
  rerouteConnectors: (op) => ipcRenderer.invoke('slides:reroute-connectors', op),
  clipboardContents: () => ipcRenderer.invoke('slides:clipboard-contents'),
  clipboardExternal: (only) => ipcRenderer.invoke('slides:clipboard-external', only),
  groupElements: (op: GroupElementsOp) => ipcRenderer.invoke('slides:group-elements', op),
  ungroupElement: (op: UngroupElementOp) => ipcRenderer.invoke('slides:ungroup-element', op),
  batchEditTransform: (op: BatchEditTransformOp) =>
    ipcRenderer.invoke('slides:batch-edit-transform', op),
  getRenderSlides: () => ipcRenderer.invoke('slides:get-render-slides'),
  addElement: (op: AddElementOp) => ipcRenderer.invoke('slides:add-element', op),
  insertEquation: (op: InsertEquationOp) => ipcRenderer.invoke('slides:insert-equation', op),
  equationLatex: (
    slideIndex: number,
    sourceId: string,
    para: number,
    run: number,
    where?: EquationPlace,
  ) => ipcRenderer.invoke('slides:equation-latex', slideIndex, sourceId, para, run, where),
  deleteElement: (op: DeleteElementOp) => ipcRenderer.invoke('slides:delete-element', op),
  deleteElements: (op: DeleteElementsOp) => ipcRenderer.invoke('slides:delete-elements', op),
  addSlide: (op: AddSlideOp) => ipcRenderer.invoke('slides:add-slide', op),
  addBlankSlide: (op: AddBlankSlideOp) => ipcRenderer.invoke('slides:add-blank-slide', op),
  addSlideWithLayout: (op: AddSlideWithLayoutOp) =>
    ipcRenderer.invoke('slides:add-slide-with-layout', op),
  getLayouts: () => ipcRenderer.invoke('slides:get-layouts'),
  masterEnter: (fitWidthPx: number, view?: MasterViewKind) =>
    ipcRenderer.invoke('slides:master-enter', fitWidthPx, view),
  masterSetPlaceholder: (op: MasterSetPlaceholderOp) =>
    ipcRenderer.invoke('slides:master-set-placeholder', op),
  notesPageFrames: () => ipcRenderer.invoke('slides:notes-page-frames'),
  notesPageTexts: (slideIndexes: number[]) =>
    ipcRenderer.invoke('slides:notes-page-texts', slideIndexes),
  handoutPageTexts: (pages: number) => ipcRenderer.invoke('slides:handout-page-texts', pages),
  handoutSetup: () => ipcRenderer.invoke('slides:handout-setup'),
  masterSetHandoutSetup: (op: Pick<HandoutSetup, 'orientation'>) =>
    ipcRenderer.invoke('slides:master-set-handout-setup', op),
  masterOpen: (partPath: string) => ipcRenderer.invoke('slides:master-open', partPath),
  masterClose: () => ipcRenderer.invoke('slides:master-close'),
  masterEditText: (op: MasterEditTextOp) => ipcRenderer.invoke('slides:master-edit-text', op),
  masterEditTransform: (op: MasterEditTransformOp) =>
    ipcRenderer.invoke('slides:master-edit-transform', op),
  masterEditFill: (op: MasterEditFillOp) => ipcRenderer.invoke('slides:master-edit-fill', op),
  masterEditStroke: (op: MasterEditStrokeOp) => ipcRenderer.invoke('slides:master-edit-stroke', op),
  masterDeleteElement: (op: MasterDeleteElementOp) =>
    ipcRenderer.invoke('slides:master-delete-element', op),
  masterAddElement: (op: MasterAddElementOp) => ipcRenderer.invoke('slides:master-add-element', op),
  editFill: (op: EditFillOp) => ipcRenderer.invoke('slides:edit-fill', op),
  editStroke: (op: EditStrokeOp) => ipcRenderer.invoke('slides:edit-stroke', op),
  flipElements: (op: FlipElementOp) => ipcRenderer.invoke('slides:flip-elements', op),
  editBackground: (op: EditBackgroundOp) => ipcRenderer.invoke('slides:edit-background', op),
  pickPictureFile: () => ipcRenderer.invoke('slides:pick-picture-file'),
  insertImage: (slideIndex: number, fitWidthPx: number) =>
    ipcRenderer.invoke('slides:insert-image', slideIndex, fitWidthPx),
  copySlides: (op: CopySlidesOp) => ipcRenderer.invoke('slides:copy-slides', op),
  pasteSlide: (op: PasteSlideOp) => ipcRenderer.invoke('slides:paste-slide', op),
  repasteSlide: (op: RepasteSlideOp) => ipcRenderer.invoke('slides:repaste-slide', op),
  reusePick: (fitWidthPx) => ipcRenderer.invoke('slides:reuse-pick', fitWidthPx),
  reuseInsert: (op) => ipcRenderer.invoke('slides:reuse-insert', op),
  reuseClose: () => ipcRenderer.invoke('slides:reuse-close'),
  importOutline: (op) => ipcRenderer.invoke('slides:import-outline', op),
  hasSlideClipboard: () => ipcRenderer.invoke('slides:has-slide-clipboard'),
  clipboardProbe: () => ipcRenderer.invoke('slides:clipboard-probe'),
  deleteSlide: (slideIndex: number) => ipcRenderer.invoke('slides:delete-slide', slideIndex),
  deleteSlides: (op: DeleteSlidesOp) => ipcRenderer.invoke('slides:delete-slides', op),
  duplicateSlides: (op: DuplicateSlidesOp) => ipcRenderer.invoke('slides:duplicate-slides', op),
  reorderElement: (op: ReorderElementOp) => ipcRenderer.invoke('slides:reorder-element', op),
  listObjects: (slideIndex: number) => ipcRenderer.invoke('slides:list-objects', slideIndex),
  setObjectsHidden: (op: SetObjectsHiddenOp) => ipcRenderer.invoke('slides:set-objects-hidden', op),
  renameObject: (op: RenameObjectOp) => ipcRenderer.invoke('slides:rename-object', op),
  setObjectsLocked: (op: SetObjectsLockedOp) => ipcRenderer.invoke('slides:set-objects-locked', op),
  moveObject: (op: MoveObjectOp) => ipcRenderer.invoke('slides:move-object', op),
  editGroupMember: (op: EditGroupMemberOp) => ipcRenderer.invoke('slides:edit-group-member', op),
  setObjectOrder: (op: SetObjectOrderOp) => ipcRenderer.invoke('slides:set-object-order', op),
  getViewSettings: () => ipcRenderer.invoke('slides:get-view-settings'),
  setViewSettings: (op: SetViewSettingsOp) => ipcRenderer.invoke('slides:set-view-settings', op),
  masterGuides: () => ipcRenderer.invoke('slides:master-guides'),
  masterSetGuides: (guides: ViewGuide[]) => ipcRenderer.invoke('slides:master-set-guides', guides),
  inheritedGuides: (of: number | string) => ipcRenderer.invoke('slides:inherited-guides', of),
  formatPicture: (op: FormatPictureOp) => ipcRenderer.invoke('slides:format-picture', op),
  pictureEffectSource: (op: PictureTargetRef) =>
    ipcRenderer.invoke('slides:picture-effect-source', op),
  compressPictures: (op: CompressPicturesOp) => ipcRenderer.invoke('slides:compress-pictures', op),
  getAltText: (op: { slideIndex: number; sourceId: string }) =>
    ipcRenderer.invoke('slides:get-alt-text', op),
  setAltText: (op: SetAltTextOp) => ipcRenderer.invoke('slides:set-alt-text', op),
  editTableCell: (op: EditTableCellOp) => ipcRenderer.invoke('slides:edit-table-cell', op),
  tableStructure: (op: TableStructureIpcOp) => ipcRenderer.invoke('slides:table-structure', op),
  tableMerge: (op: TableMergeIpcOp) => ipcRenderer.invoke('slides:table-merge', op),
  setTableColWidth: (op: SetTableColWidthOp) =>
    ipcRenderer.invoke('slides:set-table-col-width', op),
  setTableRowHeight: (op: SetTableRowHeightOp) =>
    ipcRenderer.invoke('slides:set-table-row-height', op),
  distributeTable: (op: DistributeTableOp) => ipcRenderer.invoke('slides:distribute-table', op),
  setTableCellAnchor: (op: SetTableCellAnchorOp) =>
    ipcRenderer.invoke('slides:set-table-cell-anchor', op),
  setTableCellMargins: (op: SetTableCellMarginsOp) =>
    ipcRenderer.invoke('slides:set-table-cell-margins', op),
  setTableCellVert: (op: SetTableCellVertOp) =>
    ipcRenderer.invoke('slides:set-table-cell-vert', op),
  editTableStyle: (op: EditTableStyleOp) => ipcRenderer.invoke('slides:edit-table-style', op),
  editChart: (op: EditChartOp) => ipcRenderer.invoke('slides:edit-chart', op),
  getChartColorSchemes: () => ipcRenderer.invoke('slides:chart-color-schemes'),
  getChartData: (slideIndex: number, sourceId: string, groupId?: string) =>
    ipcRenderer.invoke('slides:get-chart-data', slideIndex, sourceId, groupId),
  copyElements: (op: CopyElementsOp) => ipcRenderer.invoke('slides:copy-elements', op),
  copyElementsImage: (clipboardToken: string, pngBase64: string) =>
    ipcRenderer.invoke('slides:copy-elements-image', clipboardToken, pngBase64),
  pasteElements: (op: PasteElementsOp) => ipcRenderer.invoke('slides:paste-elements', op),
  duplicateElements: (op: DuplicateElementsOp) =>
    ipcRenderer.invoke('slides:duplicate-elements', op),
  addTable: (op: AddTableOp) => ipcRenderer.invoke('slides:add-table', op),
  addInk: (op: AddInkOp) => ipcRenderer.invoke('slides:add-ink', op),
  addChart: (op: AddChartOp) => ipcRenderer.invoke('slides:add-chart', op),
  addSmartArt: (op: AddSmartArtOp) => ipcRenderer.invoke('slides:add-smartart', op),
  smartArtEdit: (op) => ipcRenderer.invoke('slides:smartart-edit', op),
  addImageBytes: (op: AddImageBytesOp) => ipcRenderer.invoke('slides:add-image-bytes', op),
  replacePictureBytes: (op: ReplacePictureBytesOp) =>
    ipcRenderer.invoke('slides:replace-picture-bytes', op),
  insertMedia: (slideIndex: number, kind: 'video' | 'audio', fitWidthPx: number) =>
    ipcRenderer.invoke('slides:insert-media', slideIndex, kind, fitWidthPx),
  addMediaBytes: (op: AddMediaBytesOp) => ipcRenderer.invoke('slides:add-media-bytes', op),
  getMediaData: (slideIndex: number, sourceId: string) =>
    ipcRenderer.invoke('slides:media-data', slideIndex, sourceId),
  pickModel3d: () => ipcRenderer.invoke('slides:pick-model3d'),
  addModel3d: (op: AddModel3dOp) => ipcRenderer.invoke('slides:add-model3d', op),
  getModel3dData: (slideIndex: number, sourceId: string) =>
    ipcRenderer.invoke('slides:model3d-data', slideIndex, sourceId),
  setModel3dView: (op: SetModel3dViewOp) => ipcRenderer.invoke('slides:set-model3d-view', op),
  setLink: (op: SetLinkOp) => ipcRenderer.invoke('slides:set-link', op),
  getLink: (slideIndex: number, sourceId: string) =>
    ipcRenderer.invoke('slides:get-link', slideIndex, sourceId),
  getSlideLinks: (slideIndex: number) => ipcRenderer.invoke('slides:get-slide-links', slideIndex),
  getActions: (slideIndex, sourceId, groupId) =>
    ipcRenderer.invoke('slides:get-actions', slideIndex, sourceId, groupId),
  setActions: (op) => ipcRenderer.invoke('slides:set-actions', op),
  getSlideActions: (slideIndex) => ipcRenderer.invoke('slides:get-slide-actions', slideIndex),
  getActionSoundUrl: (slideIndex, rId) =>
    ipcRenderer.invoke('slides:get-action-sound-url', slideIndex, rId),
  pickObjectFile: () => ipcRenderer.invoke('slides:pick-object-file'),
  insertObject: (op) => ipcRenderer.invoke('slides:insert-object', op),
  openObject: (slideIndex, sourceId, labels) =>
    ipcRenderer.invoke('slides:open-object', slideIndex, sourceId, labels),
  replaceInk: (op) => ipcRenderer.invoke('slides:replace-ink', op),
  addInkToSlides: (op) => ipcRenderer.invoke('slides:add-ink-to-slides', op),
  deleteInk: (targets) => ipcRenderer.invoke('slides:delete-ink', targets),
  screenSources: () => ipcRenderer.invoke('slides:screen-sources'),
  captureScreenSource: (op) => ipcRenderer.invoke('slides:capture-screen-source', op),
  getRunLinks: (slideIndex: number) => ipcRenderer.invoke('slides:get-run-links', slideIndex),
  applyHeaderFooter: (op: HeaderFooterOp) => ipcRenderer.invoke('slides:apply-header-footer', op),
  getPageHeaderFooter: () => ipcRenderer.invoke('slides:get-page-header-footer'),
  applyPageHeaderFooter: (settings: PageHeaderFooter) =>
    ipcRenderer.invoke('slides:apply-page-header-footer', settings),
  getHeaderFooter: (slideIndex: number) =>
    ipcRenderer.invoke('slides:get-header-footer', slideIndex),
  applyTheme: (op: ApplyThemeOp) => ipcRenderer.invoke('slides:apply-theme', op),
  listReplaceableFonts: () => ipcRenderer.invoke('slides:list-replaceable-fonts'),
  replaceFont: (op: ReplaceFontOp) => ipcRenderer.invoke('slides:replace-font', op),
  getThemeColors: () => ipcRenderer.invoke('slides:get-theme-colors'),
  getThemePalette: (slideIndex: number) =>
    ipcRenderer.invoke('slides:get-theme-palette', slideIndex),
  setThemeColors: (op: SetThemeColorsOp) => ipcRenderer.invoke('slides:set-theme-colors', op),
  saveAsTemplate: (defaultName: string, previewPng?: string) =>
    ipcRenderer.invoke('slides:save-as-template', defaultName, previewPng),
  newFromTemplate: (fitWidthPx: number, fromGallery?: string) =>
    ipcRenderer.invoke('slides:new-from-template', fitWidthPx, fromGallery),
  listTemplates: () => ipcRenderer.invoke('slides:list-templates'),
  getProperties: () => ipcRenderer.invoke('slides:get-properties'),
  setProperties: (changes: DeckPropertyChanges) =>
    ipcRenderer.invoke('slides:set-properties', changes),
  getReadOnly: () => ipcRenderer.invoke('slides:get-read-only'),
  setReadOnlyRecommended: (on: boolean) =>
    ipcRenderer.invoke('slides:set-read-only-recommended', on),
  setReadOnly: (on: boolean) => ipcRenderer.invoke('slides:set-read-only', on),
  renameFile: (name: string) => ipcRenderer.invoke('slides:rename-file', name),
  moveFile: () => ipcRenderer.invoke('slides:move-file'),
  setSpellLanguages: (langs: string[] | null) =>
    ipcRenderer.invoke('slides:set-spell-languages', langs),
  getShowSetup: () => ipcRenderer.invoke('slides:get-show-setup'),
  setShowSetup: (setup: ShowSetup) => ipcRenderer.invoke('slides:set-show-setup', setup),
  getCustomShows: () => ipcRenderer.invoke('slides:get-custom-shows'),
  setCustomShows: (shows: StoredCustomShow[]) =>
    ipcRenderer.invoke('slides:set-custom-shows', shows),
  setTransition: (op: SetTransitionOp) => ipcRenderer.invoke('slides:set-transition', op),
  getTransition: (slideIndex: number) => ipcRenderer.invoke('slides:get-transition', slideIndex),
  getTransitionInfo: (slideIndex: number, show?: true) =>
    ipcRenderer.invoke('slides:get-transition-info', slideIndex, show),
  setTransitionOptions: (op: SetTransitionOptionsOp) =>
    ipcRenderer.invoke('slides:set-transition-options', op),
  applyTransitionToAll: (slideIndex: number) =>
    ipcRenderer.invoke('slides:apply-transition-to-all', slideIndex),
  setTransitionSound: (op: SetTransitionSoundOp) =>
    ipcRenderer.invoke('slides:set-transition-sound', op),
  pickSoundFile: (title: string) => ipcRenderer.invoke('slides:pick-sound-file', title),
  pickActionFile: (kind, labels) => ipcRenderer.invoke('slides:pick-action-file', kind, labels),
  openActionFile: (target, labels) => ipcRenderer.invoke('slides:open-action-file', target, labels),
  openLinkedDeck: (link, labels) => ipcRenderer.invoke('slides:open-linked-deck', link, labels),
  activateLinkedDeck: () => ipcRenderer.invoke('slides:activate-linked-deck'),
  closeLinkedDeck: (pendingOnly) => ipcRenderer.invoke('slides:close-linked-deck', pendingOnly),
  keepLinkedDeckInk: (op) => ipcRenderer.invoke('slides:keep-linked-deck-ink', op),
  getLinkedDeckSlides: () => ipcRenderer.invoke('slides:linked-deck-slides'),
  getTransitionSoundUrl: (slideIndex: number) =>
    ipcRenderer.invoke('slides:get-transition-sound-url', slideIndex),
  getEffectSoundUrl: (slideIndex: number, rId: string) =>
    ipcRenderer.invoke('slides:get-effect-sound-url', slideIndex, rId),
  getShowTiming: (slideIndex: number) => ipcRenderer.invoke('slides:get-show-timing', slideIndex),
  setAdvanceTimes: (op: SetAdvanceTimesOp) => ipcRenderer.invoke('slides:set-advance-times', op),
  saveRecording: (op: SaveRecordingOp) => ipcRenderer.invoke('slides:save-recording', op),
  clearNarration: (slideIndexes: number[]) =>
    ipcRenderer.invoke('slides:clear-narration', slideIndexes),
  microphoneAccess: () => ipcRenderer.invoke('slides:microphone-access'),
  getNarration: (slideIndex: number) => ipcRenderer.invoke('slides:narration-get', slideIndex),
  getNarrationOverview: () => ipcRenderer.invoke('slides:narration-overview'),
  setNarration: (edits: NarrationEdit[]) => ipcRenderer.invoke('slides:narration-set', edits),
  narrationAvailable: () => ipcRenderer.invoke('slides:narration-available'),
  narrationVoices: () => ipcRenderer.invoke('slides:narration-voices'),
  narrationVoiceSample: (voice: string) =>
    ipcRenderer.invoke('slides:narration-voice-sample', voice),
  reportVideoGenerate: (kind: 'narrated' | 'film') =>
    ipcRenderer.send('slides:video-generate', kind),
  filmSpeech: (op: FilmSpeechOp) => ipcRenderer.invoke('slides:film-speech', op),
  filmPicture: (op: FilmPictureOp) => ipcRenderer.invoke('slides:film-picture', op),
  filmCanPicture: () => ipcRenderer.invoke('slides:film-can-picture'),
  filmCancel: () => ipcRenderer.invoke('slides:film-cancel'),
  narrationOwnVoice: () => ipcRenderer.invoke('slides:narration-own-voice'),
  onNarrationOwnVoice: (handler: (state: NarrationOwnVoice) => void) => {
    const listener = (_e: IpcRendererEvent, state: NarrationOwnVoice) => handler(state)
    ipcRenderer.on('slides:narration-own-voice-changed', listener)
    return () => ipcRenderer.removeListener('slides:narration-own-voice-changed', listener)
  },
  openOwnVoiceSettings: () => ipcRenderer.invoke('slides:narration-own-voice-settings'),
  narrationAudio: (slideIndex: number) => ipcRenderer.invoke('slides:narration-audio', slideIndex),
  voiceNarration: (op: NarrationVoiceOp) => ipcRenderer.invoke('slides:narration-voice', op),
  cancelNarrationVoice: () => ipcRenderer.invoke('slides:narration-voice-cancel'),
  onNarrationProgress: (handler: (p: NarrationProgress) => void) => {
    const listener = (_e: IpcRendererEvent, p: NarrationProgress) => handler(p)
    ipcRenderer.on('slides:narration-progress', listener)
    return () => ipcRenderer.removeListener('slides:narration-progress', listener)
  },
  onNarrationLevel: (measure: (mp3: Uint8Array) => Promise<SpeechMeasure | null>) => {
    const listener = (_e: IpcRendererEvent, id: number, mp3: Uint8Array) =>
      void measure(mp3)
        .catch(() => null)
        .then((heard) => ipcRenderer.send('slides:narration-level-result', id, heard))
    ipcRenderer.on('slides:narration-level', listener)
    return () => ipcRenderer.removeListener('slides:narration-level', listener)
  },
  getAnimations: (slideIndex: number, show?: true) =>
    ipcRenderer.invoke('slides:get-animations', slideIndex, show),
  getShapeKeys: (slideIndex: number, show?: true) =>
    ipcRenderer.invoke('slides:get-shape-keys', slideIndex, show),
  setAnimations: (op: SetAnimationsOp) => ipcRenderer.invoke('slides:set-animations', op),
  setSlideHidden: (op: SetSlideHiddenOp) => ipcRenderer.invoke('slides:set-hidden', op),
  setSlidesHidden: (op: SetSlidesHiddenOp) => ipcRenderer.invoke('slides:set-slides-hidden', op),
  getSections: () => ipcRenderer.invoke('slides:get-sections'),
  setSections: (sections: SectionInfo[]) => ipcRenderer.invoke('slides:set-sections', sections),
  addSection: (op: AddSectionOp) => ipcRenderer.invoke('slides:add-section', op),
  renameSection: (op: RenameSectionOp) => ipcRenderer.invoke('slides:rename-section', op),
  removeSection: (op: RemoveSectionOp) => ipcRenderer.invoke('slides:remove-section', op),
  removeSectionSlides: (op: RemoveSectionSlidesOp) =>
    ipcRenderer.invoke('slides:remove-section-slides', op),
  moveSection: (op: MoveSectionOp) => ipcRenderer.invoke('slides:move-section', op),
  moveSlide: (op: MoveSlideOp) => ipcRenderer.invoke('slides:move-slide', op),
  moveSlides: (op: MoveSlidesOp) => ipcRenderer.invoke('slides:move-slides', op),
  getNotes: (slideIndex: number) => ipcRenderer.invoke('slides:get-notes', slideIndex),
  getNotesEquations: (slideIndex: number) =>
    ipcRenderer.invoke('slides:get-notes-equations', slideIndex),
  setNotes: (op) => ipcRenderer.invoke('slides:set-notes', op),
  getComments: (slideIndex: number) => ipcRenderer.invoke('slides:get-comments', slideIndex),
  addComment: (op) => ipcRenderer.invoke('slides:add-comment', op),
  deleteComment: (op) => ipcRenderer.invoke('slides:delete-comment', op),
  nativeClipboard: (op) => ipcRenderer.invoke('slides:native-clipboard', op),
  showCharacterViewer: () => ipcRenderer.invoke('slides:show-character-viewer'),
  beginHistoryBatch: () => ipcRenderer.invoke('slides:history-batch-begin'),
  endHistoryBatch: () => ipcRenderer.invoke('slides:history-batch-end'),
  applyEditScript: (op: ApplyEditScriptOp) => ipcRenderer.invoke('slides:apply-edit-script', op),
  applyTxn: (op: ApplyTxnOp) => ipcRenderer.invoke('slides:apply-txn', op),
  aiSnapshotRestore: (id: number) => ipcRenderer.invoke('slides:ai-snapshot-restore', id),
  undo: () => ipcRenderer.invoke('slides:undo'),
  redo: () => ipcRenderer.invoke('slides:redo'),
  pickExportDir: () => ipcRenderer.invoke('slides:pick-export-dir'),
  exportImages: (op: ExportImagesOp) => ipcRenderer.invoke('slides:export-images', op),
  pickExportPdfPath: (defaultName: string) =>
    ipcRenderer.invoke('slides:pick-export-pdf-path', defaultName),
  pickExportVideoPath: (defaultName: string) =>
    ipcRenderer.invoke('slides:pick-export-video-path', defaultName),
  videoFileOpen: (path: string) => ipcRenderer.invoke('slides:video-file-open', path),
  videoFileWrite: (op: VideoFileWrite) => ipcRenderer.invoke('slides:video-file-write', op),
  videoFileClose: (id: number, discard: boolean) =>
    ipcRenderer.invoke('slides:video-file-close', id, discard),
  savePicture: (op: SavePictureOp) => ipcRenderer.invoke('slides:save-picture', op),
  exportPdf: (op: ExportPdfOp) => ipcRenderer.invoke('slides:export-pdf', op),
  printSlides: (op: PrintSlidesOp) => ipcRenderer.invoke('slides:print', op),
  listPrinters: async () => {
    const result: unknown = await ipcRenderer.invoke('slides:printers')
    if (!Array.isArray(result)) throw new Error('Invalid printers response.')
    return result.map((entry): PrinterInfo => {
      if (
        typeof entry !== 'object' ||
        entry === null ||
        typeof (entry as Record<string, unknown>).name !== 'string' ||
        typeof (entry as Record<string, unknown>).displayName !== 'string'
      ) {
        throw new Error('Invalid printers entry.')
      }
      const { name, displayName } = entry as Record<string, string>
      return { name, displayName }
    })
  },
  printerOptions: async (queue: string) => {
    const result: unknown = await ipcRenderer.invoke('slides:printer-options', queue)
    if (!Array.isArray(result)) throw new Error('Invalid printer-options response.')
    return result.map((entry): PrinterOption => {
      const shape = entry as Record<string, unknown>
      if (
        typeof entry !== 'object' ||
        entry === null ||
        typeof shape.name !== 'string' ||
        typeof shape.translation !== 'string' ||
        !Array.isArray(shape.values) ||
        !shape.values.every((v) => typeof v === 'string')
      ) {
        throw new Error('Invalid printer-option entry.')
      }
      return {
        name: shape.name,
        translation: shape.translation,
        values: shape.values,
        ...(typeof shape.defaultValue === 'string' ? { defaultValue: shape.defaultValue } : {}),
      }
    })
  },
  save: () => ipcRenderer.invoke('slides:save'),
  saveAs: (defaultName: string) => ipcRenderer.invoke('slides:save-as', defaultName),
  onCloseSaveRequest: (handler: () => void) => {
    const listener = () => handler()
    ipcRenderer.on('slides:close-save-request', listener)
    return () => ipcRenderer.removeListener('slides:close-save-request', listener)
  },
  onHistoryChanged: (handler: (state: { canUndo: boolean; canRedo: boolean }) => void) => {
    const listener = (_e: IpcRendererEvent, state: { canUndo: boolean; canRedo: boolean }) =>
      handler(state)
    ipcRenderer.on('slides:history-changed', listener)
    return () => ipcRenderer.removeListener('slides:history-changed', listener)
  },
  onDeckChanged: (handler: (state: DeckChange) => void) => {
    const listener = (_e: IpcRendererEvent, state: DeckChange) => handler(state)
    ipcRenderer.on('slides:deck-changed', listener)
    return () => ipcRenderer.removeListener('slides:deck-changed', listener)
  },
  reportCloseSaveResult: (ok: boolean) => ipcRenderer.send('slides:close-save-result', ok === true),
  setAutoSavePref: (on: boolean) => ipcRenderer.send('slides:autosave-pref', on === true),
  isDirty: () => ipcRenderer.invoke('slides:is-dirty'),
  getRecentFiles: () => ipcRenderer.invoke('slides:recent'),
  onMenuCommand: (handler: (command: MenuCommand, payload?: string, viaKey?: boolean) => void) => {
    const listener = (_e: IpcRendererEvent, cmd: MenuCommand, payload?: string, viaKey?: boolean) =>
      handler(
        cmd,
        typeof payload === 'string' ? payload : undefined,
        typeof viaKey === 'boolean' ? viaKey : undefined,
      )
    ipcRenderer.on('slides:menu', listener)
    return () => ipcRenderer.removeListener('slides:menu', listener)
  },
  reportCommandState: (state: CommandMenuState) =>
    ipcRenderer.send('slides:command-state', toCommandMenuState(state)),
  onExternalPicture: (handler: (request: ExternalPictureRequest) => void) => {
    const listener = (_e: IpcRendererEvent, request: ExternalPictureRequest) => handler(request)
    ipcRenderer.on('slides:external-picture', listener)
    return () => ipcRenderer.removeListener('slides:external-picture', listener)
  },
  reportExternalPicture: (requestId: string, ok: boolean) =>
    ipcRenderer.send('slides:external-picture-result', requestId, ok === true),
  onOpened: (handler: (result: OpenResult) => void) => {
    const listener = (_e: IpcRendererEvent, result: OpenResult) => handler(result)
    ipcRenderer.on('slides:opened', listener)
    return () => ipcRenderer.removeListener('slides:opened', listener)
  },
  onRenamed: (handler: (newPath: string) => void) => {
    const listener = (_e: IpcRendererEvent, newPath: string) => handler(newPath)
    ipcRenderer.on('slides:renamed', listener)
    return () => ipcRenderer.removeListener('slides:renamed', listener)
  },
  onReadOnly: (handler: (readOnly: boolean) => void) => {
    const listener = (_e: IpcRendererEvent, readOnly: boolean) => handler(readOnly)
    ipcRenderer.on('slides:read-only', listener)
    return () => ipcRenderer.removeListener('slides:read-only', listener)
  },
  onReadOnlyBlocked: (handler: () => void) => {
    const listener = () => handler()
    ipcRenderer.on('slides:read-only-blocked', listener)
    return () => ipcRenderer.removeListener('slides:read-only-blocked', listener)
  },
  getAiSettings: () => ipcRenderer.invoke('ai:get-settings'),
  setAiSettings: (settings: AiSettings) => ipcRenderer.invoke('ai:set-settings', settings),
  onAiSettingsChanged: (handler: () => void) => {
    const listener = () => handler()
    ipcRenderer.on('ai:settings-changed', listener)
    return () => ipcRenderer.removeListener('ai:settings-changed', listener)
  },
  openAiModelSettings: () => ipcRenderer.invoke('ai:open-model-settings'),
  openSkillsSettings: () => ipcRenderer.invoke('ai:open-skills-settings'),
  skillsList: () => ipcRenderer.invoke('ai:skills-list'),
  skillText: (name: string) => ipcRenderer.invoke('ai:skill-text', name),
  aiStream: (request: AiStreamRequest) => ipcRenderer.invoke('ai:stream', request),
  aiStreamCancel: (requestId: string) => ipcRenderer.invoke('ai:stream-cancel', requestId),
  aiGskStatus: (withEmail?: boolean) => ipcRenderer.invoke('ai:gsk-status', withEmail),
  aiGskLogin: () => ipcRenderer.invoke('ai:gsk-login'),
  onGskLoginLanded: (handler: () => void) => {
    const listener = () => handler()
    ipcRenderer.on('ai:gsk-login-landed', listener)
    return () => ipcRenderer.removeListener('ai:gsk-login-landed', listener)
  },
  aiLogRunFailure: (entry: AiRunFailure) => ipcRenderer.invoke('ai:log-run-failure', entry),
  webSearch: (query: string, maxResults?: number) =>
    ipcRenderer.invoke('ai:web-search', query, maxResults),
  imageSearch: (query: string, maxResults?: number) =>
    ipcRenderer.invoke('ai:image-search', query, maxResults),
  insertImageUrl: (op: {
    slideIndex: number
    url?: string
    /** raw base64 of a user attachment (attachment:// reference) — no network fetch */
    base64?: string
    ext?: string
    xPx: number
    yPx: number
    wPx: number
    hPx: number
    fitWidthPx: number
  }) => ipcRenderer.invoke('ai:insert-image-url', op),
  replacePictureUrl: (op: {
    slideIndex: number
    sourceId: string
    url?: string
    /** raw base64 of a user attachment (attachment:// reference) — no network fetch */
    base64?: string
    ext?: string
    keepSrcRect?: boolean
  }) => ipcRenderer.invoke('ai:replace-picture-url', op),
  generateImage: (op: {
    prompt: string
    model?: string
    referenceImageUrls?: string[]
    aspectRatio?: string
    imageSize?: string
    transparentBackground?: boolean
  }) => ipcRenderer.invoke('ai:generate-image', op),
  analyzeMedia: (op: { mediaUrls: string[]; requirements: string }) =>
    ipcRenderer.invoke('ai:analyze-media', op),
  gskStatus: () => ipcRenderer.invoke('ai:gsk-status'),
  onAiStream: (handler: (chunk: AiStreamChunk) => void) => {
    const listener = (_e: IpcRendererEvent, chunk: AiStreamChunk) => handler(chunk)
    ipcRenderer.on('ai:stream-chunk', listener)
    return () => ipcRenderer.removeListener('ai:stream-chunk', listener)
  },
  saveStyleSidecar: (data: {
    topic: string
    styleSkill: string
    createdAt: string
    coreHook?: string
  }) => ipcRenderer.invoke('ai:save-sidecar', data),
  loadStyleSidecar: () => ipcRenderer.invoke('ai:load-sidecar'),
  saveStyleTemplate: (
    name: string,
    data: { topic: string; styleSkill: string; createdAt: string; layout?: unknown },
  ) => ipcRenderer.invoke('ai:save-style-template', name, data),
  listStyleTemplates: () => ipcRenderer.invoke('ai:list-style-templates'),
  createDocument: (request) => ipcRenderer.invoke(CREATE_DOCUMENT_CHANNEL, request),
  loadStyleTemplate: (name: string) => ipcRenderer.invoke('ai:load-style-template', name),
  presenterStart: () => ipcRenderer.invoke('slides:presenter-start'),
  presenterSync: (state: ShowSyncState) => ipcRenderer.send('slides:presenter-sync', state),
  presenterInk: (ev: ShowInkEvent) => ipcRenderer.send('slides:presenter-ink', ev),
  presenterSwap: () => ipcRenderer.invoke('slides:presenter-swap'),
  presenterEnd: () => ipcRenderer.invoke('slides:presenter-end'),
  audienceReady: () => ipcRenderer.invoke('slides:audience-ready'),
  audienceNav: (action: AudienceNavAction) => ipcRenderer.send('slides:audience-nav', action),
  onShowSync: (handler: (state: ShowSyncState) => void) => {
    const listener = (_e: IpcRendererEvent, state: ShowSyncState) => handler(state)
    ipcRenderer.on('slides:show-sync', listener)
    return () => ipcRenderer.removeListener('slides:show-sync', listener)
  },
  onShowInk: (handler: (ev: ShowInkEvent) => void) => {
    const listener = (_e: IpcRendererEvent, ev: ShowInkEvent) => handler(ev)
    ipcRenderer.on('slides:show-ink', listener)
    return () => ipcRenderer.removeListener('slides:show-ink', listener)
  },
  onAudienceNav: (handler: (action: AudienceNavAction) => void) => {
    const listener = (_e: IpcRendererEvent, action: AudienceNavAction) => handler(action)
    ipcRenderer.on('slides:audience-nav', listener)
    return () => ipcRenderer.removeListener('slides:audience-nav', listener)
  },
  onPresenterAudienceChanged: (handler: (hasAudience: boolean) => void) => {
    const listener = (_e: IpcRendererEvent, hasAudience: boolean) => handler(hasAudience)
    ipcRenderer.on('slides:presenter-audience-changed', listener)
    return () => ipcRenderer.removeListener('slides:presenter-audience-changed', listener)
  },
}

/**
 * Model file naming: the transport half of `suggestFileName`.
 *
 * Inlined rather than imported — a preload entry must stay a single-file bundle,
 * or the sandbox drops every global it exposed. The one `ai:` channel is
 * registered app-wide by the shell (`registerAiNamingIpc`), not by this app, the
 * same arrangement the `project:*` bridge below already depends on. A slides
 * window running on its own has no such handler: the invoke rejects, and the
 * shared client treats that as a declined naming, which leaves the deck with
 * the name it already had.
 *
 * `content` crosses this bridge verbatim and the main process cannot see what
 * this editor withheld, so what the caller hands over is exactly what the model
 * sees. A caller that passed raw document text would undo its own redactions.
 *
 * The global is `aiNamingApi`, not `aiOffice`: `aiOffice` is the shell's home
 * API, and a partial one in an editor window would shadow it there.
 */
const aiNamingApi = {
  suggestFileName: (input: { content: string }) =>
    ipcRenderer.invoke('ai:suggest-file-name', input),
}

contextBridge.exposeInMainWorld('slidesApi', api)
contextBridge.exposeInMainWorld('aiNamingApi', aiNamingApi)

// Chat attachment bridge: method names/signatures match the window.desktop attachment subset in docs, so the renderer's files-skill is copied over wholesale
const filesApi: DesktopFilesApi = {
  pickAttachments: () => ipcRenderer.invoke('slides:files-pick'),
  addAttachmentPaths: (paths: string[]) => ipcRenderer.invoke('slides:files-add', paths),
  addPastedImage: (data: ArrayBuffer, ext: string) =>
    ipcRenderer.invoke('slides:files-add-pasted-image', data, ext),
  readAttachment: (path: string, offset: number, maxChars: number) =>
    ipcRenderer.invoke('slides:files-read', path, offset, maxChars),
  readAttachmentImage: (path: string) => ipcRenderer.invoke('slides:files-read-image', path),
  getPathForFile: (file: File) => webUtils.getPathForFile(file),
}

contextBridge.exposeInMainWorld('desktop', filesApi)

const projectApi: ProjectApi = {
  resolveChat: (args) => ipcRenderer.invoke('project:resolveChat', args),
  appendChat: (args) => ipcRenderer.invoke('project:appendChat', args),
  loadChat: (args) => ipcRenderer.invoke('project:loadChat', args),
  rebindChat: (args) => ipcRenderer.invoke('project:rebindChat', args),
  listChats: (args) => ipcRenderer.invoke('project:listChats', args),
  deleteChat: (args) => ipcRenderer.invoke('project:deleteChat', args),
}
contextBridge.exposeInMainWorld('projectApi', projectApi)

// open documents dragged from the OS onto this tab as a new shell tab
installDropOpenBridge()
