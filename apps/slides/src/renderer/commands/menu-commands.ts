import { WORDART_PRESETS } from '@genoffice/ui'
import type { CommandId } from '../../shared/commands'
import type { InsertKind, MasterViewKind, ReorderDirection, TextVert } from '../../shared/ipc'
import type { ActionCtx } from '../action-context'
import * as animationActions from '../animation-actions'
import * as arrangeActions from '../arrange-actions'
import { canGroupSelection } from '../group-members'
import * as clipboardActions from '../clipboard-actions'
import type { SlidesViewMode } from '../components/ribbon-shared'
import { flushActiveEdit } from '../file-actions'
import * as insertActions from '../insert-actions'
import { CHART_GALLERY, SMARTART_GALLERY } from '../insert-presets'
import { inEditorOverlay, inTextField, typingSlideText } from '../keyboard-actions'
import { ERASER_KINDS, type EraserKind } from '../ink-erase'
import { actionButtonOf } from '../../shared/action-buttons'
import * as model3dActions from '../model3d/actions'
import * as pictureEditActions from '../picture-edit-actions'
import { sectionOfSlide, setAllCollapsed } from '../section-groups'
import * as showActions from '../show-actions'
import * as reuseSlides from '../reuse-slides'
import * as slideActions from '../slide-actions'
import { convertSource, convertToSmartArt, isSmartArtLayout } from '../smartart-convert'
import {
  canSmartArtAction,
  canSmartArtBranch,
  changeLayoutChoices,
  canRecolorPictures,
  canRelayDiagram,
  diagramOf,
  galleryLayoutOf,
  smartArtEdit,
  smartArtColorChoice,
  smartArtNodeAction,
  smartArtQuickStyle,
} from '../smartart-design'
import { SMARTART_BRANCHES, type SmartArtNodeAction } from '../../shared/ipc'
import * as tableActions from '../table-actions'
import { isTextAnchor, isTextVert, type TextAnchor } from '../text-direction'
import { expandRange, wholeTable } from '../table-range'
import type { ZoomMode } from '../zoom-actions'
import { isModalOpen, openFindPanel } from '../modal-open'
import { isTextUndoTarget } from '../undo-routing'

type ParaAlign = 'left' | 'center' | 'right' | 'justify'
type AlignOp = Parameters<typeof arrangeActions.alignSelected>[1]

const ADD_SHAPE: Record<string, SmartArtNodeAction | undefined> = {
  after: 'addAfter',
  before: 'addBefore',
  above: 'addAbove',
  below: 'addBelow',
  assistant: 'addAssistant',
}
const SMARTART_NODE_COMMANDS: ReadonlyArray<[CommandId, SmartArtNodeAction]> = [
  ['smartart-add-shape', 'addAfter'],
  ['smartart-add-bullet', 'addBullet'],
  ['smartart-promote', 'promote'],
  ['smartart-demote', 'demote'],
  ['smartart-move-before', 'moveBefore'],
  ['smartart-move-after', 'moveAfter'],
]
const SMARTART_DIAGRAM_COMMANDS: CommandId[] = [
  'smartart-text-pane',
  'smartart-right-to-left',
  'smartart-layout',
  'smartart-colors',
  'smartart-recolor-pictures',
  'smartart-style',
  'smartart-reset',
  'smartart-convert',
]

const relayable = (ctx: Pick<ActionCtx, 'selectedNode'>) => {
  const diagram = diagramOf(ctx.selectedNode)
  return canRelayDiagram(diagram) ? diagram : null
}

/** what the commands need from the app beyond the shared action context */
export interface CommandHost {
  open: () => void
  openPath: (path: string) => void
  openReuseSlides: () => void
  save: () => void
  saveAs: () => void
  nameWithAi: () => void
  exportPdf: () => void
  exportImages: (format: 'png' | 'jpg') => void
  openVideoExport: () => void
  openPrint: () => void
  zoomIn: () => void
  zoomOut: () => void
  zoomReset: () => void
  cut: () => void
  copy: () => void
  paste: () => void
  pasteMatchFormatting: () => void
  openPasteSpecial: () => void
  previewTransition: () => void
  openPageSetup: () => void
  setViewMode: (mode: SlidesViewMode) => void
  enterMasterView: (view?: MasterViewKind) => void
  zoomToFit: () => void
  pickShape: (kind: InsertKind) => void
  openTableDialog: () => void
  openInsertZoom: (mode: ZoomMode) => void
  alignText: (align: ParaAlign) => void
  spelling: () => void
  toggleSelectionPane: () => void
  openViewZoom: () => void
  openSetUpShow: () => void
  openSymbol: () => void
  openReplaceFonts: () => void
  openThemeColors: () => void
  saveAsTemplate: () => void
  newFromTemplate: () => void
  moveFile: () => void
  openRename: () => void
  toggleReadOnlyRecommended: () => void
  openProperties: () => void
  openThesaurus: () => void
  openTranslate: () => void
  openProofingLanguage: () => void
  openAutoCorrect: () => void
  openFontDialog: () => void
  openParagraphDialog: () => void
  openColumnsDialog: () => void
  openCellMarginsDialog: () => void
  openSplitCells: () => void
  toggleTableGridlines: () => void
  setTextDirection: (vert: TextVert) => void
  setTextAnchor: (anchor: TextAnchor) => void
  openTextBoxOptions: () => void
  setColumns: (count: number) => void
  openGridOptions: () => void
  openReorder: (overlapOnly: boolean) => void
  openActionSettings: () => void
  openInsertObject: () => void
  openRecordAudio: () => void
  openScreenshot: () => void
  /** arms the eraser as that kind */
  setEraser: (kind: EraserKind) => void
  toggleLasso: () => void
  toggleHideInk: () => void
  actionCtx: () => ActionCtx
}

type Handler = (ctx: ActionCtx, host: CommandHost, payload?: string, viaKey?: boolean) => void

const idle = (ctx: ActionCtx): boolean => !!ctx.slide && !ctx.slideShow && !ctx.presenter

export const canEditDeck = (ctx: ActionCtx): boolean =>
  idle(ctx) && ctx.viewMode !== 'reading' && !ctx.cropTarget && !ctx.readOnly

let fromPointer = false

// A chord typed into a field or the text editor belongs to that text, not to the
// shapes behind it; a ribbon click is not typed anywhere
const onCanvas = (ctx: ActionCtx): boolean =>
  canEditDeck(ctx) && (fromPointer || (!ctx.editing && !ctx.editingCell && !inTextField()))

type Need = 'idle' | 'deck' | 'objects'

/** what each guarded handler waits for, so the menu bar can grey out the ones that would not run */
const NEEDS = new Map<Handler, Need>()
const needing = (need: Need, handler: Handler): Handler => {
  NEEDS.set(handler, need)
  return handler
}

const whenIdle = (run: Handler): Handler =>
  needing('idle', (ctx, host, payload) => {
    if (idle(ctx)) run(ctx, host, payload)
  })

const onDeck = (run: Handler): Handler =>
  needing('deck', (ctx, host, payload) => {
    if (canEditDeck(ctx)) run(ctx, host, payload)
  })

const onObjects = (run: Handler): Handler =>
  needing('objects', (ctx, host, payload) => {
    if (onCanvas(ctx) && ctx.selectedIds.length > 0) run(ctx, host, payload)
  })

const viewMode = (mode: SlidesViewMode): Handler =>
  whenIdle((ctx, host) => {
    void flushActiveEdit(ctx).then(() => host.setViewMode(mode))
  })

// a master edits the deck's own parts, which a deck opened read-only keeps as they are
const openMaster = (view?: MasterViewKind): Handler =>
  whenIdle((ctx, host) => {
    if (!ctx.readOnly) host.enterMasterView(view)
  })

const alignText = (align: ParaAlign): Handler =>
  onDeck((ctx, host) => {
    const inEditor = !!(ctx.editing || ctx.editingCell) && inEditorOverlay()
    if (inEditor || (!inTextField() && ctx.selectedIds.length > 0)) host.alignText(align)
  })

// Font, Paragraph and Columns act on the text being typed, or on the selected objects
const onText = (run: (host: CommandHost, payload?: string) => void): Handler =>
  onDeck((ctx, host, payload) => {
    const inEditor = !!(ctx.editing || ctx.editingCell) && inEditorOverlay()
    if (inEditor || (!inTextField() && ctx.selectedIds.length > 0)) run(host, payload)
  })

// The chord typed into a field or a crop stays there, as the key handler's own ⌘↩
// does; typed into the slide's text it starts the show once that text is committed.
// A click on the item starts the show like the ribbon button. A source that is not
// known counts as the chord.
const playFrom =
  (fromStart: boolean): Handler =>
  (ctx, _host, _payload, viaKey) => {
    const typing = typingSlideText(ctx)
    const held = ctx.cropTarget || (!typing && (ctx.editing || inTextField()))
    if (viaKey !== false && held) return
    showActions.startSlideShow(ctx, fromStart)
  }

// an open text edit is committed first, as pressing the ribbon's Find button always did;
// under a modal dialog nothing happens, not even that
const openFind: Handler = whenIdle((ctx) => {
  if (isModalOpen()) return
  void flushActiveEdit(ctx).then(() => openFindPanel(ctx.setFindOpen))
})

const reorder = (dir: ReorderDirection): Handler =>
  onObjects((ctx) => void arrangeActions.reorderSelected(ctx, ctx.selectedIds[0]!, dir))

// the cell being edited or the picked cells are the target; an open cell edit is
// committed before the table changes under it
const onCells = (run: (ctx: ActionCtx) => unknown, whole = false): Handler =>
  onDeck((ctx) => {
    const target = whole ? tableActions.tableTargetOrAll(ctx) : tableActions.tableTarget(ctx)
    if (target) void flushActiveEdit(ctx).then(() => run(ctx))
  })

const SELECT_KINDS: readonly string[] = ['table', 'rows', 'cols']

const currentSection = (ctx: ActionCtx) =>
  sectionOfSlide(ctx.sections, ctx.slides.length, ctx.current)

const SHAPE_KINDS = ['rect', 'roundRect', 'triangle', 'ellipse', 'line']
const ZOOM_MODES: readonly string[] = ['summary', 'section', 'slide'] satisfies ZoomMode[]
const ALIGN_OPS: readonly string[] = [
  'left',
  'center-h',
  'right',
  'top',
  'center-v',
  'bottom',
  'distribute-h',
  'distribute-v',
] satisfies AlignOp[]

export const MENU_HANDLERS: Record<CommandId, Handler> = {
  open: (_ctx, host) => host.open(),
  'open-recent': (_ctx, host, path) => {
    if (path) host.openPath(path)
  },
  save: (_ctx, host) => host.save(),
  'save-as': (_ctx, host) => host.saveAs(),
  'save-as-template': onDeck((_ctx, host) => host.saveAsTemplate()),
  'new-from-template': (_ctx, host) => host.newFromTemplate(),
  // a deck never saved has no file to move or rename
  'file-move': whenIdle((ctx, host) => {
    if (ctx.path) host.moveFile()
  }),
  'file-rename': whenIdle((ctx, host) => {
    if (ctx.path) host.openRename()
  }),
  'always-read-only': onDeck((_ctx, host) => host.toggleReadOnlyRecommended()),
  properties: whenIdle((_ctx, host) => host.openProperties()),
  'name-with-ai': (_ctx, host) => host.nameWithAi(),
  'export-pdf': (_ctx, host) => host.exportPdf(),
  'export-images': (_ctx, host) => host.exportImages('png'),
  'export-images-jpg': (_ctx, host) => host.exportImages('jpg'),
  'export-video': (_ctx, host) => host.openVideoExport(),
  print: (_ctx, host) => host.openPrint(),
  'zoom-in': (_ctx, host) => host.zoomIn(),
  'zoom-out': (_ctx, host) => host.zoomOut(),
  'zoom-reset': (_ctx, host) => host.zoomReset(),
  undo: (ctx) => void ctx.undo(),
  redo: (ctx) => void ctx.redo(),
  cut: (_ctx, host) => host.cut(),
  copy: (_ctx, host) => host.copy(),
  paste: (_ctx, host) => host.paste(),
  'paste-match-formatting': (_ctx, host) => host.pasteMatchFormatting(),
  'paste-special': onDeck((_ctx, host) => host.openPasteSpecial()),

  'page-setup': whenIdle((_ctx, host) => host.openPageSetup()),
  clear: onObjects((ctx) => void clipboardActions.deleteSelected(ctx)),
  duplicate: onObjects((ctx) => void clipboardActions.duplicateSelected(ctx, ctx.selectedIds)),
  'delete-slide': onDeck((ctx) => void slideActions.deleteSlides(ctx, ctx.selectedSlides)),
  'remove-section': onDeck((ctx) => {
    const section = currentSection(ctx)
    if (section?.id != null) void slideActions.removeSectionAt(ctx, section.id)
  }),
  'rename-section': onDeck((ctx) => {
    const section = currentSection(ctx)
    if (section?.id != null) ctx.setRenamingSec({ id: section.id, value: section.name })
  }),
  find: openFind,
  replace: openFind,
  'replace-fonts': onDeck((ctx, host) => {
    void flushActiveEdit(ctx).then(() => host.openReplaceFonts())
  }),
  'theme-colors': onDeck((ctx, host) => {
    void flushActiveEdit(ctx).then(() => host.openThemeColors())
  }),

  'view-normal': viewMode('normal'),
  'view-sorter': viewMode('sorter'),
  'view-notes': viewMode('notes'),
  'view-outline': viewMode('outline'),
  'view-reading': viewMode('reading'),
  'slide-master': openMaster(),
  'handout-master': openMaster('handout'),
  'notes-master': openMaster('notes'),
  'header-footer': onDeck((ctx) => void insertActions.openHeaderFooter(ctx)),
  'toggle-ruler': whenIdle((ctx) => ctx.toggleRuler()),
  'toggle-guides': whenIdle((ctx) => ctx.toggleGuides()),
  'toggle-gridlines': whenIdle((ctx) => ctx.toggleGrid()),
  'toggle-smart-guides': whenIdle((ctx) => ctx.toggleSmartGuides()),
  'toggle-snap-to-grid': whenIdle((ctx) => ctx.toggleSnapToGrid()),
  'grid-options': whenIdle((_ctx, host) => host.openGridOptions()),
  'add-guide': whenIdle((ctx, _host, payload) => {
    if (payload === 'v' || payload === 'h') ctx.addGuide(payload)
  }),
  'delete-guide': whenIdle((ctx, _host, payload) => {
    const index = Number(payload)
    if (payload && Number.isInteger(index) && index >= 0) ctx.deleteGuide(index)
  }),
  'guide-color': whenIdle((ctx, _host, payload) => {
    const picked = /^(\d+):(#[0-9a-f]{6})$/i.exec(payload ?? '')
    if (picked) ctx.setGuideColor(Number(picked[1]), picked[2]!.toUpperCase())
  }),
  'zoom-fit': whenIdle((_ctx, host) => host.zoomToFit()),
  'zoom-dialog': whenIdle((_ctx, host) => host.openViewZoom()),

  // commits an open text edit and the notes draft first, in save()'s order
  'new-slide': onDeck((ctx) => {
    void flushActiveEdit(ctx)
      .then(() => ctx.flushNotes())
      .then(() => slideActions.addSlide(ctx))
  }),
  'duplicate-slide': onDeck((ctx) => void slideActions.duplicateSlides(ctx, ctx.selectedSlides)),
  'reuse-slides': onDeck((ctx, host) => {
    if (!reuseSlides.beginReuse()) return
    void flushActiveEdit(ctx).then(() => host.openReuseSlides(), reuseSlides.endReuse)
  }),
  'import-outline': onDeck((ctx) => {
    void flushActiveEdit(ctx)
      .then(() => ctx.flushNotes())
      .then(() => reuseSlides.importOutline(ctx))
  }),
  'add-section': onDeck((ctx) => void slideActions.addSectionAt(ctx, ctx.current)),
  'new-comment': onDeck((ctx) => ctx.newComment()),
  'insert-text-box': onDeck((_ctx, host) => host.pickShape('textbox')),
  'insert-wordart': onDeck((ctx) => void insertActions.insertWordArt(ctx, WORDART_PRESETS[0]!)),
  'insert-date-time': onDeck((ctx) => void insertActions.insertField(ctx, 'datetime')),
  'insert-slide-number': onDeck((ctx) => void insertActions.insertField(ctx, 'slidenum')),
  'insert-table': onDeck((_ctx, host) => host.openTableDialog()),
  'insert-chart': onDeck((ctx, _host, payload) => {
    const preset = CHART_GALLERY.find((chart) => chart.kind === payload)
    if (preset) void insertActions.insertChart(ctx, preset.kind)
  }),
  'insert-smartart': onDeck((ctx, _host, payload) => {
    const def = SMARTART_GALLERY.find((smartArt) => smartArt.layout === payload)
    if (def) void insertActions.insertSmartArt(ctx, def)
  }),
  'insert-picture': onDeck((ctx) => void insertActions.insertImage(ctx)),
  'insert-audio': onDeck((ctx) => void insertActions.insertMediaFile(ctx, 'audio')),
  'insert-video': onDeck((ctx) => void insertActions.insertMediaFile(ctx, 'video')),
  'insert-equation': onDeck((ctx) => ctx.setEqDialogOpen(true)),
  // a symbol goes in at the caret, so there has to be one
  'insert-symbol': onDeck((ctx, host) => {
    if (ctx.editing || ctx.editingCell) host.openSymbol()
  }),
  'insert-shape': onDeck((_ctx, host, payload) => {
    if (payload && SHAPE_KINDS.includes(payload)) host.pickShape(payload)
  }),
  'insert-3d-model': onDeck((ctx) => void model3dActions.insertModel3dFile(ctx)),
  'insert-zoom': onDeck((_ctx, host, payload) => {
    if (payload && ZOOM_MODES.includes(payload)) host.openInsertZoom(payload as ZoomMode)
  }),
  'insert-action-button': onDeck((_ctx, host, payload) => {
    if (payload && actionButtonOf(payload)) host.pickShape(payload)
  }),
  'action-settings': onDeck((ctx, host) => {
    if (ctx.selectedIds.length === 1 && !ctx.editing && !ctx.editingCell) host.openActionSettings()
  }),
  'insert-object': onDeck((_ctx, host) => host.openInsertObject()),
  'record-audio': onDeck((_ctx, host) => host.openRecordAudio()),
  'insert-screenshot': onDeck((_ctx, host) => host.openScreenshot()),
  hyperlink: onDeck((ctx) => {
    if (ctx.selectedIds.length > 0 || ctx.editing) void insertActions.openLinkDialog(ctx)
  }),

  'font-dialog': onText((host) => host.openFontDialog()),
  'paragraph-dialog': onText((host) => host.openParagraphDialog()),
  'columns-dialog': onText((host) => host.openColumnsDialog()),
  columns: onText((host, payload) => {
    const count = Number(payload)
    if (Number.isInteger(count) && count >= 1 && count <= 16) host.setColumns(count)
  }),
  'convert-to-smartart': onDeck((_ctx, host, payload) => {
    if (isSmartArtLayout(payload)) convertToSmartArt(host.actionCtx, payload)
  }),
  'smartart-add-shape': onDeck((ctx, _host, payload) => {
    const action = ADD_SHAPE[payload ?? 'after']
    if (action) void smartArtNodeAction(ctx, action)
  }),
  'smartart-add-bullet': onDeck((ctx) => void smartArtNodeAction(ctx, 'addBullet')),
  'smartart-text-pane': onDeck((ctx) => {
    const diagram = diagramOf(ctx.selectedNode)
    if (!diagram) return
    if (ctx.smartArtPaneOpen) ctx.setSmartArtPaneOpen(false)
    else ctx.openSmartArtText(diagram.sourceId)
  }),
  'smartart-promote': onDeck((ctx) => void smartArtNodeAction(ctx, 'promote')),
  'smartart-demote': onDeck((ctx) => void smartArtNodeAction(ctx, 'demote')),
  'smartart-right-to-left': onDeck((ctx) => {
    const diagram = diagramOf(ctx.selectedNode)
    if (diagram)
      void smartArtEdit(ctx, diagram.sourceId, { kind: 'direction', rtl: !diagram.smartArt.rtl })
  }),
  'smartart-move-before': onDeck((ctx) => void smartArtNodeAction(ctx, 'moveBefore')),
  'smartart-move-after': onDeck((ctx) => void smartArtNodeAction(ctx, 'moveAfter')),
  'smartart-branch': onDeck((ctx, _host, payload) => {
    const diagram = diagramOf(ctx.selectedNode)
    const branch = SMARTART_BRANCHES.find((b) => b === payload)
    if (diagram && branch && ctx.smartArtPick && canSmartArtBranch(diagram, ctx.smartArtPick))
      void smartArtEdit(ctx, diagram.sourceId, {
        kind: 'branch',
        node: ctx.smartArtPick.path,
        branch,
      })
  }),
  'smartart-layout': onDeck((ctx, _host, payload) => {
    const diagram = relayable(ctx)
    const def = changeLayoutChoices().find((d) => d.layout === payload)
    if (diagram && def && galleryLayoutOf(diagram) !== def.layout)
      void smartArtEdit(ctx, diagram.sourceId, { kind: 'layout', layout: def.layout })
  }),
  'smartart-colors': onDeck((ctx, _host, payload) => {
    const diagram = relayable(ctx)
    // an accent's number alone is its Colored Fill
    const key = /^[1-6]$/.test(payload ?? '') ? `accent${payload}` : payload
    if (diagram && key && smartArtColorChoice(key) && diagram.smartArt.colors !== key)
      void smartArtEdit(ctx, diagram.sourceId, { kind: 'colors', colors: key })
  }),
  'smartart-recolor-pictures': onDeck((ctx) => {
    const diagram = relayable(ctx)
    if (diagram && canRecolorPictures(diagram))
      void smartArtEdit(ctx, diagram.sourceId, {
        kind: 'recolorPictures',
        on: !diagram.smartArt.recolor,
      })
  }),
  'smartart-style': onDeck((ctx, _host, payload) => {
    const diagram = relayable(ctx)
    if (diagram && payload && smartArtQuickStyle(payload) && diagram.smartArt.style !== payload)
      void smartArtEdit(ctx, diagram.sourceId, { kind: 'style', style: payload })
  }),
  'smartart-reset': onDeck((ctx) => {
    const diagram = relayable(ctx)
    if (diagram) void smartArtEdit(ctx, diagram.sourceId, { kind: 'reset' })
  }),
  'smartart-convert': onDeck((ctx, _host, payload) => {
    const diagram = diagramOf(ctx.selectedNode)
    if (diagram && (payload === 'shapes' || payload === 'text'))
      void smartArtEdit(ctx, diagram.sourceId, { kind: 'convert', to: payload })
  }),
  'text-direction': onText((host, payload) => {
    if (payload === 'options') host.openTextBoxOptions()
    else if (isTextVert(payload)) host.setTextDirection(payload)
  }),
  'text-anchor': onText((host, payload) => {
    if (payload === 'options') host.openTextBoxOptions()
    else if (isTextAnchor(payload)) host.setTextAnchor(payload)
  }),
  'align-left': alignText('left'),
  'align-center': alignText('center'),
  'align-right': alignText('right'),
  'align-justify': alignText('justify'),
  'pick-up-style': onObjects((ctx) => clipboardActions.copyFormat(ctx)),
  'apply-style': onObjects((ctx) => void clipboardActions.pasteFormat(ctx)),
  'animation-painter': onDeck((ctx) => animationActions.toggleAnimPainter(ctx)),
  'slide-background': onDeck((ctx) => ctx.openBgFormat()),
  crop: onObjects((ctx) => pictureEditActions.startCrop(ctx)),
  'format-object': onDeck((ctx, _host, payload) =>
    ctx.openFormat(payload === 'size' ? 'size' : undefined),
  ),

  'bring-to-front': reorder('front'),
  'send-to-back': reorder('back'),
  'bring-forward': reorder('forward'),
  'send-backward': reorder('backward'),
  'selection-pane': whenIdle((_ctx, host) => host.toggleSelectionPane()),
  group: onObjects((ctx) => void arrangeActions.groupSelected(ctx)),
  ungroup: onObjects((ctx) => void arrangeActions.ungroupSelected(ctx)),
  // regrouping starts from the pieces an ungroup left behind, selected or not
  regroup: (ctx) => {
    if (onCanvas(ctx)) void arrangeActions.regroupSelected(ctx)
  },
  'rotate-left': onObjects((ctx) => void arrangeActions.rotateSelected(ctx, -90)),
  'rotate-right': onObjects((ctx) => void arrangeActions.rotateSelected(ctx, 90)),
  'flip-horizontal': onObjects((ctx) => void arrangeActions.flipSelected(ctx, 'h')),
  'flip-vertical': onObjects((ctx) => void arrangeActions.flipSelected(ctx, 'v')),
  'align-objects': onObjects((ctx, _host, payload) => {
    if (payload && ALIGN_OPS.includes(payload))
      void arrangeActions.alignSelected(ctx, payload as AlignOp)
  }),

  'align-to-slide': onObjects((ctx) => ctx.setAlignPref('slide')),
  'align-selected-objects': onObjects((ctx) => {
    if (ctx.selectedIds.length >= 2) ctx.setAlignPref('selection')
  }),
  // the layered view takes over the window: an open text edit is committed first
  'reorder-objects': onDeck((ctx, host) => {
    if (arrangeActions.canReorderObjects(ctx))
      void flushActiveEdit(ctx).then(() => host.openReorder(false))
  }),
  'reorder-overlapping-objects': onDeck((ctx, host) => {
    if (arrangeActions.canReorderOverlapping(ctx))
      void flushActiveEdit(ctx).then(() => host.openReorder(true))
  }),
  // from a text edit the lock applies to the object being typed in, as PowerPoint's does
  // 'lock' / 'unlock' say which way, for a selection that holds both kinds
  'toggle-lock': onDeck((ctx, host, payload) => {
    if (arrangeActions.lockTargets(ctx).length === 0) return
    const way = payload === 'lock' ? true : payload === 'unlock' ? false : undefined
    void flushActiveEdit(ctx).then(() => arrangeActions.toggleLock(host.actionCtx(), way))
  }),

  'ink-eraser': onDeck((_ctx, host, payload) => {
    const kind = ERASER_KINDS.find((k) => k === payload)
    if (!kind) return
    host.setEraser(kind)
  }),
  'ink-lasso': onDeck((_ctx, host) => host.toggleLasso()),
  'hide-ink': onDeck((_ctx, host) => host.toggleHideInk()),
  'delete-ink': onDeck((ctx, _host, payload) => {
    if (payload === 'slide' || payload === 'presentation') {
      void arrangeActions.deleteAllInk(ctx, payload)
    }
  }),

  spelling: onDeck((_ctx, host) => host.spelling()),
  // the word looked up is the editor's selection, so the edit stays open
  thesaurus: onDeck((_ctx, host) => host.openThesaurus()),
  translate: onDeck((_ctx, host) => host.openTranslate()),
  // with nothing picked the dialog still marks the slide or the document
  'proofing-language': onDeck((_ctx, host) => host.openProofingLanguage()),
  'autocorrect-options': whenIdle((_ctx, host) => host.openAutoCorrect()),

  'play-from-start': playFrom(true),
  'play-from-current': playFrom(false),
  'custom-shows': whenIdle((ctx) => ctx.setCustomShowDlgOpen(true)),
  'presenter-view': (ctx) => showActions.startPresenterView(ctx, true),
  'rehearse-timings': (ctx) => showActions.startRehearseShow(ctx),
  'record-slide-show': (ctx) => showActions.startRecordShow(ctx, true),
  'hide-slide': onDeck(
    (ctx) => void showActions.setSlidesHidden(ctx, ctx.selectedSlides, !ctx.slide?.hidden),
  ),
  'set-up-show': whenIdle((_ctx, host) => host.openSetUpShow()),

  // the open text edit lands on the slide before its layout is re-applied
  'reset-slide': onDeck((ctx) => {
    void flushActiveEdit(ctx).then(() => slideActions.setSlideLayoutAt(ctx, ctx.current))
  }),
  'preview-transition': whenIdle((_ctx, host) => host.previewTransition()),
  'remove-all-sections': onDeck((ctx) => void slideActions.removeAllSections(ctx)),
  'collapse-sections': whenIdle((ctx) => ctx.setCollapsedSecs(setAllCollapsed(ctx.sections, true))),
  'expand-sections': whenIdle((ctx) => ctx.setCollapsedSecs(setAllCollapsed(ctx.sections, false))),

  'table-insert-row-above': onCells((ctx) => tableActions.insertAtTarget(ctx, 'above')),
  'table-insert-row-below': onCells((ctx) => tableActions.insertAtTarget(ctx, 'below')),
  'table-insert-col-left': onCells((ctx) => tableActions.insertAtTarget(ctx, 'left')),
  'table-insert-col-right': onCells((ctx) => tableActions.insertAtTarget(ctx, 'right')),
  'table-delete-row': onCells((ctx) => tableActions.deleteAtTarget(ctx, 'row')),
  'table-delete-col': onCells((ctx) => tableActions.deleteAtTarget(ctx, 'col')),
  'table-delete': onDeck((ctx) => {
    if (ctx.selectedNode?.type !== 'table') return
    void flushActiveEdit(ctx).then(() => clipboardActions.deleteSelected(ctx))
  }),
  'table-merge-cells': onCells((ctx) => tableActions.mergeTarget(ctx)),
  'table-split-cell': onDeck((ctx, host) => {
    if (tableActions.tableTarget(ctx)) host.openSplitCells()
  }),
  'table-view-gridlines': whenIdle((_ctx, host) => host.toggleTableGridlines()),
  'table-cell-top': onCells((ctx) => tableActions.anchorTarget(ctx, 'top'), true),
  'table-cell-middle': onCells((ctx) => tableActions.anchorTarget(ctx, 'middle'), true),
  'table-cell-bottom': onCells((ctx) => tableActions.anchorTarget(ctx, 'bottom'), true),
  'table-cell-margins': onDeck((ctx, host, payload) => {
    if (!tableActions.tableTargetOrAll(ctx)) return
    if (payload === 'custom') return host.openCellMarginsDialog()
    const preset = tableActions.CELL_MARGIN_PRESETS.find((p) => p.key === payload)
    if (preset)
      void flushActiveEdit(ctx).then(() => tableActions.marginsTarget(ctx, preset.margins))
  }),
  'table-distribute-rows': onCells((ctx) => tableActions.distributeTarget(ctx, 'rows'), true),
  'table-distribute-cols': onCells((ctx) => tableActions.distributeTarget(ctx, 'cols'), true),
  'table-select': onDeck((ctx, _host, payload) => {
    const node = ctx.selectedNode
    if (node?.type !== 'table' || !payload || !SELECT_KINDS.includes(payload)) return
    const all = wholeTable(node.sourceId, node.cells)
    const from = tableActions.tableTarget(ctx)
    void flushActiveEdit(ctx).then(() => {
      ctx.setEditingCell(null)
      ctx.setTableRange(
        payload === 'table' || !from
          ? all
          : expandRange(node.cells, from, payload as 'rows' | 'cols'),
      )
    })
  }),
}

const MASTER_VIEWS: Partial<Record<CommandId, MasterViewKind>> = {
  'slide-master': 'slide',
  'handout-master': 'handout',
  'notes-master': 'notes',
}

/** Master view edits its own parts: from there only saving reaches the deck, and the other masters can be opened */
const MASTER_GUIDE_COMMANDS: ReadonlySet<CommandId> = new Set([
  'add-guide',
  'delete-guide',
  'guide-color',
  'toggle-guides',
])

/** What still runs under a modal dialog: saving, the view's zoom, and editing in the dialog's own fields.
 *  Not Open: it puts another deck under the dialog. */
const UNDER_MODAL: ReadonlySet<CommandId> = new Set([
  'save',
  'save-as',
  'zoom-in',
  'zoom-out',
  'zoom-reset',
])
const FIELD_COMMANDS: ReadonlySet<CommandId> = new Set([
  'undo',
  'redo',
  'cut',
  'copy',
  'paste',
  'paste-match-formatting',
])

function runsUnderModal(id: CommandId): boolean {
  if (UNDER_MODAL.has(id)) return true
  if (id === 'copy' && window.getSelection()?.isCollapsed === false) return true
  return FIELD_COMMANDS.has(id) && isTextUndoTarget(document.activeElement as HTMLElement | null)
}

export function runMenuCommand(
  id: CommandId,
  ctx: ActionCtx,
  host: CommandHost,
  payload?: string,
  viaKey?: boolean,
): void {
  if (isModalOpen() && !runsUnderModal(id)) return
  if (ctx.masterItems) {
    const view = MASTER_VIEWS[id]
    if (id === 'save') host.save()
    else if (view && view !== ctx.masterView) host.enterMasterView(view)
    // the slide master and its layouts have guides of their own, on the same commands
    else if (ctx.masterView === 'slide' && MASTER_GUIDE_COMMANDS.has(id))
      MENU_HANDLERS[id]?.(ctx, host, payload, viaKey)
    return
  }
  MENU_HANDLERS[id]?.(ctx, host, payload, viaKey)
}

/** the same command started from a ribbon control */
export function runRibbonCommand(
  id: CommandId,
  ctx: ActionCtx,
  host: CommandHost,
  payload?: string,
): void {
  fromPointer = true
  try {
    runMenuCommand(id, ctx, host, payload, false)
  } finally {
    fromPointer = false
  }
}

/** the toggle commands that are on, for the menu bar's check marks */
export function checkedMenuCommands(ctx: ActionCtx): CommandId[] {
  const checked: CommandId[] = [`view-${ctx.viewMode}`]
  if (ctx.masterItems) {
    for (const [id, view] of Object.entries(MASTER_VIEWS)) {
      if (view === ctx.masterView) checked.push(id as CommandId)
    }
  }
  if (ctx.showRuler) checked.push('toggle-ruler')
  if (ctx.showGuides) checked.push('toggle-guides')
  if (ctx.showGrid) checked.push('toggle-gridlines')
  if (ctx.smartGuides) checked.push('toggle-smart-guides')
  if (ctx.snapToGrid) checked.push('toggle-snap-to-grid')
  if (ctx.selectedIds.length > 0) {
    checked.push(ctx.alignTo === 'slide' ? 'align-to-slide' : 'align-selected-objects')
  }
  if (ctx.slide?.hidden) checked.push('hide-slide')
  if (ctx.animPainter) checked.push('animation-painter')
  if (ctx.readOnlyRecommended) checked.push('always-read-only')
  return checked
}

/** the painter can be put down at any time, and picked up from one object that has animations */
export const canPaintAnimation = (ctx: ActionCtx): boolean =>
  !!ctx.animPainter || animationActions.paintableAnimations(ctx).length > 0

/**
 * The commands that would do nothing now, for the menu bar to grey out: an entry
 * is a command id, or `id:payload` for one pick of a command. Focus in a field
 * does not count (an open menu has taken the focus anyway); an open text edit
 * does, since the object commands leave it alone.
 */
export function disabledMenuCommands(ctx: ActionCtx): string[] {
  if (ctx.masterItems)
    return (Object.keys(MENU_HANDLERS) as CommandId[]).filter(
      (id) => id !== 'save' && !MASTER_VIEWS[id],
    )
  const deck = canEditDeck(ctx)
  const picked = ctx.selectedIds.length
  const typing = !!ctx.editing || !!ctx.editingCell
  const unmet: Record<Need, boolean> = {
    idle: !idle(ctx),
    deck: !deck,
    objects: !deck || picked === 0 || typing,
  }
  const disabled = new Set<string>()
  for (const id of Object.keys(MENU_HANDLERS) as CommandId[]) {
    const need = NEEDS.get(MENU_HANDLERS[id])
    if (need && unmet[need]) disabled.add(id)
  }
  const nodes = ctx.slide?.nodes ?? []
  const lockedPick = ctx.selectedIds.some((id) => nodes.find((n) => n.sourceId === id)?.locked)
  if (!canGroupSelection(ctx)) disabled.add('group')
  if (picked !== 1 || lockedPick || ctx.selectedNode?.type !== 'group') disabled.add('ungroup')
  if (
    !deck ||
    typing ||
    !ctx.slide ||
    !arrangeActions.regroupCandidates(ctx.ungroupedSets, ctx.slide, ctx.selectedIds)
  )
    disabled.add('regroup')
  if (picked < 3 && ctx.alignTo !== 'slide')
    disabled.add('align-objects:distribute-h').add('align-objects:distribute-v')
  if (picked < 2) disabled.add('align-selected-objects')
  if (!arrangeActions.canReorderObjects(ctx)) disabled.add('reorder-objects')
  if (!arrangeActions.canReorderOverlapping(ctx)) disabled.add('reorder-overlapping-objects')
  if (arrangeActions.lockTargets(ctx).length === 0) disabled.add('toggle-lock')
  // the rotation of an object: greyed with the other picks of Rotate or Flip, so the submenu greys whole
  if (unmet.objects) disabled.add('format-object:size')
  if (picked !== 1 || typing) disabled.add('action-settings')
  if (!convertSource(ctx)) disabled.add('convert-to-smartart')
  const diagram = diagramOf(ctx.selectedNode)
  for (const [id, action] of SMARTART_NODE_COMMANDS)
    if (!canSmartArtAction(diagram, ctx.smartArtPick, action)) disabled.add(id)
  if (!diagram) for (const id of SMARTART_DIAGRAM_COMMANDS) disabled.add(id)
  else if (!canRelayDiagram(diagram))
    disabled
      .add('smartart-layout')
      .add('smartart-colors')
      .add('smartart-recolor-pictures')
      .add('smartart-style')
      .add('smartart-reset')
  if (!canSmartArtBranch(diagram, ctx.smartArtPick)) disabled.add('smartart-branch')
  if (diagram && !canRecolorPictures(diagram)) disabled.add('smartart-recolor-pictures')
  if (ctx.selectedNode?.type !== 'picture') disabled.add('crop')
  if (!ctx.hasClipboard) disabled.add('paste-special')
  if (!canPaintAnimation(ctx)) disabled.add('animation-painter')
  if (picked === 0 && !ctx.editing && !ctx.editingCell)
    disabled.add('font-dialog').add('paragraph-dialog').add('columns-dialog')
  if (currentSection(ctx)?.id == null) disabled.add('remove-section').add('rename-section')
  if (!ctx.editing && !ctx.editingCell) disabled.add('insert-symbol')
  if (ctx.overlayOpen) disabled.add('reuse-slides')
  if (!ctx.path) disabled.add('file-move').add('file-rename')
  if (ctx.readOnly) for (const id of Object.keys(MASTER_VIEWS)) disabled.add(id)
  return [...disabled]
}
