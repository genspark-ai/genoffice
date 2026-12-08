/**
 * Context-menu item builder extracted from App.tsx. Builds the
 * thumbnail/section/canvas/element menus from the latest App state (ActionCtx);
 * item callbacks dispatch into the extracted action modules.
 */
import { canMergeRange } from './table-range'
import { flushActiveEdit } from './active-edit'
import { canEditPoints } from './edit-points'
import type { ActionCtx } from './action-context'
import type { CommandId } from '../shared/commands'
import { rangeSelection } from '../shared/slide-selection'
import type { CtxItem } from './components/ContextMenu'
import { isEditableText } from './konva-adapter'
import { restoreEditSelection } from './TextEditOverlay'
import * as clipboardActions from './clipboard-actions'
import * as slideActions from './slide-actions'
import * as showActions from './show-actions'
import * as arrangeActions from './arrange-actions'
import * as insertActions from './insert-actions'
import * as pictureEditActions from './picture-edit-actions'
import * as pictureFormatActions from './picture-format-actions'
import * as redactActions from './redact-actions'
import * as styleActions from './style-actions'
import * as tableActions from './table-actions'
import { chartTypeChoice } from './components/ChartTypeDialog'
import {
  saveDefaultShapeStyle,
  saveDefaultTextBoxStyle,
  shapeStyleOf,
  textBoxStyleOf,
} from './default-shape'
import { t } from './i18n/locale'
import { fillSmartArtPicture, smartArtPictureTarget } from './smartart-picture'
import { GUIDE_SWATCHES } from './guide-colors'
import { groupSections, setAllCollapsed } from './section-groups'

/** Label for the macOS Continuity Camera item, fetched once by App. */
let deviceMenuLabel = 'Import from iPhone or iPad…'
export function setDeviceMenuLabel(label: string): void {
  deviceMenuLabel = label
}

/** A guide's own menu, as PowerPoint's: the two adds, its colour and Delete. */
export function guideMenuItems(
  guide: number,
  run: (id: CommandId, payload?: string) => void,
): Array<CtxItem | null> {
  return [
    { label: t('appCtxAddVGuide'), onClick: () => run('add-guide', 'v') },
    { label: t('appCtxAddHGuide'), onClick: () => run('add-guide', 'h') },
    {
      label: t('appCtxGuideColor'),
      sub: [
        {
          label: t('appCtxGuideColor'),
          swatches: GUIDE_SWATCHES,
          onSwatch: (color) => run('guide-color', `${guide}:${color}`),
        },
      ],
    },
    { label: t('appCtxDeleteGuide'), onClick: () => run('delete-guide', String(guide)) },
  ]
}

/** `run` starts a command of the menu bar, as a ribbon control would */
export function buildCtxItems(
  ctx: ActionCtx,
  run: (id: CommandId, payload?: string) => void = () => {},
): Array<CtxItem | null> {
  const { ctxMenu, slides, sections, selectedIds, slide, current } = ctx
  if (!ctxMenu) return []
  if (ctxMenu.kind === 'thumb') {
    // PowerPoint's slide-thumbnail menu order; a right-click inside the multi-selection acts on
    // all of it and paste lands after the last selected slide
    const i = ctxMenu.index
    const sel = ctx.selectedSlides.includes(i) ? ctx.selectedSlides : [i]
    const last = sel[sel.length - 1]!
    return [
      {
        label: t('appCtxCut'),
        disabled: slides.length <= sel.length,
        onClick: () => void slideActions.cutSlides(ctx, sel),
      },
      { label: t('appCtxCopy'), onClick: () => void clipboardActions.copySlides(ctx, sel) },
      {
        label: t('appCtxPaste'),
        disabled: !ctx.canPasteSlide,
        onClick: () => void clipboardActions.pasteSlideAfter(ctx, last),
      },
      {
        label: t('appCtxSelectAll'),
        onClick: () => ctx.setSelectedSlides(rangeSelection(0, slides.length - 1)),
      },
      null,
      { label: t('appCtxNewSlide'), onClick: () => void slideActions.addSlideAt(ctx, last + 1) },
      {
        label: t('appCtxDuplicateSlide'),
        onClick: () => void slideActions.duplicateSlides(ctx, sel),
      },
      {
        label: t('appCtxDeleteSlide'),
        danger: true,
        disabled: slides.length <= sel.length,
        onClick: () => void slideActions.deleteSlides(ctx, sel),
      },
      { label: t('ribbonAddSection'), onClick: () => void slideActions.addSectionAt(ctx, i) },
      null,
      {
        label: t('appCtxFormatBackground'),
        onClick: () => {
          ctx.setCurrent(i)
          ctx.openBgFormat()
        },
      },
      null,
      {
        label: slides[i]?.hidden ? t('appCtxUnhideSlide') : t('appCtxHideSlide'),
        onClick: () => void showActions.setSlidesHidden(ctx, sel, !slides[i]?.hidden),
      },
      null,
      { label: t('appCtxZoomDlg'), onClick: () => run('zoom-dialog') },
      {
        label: t('ribbonTabSlideShow'),
        onClick: () => showActions.startSlideShow({ ...ctx, current: i }, false),
      },
      null,
      {
        label: t('ribbonNewComment'),
        onClick: () => {
          ctx.setCurrent(i)
          ctx.newComment()
        },
      },
    ]
  }
  if (ctxMenu.kind === 'gap') {
    // PowerPoint's blank-area menu: new slide / paste land at the insertion point,
    // a section can only start on a slide (not below the last one)
    const pos = ctxMenu.pos
    return [
      { label: t('appCtxCutSlide'), disabled: true },
      { label: t('appCtxCopySlide'), disabled: true },
      {
        label: t('appCtxPasteSlide'),
        disabled: !ctx.canPasteSlide,
        onClick: () => void clipboardActions.pasteSlideAfter(ctx, pos - 1),
      },
      {
        label: t('appCtxPasteSlideKeepSource'),
        disabled: !ctx.canPasteSlide,
        onClick: () => void clipboardActions.pasteSlideAfter(ctx, pos - 1, 'source'),
      },
      {
        label: t('appCtxPasteSlideAsPicture'),
        disabled: !ctx.canPasteSlide,
        onClick: () => void clipboardActions.pasteSlideAfter(ctx, pos - 1, 'picture'),
      },
      null,
      { label: t('appCtxNewSlide'), onClick: () => void slideActions.addSlideAt(ctx, pos) },
      {
        label: t('ribbonAddSection'),
        disabled: pos >= slides.length,
        onClick: () => void slideActions.addSectionAt(ctx, pos),
      },
      null,
      { label: t('ribbonTabSlideShow'), onClick: () => showActions.startSlideShow(ctx, true) },
    ]
  }
  if (ctxMenu.kind === 'section') {
    // PowerPoint's section-header menu; the unsectioned lead group (sid null) gets it too,
    // minus Rename since the file never stores that header
    const sid = ctxMenu.sectionId
    const si = sections.findIndex((s) => s.id === sid)
    const group = groupSections(sections, slides.length)?.find((g) => g.id === sid)
    const ownSlides = group ? group.end - group.start : 0
    return [
      {
        label: t('appCtxRenameSection'),
        disabled: sid == null,
        onClick: () => {
          if (sid != null) ctx.setRenamingSec({ id: sid, value: group?.name ?? '' })
        },
      },
      {
        label: t('appCtxRemoveSection'),
        danger: true,
        onClick: () => void slideActions.removeSectionAt(ctx, sid),
      },
      {
        label: t('appCtxRemoveAllSections'),
        danger: true,
        onClick: () => void slideActions.removeAllSections(ctx),
      },
      {
        label: t('appCtxRemoveSectionSlides'),
        danger: true,
        disabled: !group || ownSlides >= slides.length,
        onClick: () => void slideActions.removeSectionWithSlides(ctx, sid),
      },
      null,
      {
        label: t('appCtxMoveSectionUp'),
        disabled: si <= 0,
        onClick: () => {
          if (sid != null) void slideActions.moveSectionDir(ctx, sid, 'up')
        },
      },
      {
        label: t('appCtxMoveSectionDown'),
        disabled: si < 0 || si >= sections.length - 1,
        onClick: () => {
          if (sid != null) void slideActions.moveSectionDir(ctx, sid, 'down')
        },
      },
      null,
      {
        label: t('appCtxCollapseAll'),
        onClick: () => ctx.setCollapsedSecs(setAllCollapsed(sections, true)),
      },
      {
        label: t('appCtxExpandAll'),
        onClick: () => ctx.setCollapsedSecs(setAllCollapsed(sections, false)),
      },
    ]
  }
  if (ctxMenu.kind === 'canvas' && ctxMenu.guide !== undefined)
    return guideMenuItems(ctxMenu.guide, run)
  if (ctxMenu.kind === 'canvas') {
    // PowerPoint's blank-canvas menu order; cut/copy are placeholders (nothing is selected)
    return [
      { label: t('appCtxCut'), hint: '⌘X', disabled: true },
      { label: t('appCtxCopy'), hint: '⌘C', disabled: true },
      {
        label: t('appCtxPaste'),
        hint: '⌘V',
        disabled: !ctx.hasClipboard,
        onClick: () => void clipboardActions.pasteClipboard(ctx),
      },
      {
        label: t('ribbonPasteSpecial'),
        disabled: !ctx.hasClipboard,
        onClick: () => run('paste-special'),
      },
      null,
      {
        label: deviceMenuLabel,
        onClick: () => void window.slidesApi.requestContinuityImport(),
      },
      null,
      { label: t('appCtxNewSlide'), onClick: () => void slideActions.addSlide(ctx) },
      {
        label: t('appCtxDuplicateSlide'),
        onClick: () => void slideActions.duplicateSlides(ctx, [current]),
      },
      {
        label: t('appCtxDeleteSlide'),
        danger: true,
        disabled: slides.length <= 1,
        onClick: () => void slideActions.deleteSlides(ctx, [current]),
      },
      null,
      {
        label: slide?.hidden ? t('appCtxUnhideSlide') : t('appCtxHideSlide'),
        onClick: () => void showActions.setSlidesHidden(ctx, [current], !slide?.hidden),
      },
      null,
      { label: t('ribbonRuler'), checked: ctx.showRuler, onClick: ctx.toggleRuler },
      {
        label: t('appCtxGridAndGuides'),
        sub: [
          { label: t('appCtxAddVGuide'), onClick: () => run('add-guide', 'v') },
          { label: t('appCtxAddHGuide'), onClick: () => run('add-guide', 'h') },
          {
            label: t('appCtxDeleteGuide'),
            disabled: ctxMenu.guide === undefined,
            onClick: () => run('delete-guide', String(ctxMenu.guide)),
          },
          null,
          {
            label: t('appCtxSmartGuides'),
            checked: ctx.smartGuides,
            onClick: () => run('toggle-smart-guides'),
          },
          {
            label: t('ribbonGuides'),
            checked: ctx.showGuides,
            onClick: () => run('toggle-guides'),
          },
          {
            label: t('ribbonGridlines'),
            checked: ctx.showGrid,
            onClick: () => run('toggle-gridlines'),
          },
          null,
          {
            label: t('appCtxSnapToGrid'),
            checked: ctx.snapToGrid,
            onClick: () => run('toggle-snap-to-grid'),
          },
          null,
          { label: t('appCtxGridOptions'), onClick: () => run('grid-options') },
        ],
      },
      { label: t('appCtxZoomDlg'), onClick: () => run('zoom-dialog') },
      null,
      { label: t('appCtxFormatBackground'), onClick: () => ctx.openBgFormat() },
      null,
      { label: t('ribbonTabSlideShow'), onClick: () => showActions.startSlideShow(ctx, false) },
      null,
      { label: t('ribbonNewComment'), onClick: () => ctx.newComment() },
    ]
  }
  if (ctxMenu.kind === 'text') {
    // Every command runs against the editor selection saved when the menu opened, so the
    // edit session and its DOM range survive the menu taking the click
    const onSel = (fn: () => void) => () => {
      restoreEditSelection()
      fn()
    }
    const native = (op: 'cut' | 'copy' | 'paste') =>
      onSel(() => void window.slidesApi.nativeClipboard(op))
    const editedId = ctx.editing?.sourceId ?? ctx.editingCell?.sourceId
    const lockRows = lockItems(ctx, run)
    return [
      { label: t('appCtxCut'), hint: '⌘X', disabled: ctxMenu.collapsed, onClick: native('cut') },
      { label: t('appCtxCopy'), hint: '⌘C', disabled: ctxMenu.collapsed, onClick: native('copy') },
      {
        label: t('appCtxPaste'),
        hint: '⌘V',
        disabled: !ctx.hasClipboard,
        onClick: native('paste'),
      },
      null,
      { label: t('appCtxExitEditText'), onClick: onSel(() => void flushActiveEdit(ctx)) },
      { label: t('appCtxFontDlg'), onClick: onSel(() => run('font-dialog')) },
      { label: t('appCtxParagraphDlg'), onClick: onSel(() => run('paragraph-dialog')) },
      // Cell edits have no caret-paragraph bullet path (onParagraphFormat would restyle the whole table)
      ...(ctx.editingCell
        ? []
        : [
            {
              label: t('ribbonBullets'),
              onClick: onSel(() => styleActions.onParagraphFormat(ctx, { bullet: 'char' })),
            } as CtxItem,
            {
              label: t('ribbonNumbering'),
              onClick: onSel(() => styleActions.onParagraphFormat(ctx, { bullet: 'number' })),
            } as CtxItem,
          ]),
      null,
      // a bare caret has no word picked to look up, as in PowerPoint
      {
        label: t('appCtxThesaurus'),
        disabled: ctxMenu.collapsed,
        onClick: onSel(() => run('thesaurus')),
      },
      { label: t('appCtxTranslate'), onClick: onSel(() => run('translate')) },
      null,
      // a table cell has no Text Options tab in the pane
      ...(ctx.editingCell
        ? []
        : [
            {
              label: t('appCtxFormatTextEffects'),
              onClick: () => ctx.openFormat('text-shadow'),
            } as CtxItem,
          ]),
      {
        label: formatRowLabel(editedId ? ctx.findNodeCtx(editedId)?.node : undefined),
        onClick: () => ctx.openFormat(),
      },
      null,
      ...(lockRows.length ? [...lockRows, null] : []),
      { label: t('appCtxHyperlink'), onClick: onSel(() => void insertActions.openLinkDialog(ctx)) },
      {
        // Withhold the selection from the model. Disabled on a bare caret, like Cut/Copy above:
        // there is nothing there to hide, but the row stays so the menu does not reflow.
        // A selection that is already withheld clears the mark instead of asking again.
        label: t('redactMenuLabel'),
        disabled: ctxMenu.collapsed,
        onClick: onSel(() => redactActions.openTextRedaction(ctx)),
      },
      null,
      { label: t('ribbonNewComment'), onClick: () => ctx.newComment() },
    ]
  }
  const node = slide?.nodes.find((n) => n.sourceId === ctxMenu.targetId)
  const single = selectedIds.length === 1
  const pictureIds = selectedIds.length ? selectedIds : [ctxMenu.targetId]
  const cell = ctxMenu.cell
  // Group: multi-select and all are text/shape/picture
  const canGroup =
    selectedIds.length >= 2 &&
    selectedIds.every((id) => {
      const n = slide?.nodes.find((nn) => nn.sourceId === id)
      return n && !n.locked && (n.type === 'text' || n.type === 'shape' || n.type === 'picture')
    })
  const smartArtPicture = single ? smartArtPictureTarget(ctx) : null
  // a picture the viewer can show: one with image data of its own, that is not a media poster
  // frame (those play)
  const viewablePicture =
    node?.type === 'picture' && node.dataUrl && !node.media
      ? { sourceId: node.sourceId, dataUrl: node.dataUrl }
      : null
  // Ungroup: single selection and it's a group
  const canUngroup = single && node?.type === 'group' && !node.locked && !node.smartArt
  const canRegroup =
    !!slide && !!arrangeActions.regroupCandidates(ctx.ungroupedSets, slide, selectedIds)
  // the right-clicked cell is among the picked cells (App picks it otherwise): every row acts on the pick
  const tblNode = node?.type === 'table' ? node : null
  const picked = tblNode && ctx.tableRange?.sourceId === tblNode.sourceId ? ctx.tableRange : null
  // a cell still open elsewhere is committed first; the rows act on the pick, not on that cell
  const onPick = (run: (c: ActionCtx) => unknown) => () =>
    void flushActiveEdit(ctx).then(() => run({ ...ctx, editingCell: null }))
  // PowerPoint for Mac's menu on a table cell, for the entries this app has
  if (cell && tblNode) {
    const lock = lockItems(ctx, run)
    const insert = (
      label: Parameters<typeof t>[0],
      side: 'left' | 'right' | 'above' | 'below',
    ) => ({
      label: t(label),
      onClick: onPick((c) => tableActions.insertAtTarget(c, side)),
    })
    return [
      { label: t('appCtxCut'), hint: '⌘X', onClick: () => void clipboardActions.cutSelected(ctx) },
      {
        label: t('appCtxCopy'),
        hint: '⌘C',
        onClick: () => void clipboardActions.copySelected(ctx),
      },
      {
        label: t('appCtxPaste'),
        hint: '⌘V',
        disabled: !ctx.hasClipboard,
        onClick: () => void clipboardActions.pasteClipboard(ctx),
      },
      null,
      { label: t('appCtxFontDlg'), onClick: () => run('font-dialog') },
      { label: t('appCtxParagraphDlg'), onClick: () => run('paragraph-dialog') },
      null,
      {
        label: t('ribbonInsert'),
        sub: [
          insert('appCtxInsertColsLeft', 'left'),
          insert('appCtxInsertColsRight', 'right'),
          insert('appCtxInsertRowsAbove', 'above'),
          insert('appCtxInsertRowsBelow', 'below'),
        ],
      },
      {
        label: t('appCtxDelete'),
        sub: [
          {
            label: t('ribbonTblDeleteCols'),
            onClick: onPick((c) => tableActions.deleteAtTarget(c, 'col')),
          },
          {
            label: t('ribbonTblDeleteRows'),
            onClick: onPick((c) => tableActions.deleteAtTarget(c, 'row')),
          },
          null,
          { label: t('ribbonTblDeleteTable'), onClick: () => run('table-delete') },
        ],
      },
      {
        label: t('ribbonTblSelect'),
        sub: [
          { label: t('ribbonTblSelectTable'), onClick: () => run('table-select', 'table') },
          null,
          { label: t('ribbonTblSelectColumn'), onClick: () => run('table-select', 'cols') },
          { label: t('ribbonTblSelectRow'), onClick: () => run('table-select', 'rows') },
        ],
      },
      null,
      {
        label: t('ribbonTblMergeCells'),
        disabled: !picked || !canMergeRange(tblNode.cells, picked),
        onClick: onPick((c) => tableActions.mergeTarget(c)),
      },
      {
        label: `${t('ribbonTblSplitCells')}…`,
        disabled: !picked,
        onClick: () => run('table-split-cell'),
      },
      null,
      {
        label: formatRowLabel(tblNode),
        onClick: () => ctx.openFormat(),
      },
      null,
      ...(lock.length ? [...lock, null] : []),
      { label: t('ribbonNewComment'), onClick: () => ctx.newComment() },
    ]
  }
  const isLine = !!(node as { line?: unknown } | undefined)?.line
  const defaultStyle = single ? shapeStyleOf(node) : undefined
  const defaultTextBox = single ? textBoxStyleOf(node) : undefined
  const zOrder = (dir: 'front' | 'back' | 'forward' | 'backward') => ({
    label: t(
      dir === 'front'
        ? 'appCtxBringToFront'
        : dir === 'back'
          ? 'appCtxSendToBack'
          : dir === 'forward'
            ? 'appCtxBringForward'
            : 'appCtxSendBackward',
    ),
    onClick: () => void arrangeActions.reorderSelected(ctx, ctxMenu.targetId, dir),
  })
  const isPicture = node?.type === 'picture'
  const lockRows = lockItems(ctx, run)
  const chart = node?.type === 'chart' ? node : null
  // the type and data actions work on the selected chart, and only on one this app can rebuild
  const chartType = chartTypeChoice(chart?.styleInfo)
  const chartEditable =
    !!chart?.appCreated && single && ctx.selectedNode?.sourceId === chart.sourceId
  const isTable = node?.type === 'table'
  // the object menu's middle, in PowerPoint's blocks: arrange and lock, link, save, translate
  const arrangeRows: Array<CtxItem | null> = [
    ...(node && !isPicture && node.type !== 'table'
      ? [
          {
            label: t('ribbonReorderObjects'),
            disabled: !arrangeActions.canReorderObjects(ctx),
            onClick: () => run('reorder-objects'),
          } as CtxItem,
          {
            label: t('ribbonReorderOverlapping'),
            disabled: !arrangeActions.canReorderOverlapping(ctx),
            onClick: () => run('reorder-overlapping-objects'),
          } as CtxItem,
          null,
        ]
      : []),
    ...(node?.type !== 'table'
      ? [
          {
            label: t('appCtxGroup'),
            disabled: !canGroup && !canUngroup && !canRegroup,
            sub: [
              {
                label: t('appCtxGroup'),
                hint: '⌘G',
                disabled: !canGroup,
                onClick: () => void arrangeActions.groupSelected(ctx),
              },
              {
                label: t('appCtxRegroup'),
                disabled: !canRegroup,
                onClick: () => void arrangeActions.regroupSelected(ctx),
              },
              null,
              {
                label: t('appCtxUngroup'),
                hint: '⌘⇧G',
                disabled: !canUngroup,
                onClick: () => void arrangeActions.ungroupSelected(ctx),
              },
            ],
          } as CtxItem,
        ]
      : []),
    {
      label: t('appCtxBringToFront'),
      disabled: !single,
      sub: [zOrder('front'), zOrder('forward')],
    },
    {
      label: t('appCtxSendToBack'),
      disabled: !single,
      sub: [zOrder('back'), zOrder('backward')],
    },
    ...lockRows,
    null,
  ]
  const linkRows: Array<CtxItem | null> = [
    ...(single && node?.type !== 'chart' && node?.type !== 'table'
      ? [
          {
            label: t('appCtxHyperlink'),
            onClick: () => void insertActions.openLinkDialog(ctx),
          } as CtxItem,
          null,
        ]
      : []),
  ]
  const saveRows: Array<CtxItem | null> = [
    ...(node
      ? [
          {
            label: t('appCtxSaveAsPicture'),
            disabled: !pictureEditActions.canSaveAsPicture(ctx, pictureIds),
            onClick: () => void pictureEditActions.saveSelectionAsPicture(ctx, pictureIds),
          } as CtxItem,
          null,
        ]
      : []),
  ]
  const translateRows: Array<CtxItem | null> = [
    ...(node?.type === 'shape' || node?.type === 'text' || isTable
      ? [{ label: t('appCtxTranslate'), onClick: () => run('translate') } as CtxItem, null]
      : []),
  ]
  // PowerPoint for Mac's object menu, for the entries this app has
  return [
    { label: t('appCtxCut'), hint: '⌘X', onClick: () => void clipboardActions.cutSelected(ctx) },
    { label: t('appCtxCopy'), hint: '⌘C', onClick: () => void clipboardActions.copySelected(ctx) },
    {
      label: t('appCtxPaste'),
      hint: '⌘V',
      disabled: !ctx.hasClipboard,
      onClick: () => void clipboardActions.pasteClipboard(ctx),
    },
    null,
    ...(node && isEditableText(node)
      ? [{ label: t('appCtxEditText'), onClick: () => ctx.startEdit(ctxMenu.targetId) } as CtxItem]
      : []),
    // a real diagram's text is its list of items
    ...(single && node?.type === 'group' && node.smartArt
      ? [
          {
            label: t('appCtxEditText'),
            disabled: !!node.locked,
            onClick: () => ctx.openSmartArtText(ctxMenu.targetId),
          } as CtxItem,
          // the picture place of the item picked, or the diagram's own one
          ...(smartArtPicture
            ? [
                {
                  label: t('ribbonReplacePicture'),
                  disabled: !!node.locked,
                  sub: [
                    {
                      label: t('ribbonPicChangeFile'),
                      onClick: () =>
                        void fillSmartArtPicture(
                          ctx,
                          smartArtPicture.sourceId,
                          smartArtPicture.path,
                        ),
                    },
                  ],
                } as CtxItem,
              ]
            : []),
        ]
      : []),
    ...(single && node && (node.type === 'shape' || node.type === 'text') && !isLine
      ? [
          {
            label: t('appCtxEditPoints'),
            disabled: !canEditPoints(node),
            onClick: () => ctx.setEditPointsTarget({ sourceId: ctxMenu.targetId, vertex: null }),
          } as CtxItem,
        ]
      : []),
    ...(chart
      ? [
          {
            label: t('ribbonChangeChartType'),
            disabled: !chartEditable,
            // PowerPoint's categories, a rule between them
            sub: chartType.categories.flatMap((category, i) => [
              ...(i > 0 ? [null] : []),
              ...category.groups.flatMap((group) =>
                group.kinds.map((k) => ({
                  label: t(k.label),
                  checked: k.kind === chartType.current,
                  onClick: () => {
                    if (k.kind !== chartType.current)
                      void styleActions.onEditChart(ctx, { kind: k.kind })
                  },
                })),
              ),
            ]),
          } as CtxItem,
          {
            label: t('ribbonEditData'),
            disabled: !chartEditable,
            onClick: () => void styleActions.openChartDataDialog(ctx),
          } as CtxItem,
        ]
      : []),
    ...(isPicture
      ? [
          {
            label: t('ribbonReplacePicture'),
            sub: [
              {
                label: t('ribbonPicChangeFile'),
                onClick: () => void pictureEditActions.replacePicture(ctx),
              },
              {
                label: t('ribbonPicChangeClipboard'),
                onClick: () => void pictureFormatActions.replacePictureFromClipboard(ctx),
              },
            ],
          } as CtxItem,
        ]
      : []),
    ...(viewablePicture
      ? [
          {
            label: t('appCtxViewPicture'),
            onClick: () => ctx.openPictureViewer(viewablePicture.sourceId, viewablePicture.dataUrl),
          } as CtxItem,
        ]
      : []),
    null,
    // a table has Save as Picture and Translate ahead of the arrange block, and no link
    ...(isTable
      ? [...saveRows, ...translateRows, ...arrangeRows]
      : [...arrangeRows, ...linkRows, ...saveRows, ...translateRows]),
    ...(isPicture
      ? [
          // A picture, a video or an audio clip has no runs to mark, so it is withheld through
          // the setRedaction op. Disabled on a multi-selection, like Bring to Front above: the
          // op addresses one element, and marking only the right-clicked one of several would
          // withhold less than the reader asked for. The row stays so the menu does not reflow.
          {
            label: t('redactMenuLabel'),
            disabled: !single,
            onClick: () => void redactActions.toggleElementRedaction(ctx, ctxMenu.targetId),
          } as CtxItem,
          { label: t('appCtxCropPicture'), onClick: () => pictureEditActions.startCrop(ctx) },
          {
            label: t('ribbonCropAuto'),
            disabled: !single,
            onClick: () => void pictureFormatActions.runCropCommand(() => ctx, { kind: 'auto' }),
          } as CtxItem,
        ]
      : []),
    // a top-level object only: the alt text op does not reach into a group being edited
    ...(single && node
      ? [
          {
            label: t('appCtxViewAltText'),
            onClick: () => ctx.openAltText(ctxMenu.targetId),
          } as CtxItem,
        ]
      : []),
    ...(defaultStyle
      ? [
          {
            label: t('appCtxSetDefaultShape'),
            onClick: () => saveDefaultShapeStyle(defaultStyle),
          } as CtxItem,
        ]
      : []),
    ...(defaultTextBox
      ? [
          {
            label: t('appCtxSetDefaultTextBox'),
            onClick: () => saveDefaultTextBoxStyle(defaultTextBox),
          } as CtxItem,
        ]
      : []),
    ...(single && !chart && !isTable
      ? [{ label: t('appCtxSizePosition'), onClick: () => ctx.openFormat('size') } as CtxItem]
      : []),
    {
      // findNodeCtx also resolves children of the group being edited (node is top-level only)
      label:
        lockRows.length === 2
          ? t('appCtxFormatTyped', { type: t('ribbonObject') })
          : formatRowLabel(node ?? ctx.findNodeCtx(ctxMenu.targetId)?.node),
      onClick: () => ctx.openFormat(),
    },
    null,
    // PowerPoint offers it on shapes and text boxes; `node` is a top-level object
    ...(single && node && (node.type === 'shape' || node.type === 'text')
      ? [
          {
            label: t('ribbonActionSettingsDots'),
            onClick: () => run('action-settings'),
          } as CtxItem,
          null,
        ]
      : []),
    { label: t('ribbonNewComment'), onClick: () => ctx.newComment() },
    // a group with nothing in it for this object leaves no doubled separator
  ].filter((item, i, all) => item !== null || all[i - 1] !== null)
}

/**
 * Lock where something it would act on is still unlocked, Unlock where something is locked:
 * one row for a selection all one way, both for a mixed one. None when there is nothing to lock.
 */
function lockItems(ctx: ActionCtx, run: (id: CommandId, payload?: string) => void): CtxItem[] {
  const targets = arrangeActions.lockTargets(ctx)
  const free = targets.some((n) => !n.locked)
  const held = targets.some((n) => n.locked)
  // a selection all one way toggles; a mixed one says which way
  const row = (label: 'appCtxLock' | 'appCtxUnlock', way: string): CtxItem => ({
    label: t(label),
    onClick: () => (free && held ? run('toggle-lock', way) : run('toggle-lock')),
  })
  return [
    ...(free ? [row('appCtxLock', 'lock')] : []),
    ...(held ? [row('appCtxUnlock', 'unlock')] : []),
  ]
}

/**
 * The menu's Format row, named as PowerPoint names it: a picture is a picture,
 * a chart is formatted by its chart area, and everything else (shape, text box,
 * group, table) is a shape. A selection of locked and unlocked objects together is
 * an object.
 */
function formatRowLabel(node: { type: string } | undefined): string {
  if (node?.type === 'chart') return t('appCtxFormatChartArea')
  return t('appCtxFormatTyped', {
    type: t(node?.type === 'picture' ? 'paneFormatPicture' : 'paneFormatShape'),
  })
}
