import type { CommandId } from '../../shared/commands'
import type { StringKey } from '../i18n/locale'

export type ArrangeNeed =
  'objects' | 'align' | 'distribute' | 'regroup' | 'deck' | 'reorder' | 'overlap' | 'align-selected'

/** which of the two "align relative to" picks a row stands for */
export type AlignTarget = 'slide' | 'selection'

export interface ArrangeRow {
  cmd: CommandId
  payload?: string
  label: StringKey
  /** what must hold for the row to be enabled */
  needs: ArrangeNeed
  /** the row carries a check mark while this is what the align commands align to */
  check?: AlignTarget
}

/** a row that opens a cascading submenu, as PowerPoint's Align and Rotate do */
export interface ArrangeSubmenu {
  submenu: StringKey
  /** the key the submenu's icon is looked up by */
  icon: string
  rows: ReadonlyArray<ArrangeRow | null>
}

export type ArrangeEntry = ArrangeRow | ArrangeSubmenu | null

export const isArrangeSubmenu = (entry: ArrangeEntry): entry is ArrangeSubmenu =>
  !!entry && 'submenu' in entry

const row = (cmd: CommandId, label: StringKey, needs: ArrangeNeed = 'objects'): ArrangeRow => ({
  cmd,
  label,
  needs,
})
const align = (payload: string, label: StringKey, needs: ArrangeNeed = 'align'): ArrangeRow => ({
  cmd: 'align-objects',
  payload,
  label,
  needs,
})

export const REORDER_ROWS: readonly ArrangeRow[] = [
  row('reorder-objects', 'ribbonReorderObjects', 'reorder'),
  row('reorder-overlapping-objects', 'ribbonReorderOverlapping', 'overlap'),
]

/** Align Left … Align Bottom, then the two distributes */
export const ALIGN_ROWS: readonly ArrangeRow[] = [
  align('left', 'ribbonAlignLeft'),
  align('center-h', 'ribbonAlignCenterH'),
  align('right', 'ribbonAlignRight'),
  align('top', 'ribbonAlignTop'),
  align('center-v', 'ribbonAlignMiddle'),
  align('bottom', 'ribbonAlignBottom'),
  align('distribute-h', 'ribbonDistributeH', 'distribute'),
  align('distribute-v', 'ribbonDistributeV', 'distribute'),
]

export const ALIGN_TARGET_ROWS: readonly ArrangeRow[] = [
  { cmd: 'align-to-slide', label: 'ribbonAlignToSlide', needs: 'align', check: 'slide' },
  {
    cmd: 'align-selected-objects',
    label: 'ribbonAlignSelected',
    needs: 'align-selected',
    check: 'selection',
  },
]

export const ROTATE_ROWS: readonly ArrangeRow[] = [
  row('rotate-right', 'ribbonRotateRight'),
  row('rotate-left', 'ribbonRotateLeft'),
  row('flip-vertical', 'ribbonFlipV', 'align'),
  row('flip-horizontal', 'ribbonFlipH', 'align'),
  { cmd: 'format-object', payload: 'size', label: 'ribbonMoreRotationOptions', needs: 'align' },
]

/** The Align and Rotate lists with their dividers */
export const ALIGN_ENTRIES: readonly (ArrangeRow | null)[] = [
  ...ALIGN_ROWS.slice(0, 3),
  null,
  ...ALIGN_ROWS.slice(3, 6),
  null,
  ...ALIGN_ROWS.slice(6),
  null,
  ...ALIGN_TARGET_ROWS,
]
export const ROTATE_ENTRIES: readonly (ArrangeRow | null)[] = [
  ...ROTATE_ROWS.slice(0, 4),
  null,
  ...ROTATE_ROWS.slice(4),
]

/** PowerPoint's Home > Arrange menu; null is a divider */
export const ARRANGE_SECTIONS: ReadonlyArray<{
  title: StringKey | null
  rows: ReadonlyArray<ArrangeEntry>
}> = [
  { title: null, rows: REORDER_ROWS },
  {
    title: 'ribbonOrderObjects',
    rows: [
      row('bring-to-front', 'appCtxBringToFront'),
      row('send-to-back', 'appCtxSendToBack'),
      row('bring-forward', 'appCtxBringForward'),
      row('send-backward', 'appCtxSendBackward'),
    ],
  },
  {
    title: 'ribbonGroupObjects',
    rows: [
      row('group', 'appCtxGroup'),
      row('ungroup', 'appCtxUngroup'),
      row('regroup', 'appCtxRegroup', 'regroup'),
    ],
  },
  {
    title: 'ribbonPositionObjects',
    rows: [
      {
        submenu: 'ribbonAlignMenu',
        icon: 'left',
        rows: ALIGN_ENTRIES,
      },
      { submenu: 'appCtxRotate', icon: 'rotate-right', rows: ROTATE_ENTRIES },
      row('selection-pane', 'ribbonSelectionPaneMore', 'deck'),
    ],
  },
]

/** every plain row of the Arrange menu, submenus opened out */
export const ARRANGE_ROWS: readonly ArrangeRow[] = ARRANGE_SECTIONS.flatMap((sec) =>
  sec.rows.flatMap((entry) =>
    entry === null ? [] : isArrangeSubmenu(entry) ? entry.rows.filter((r) => r !== null) : [entry],
  ),
)

/** the key a row's icon is looked up by */
export const arrangeRowKey = (r: ArrangeRow): string => r.payload ?? r.cmd

/** what the Arrange rows look at to decide whether they would do anything */
export interface ArrangeState {
  hasDoc: boolean
  editing: boolean
  hasSelection: boolean
  canDistribute: boolean
  /** objects picked on the slide */
  picked: number
  /** the slide has at least two objects to put in a new order */
  canReorder: boolean
  /** an object is picked and something overlaps it */
  canReorderOverlap: boolean
  alignTo: AlignTarget
}

export function arrangeRowDisabled(row: ArrangeRow, s: ArrangeState): boolean {
  switch (row.needs) {
    case 'deck':
      return !s.hasDoc
    case 'regroup':
      return !s.hasDoc || s.editing
    case 'distribute':
      return !s.canDistribute
    case 'reorder':
      return !s.hasDoc || !s.canReorder
    case 'overlap':
      return !s.hasDoc || !s.canReorderOverlap
    case 'align-selected':
      return !s.hasSelection || s.picked < 2
    case 'objects':
      return !s.hasSelection || s.editing
    default:
      return !s.hasSelection
  }
}

/**
 * What the align commands align to: one object always aligns to the slide;
 * several align to each other unless Align to Slide was picked.
 */
export function effectiveAlignTarget(preference: AlignTarget | null, picked: number): AlignTarget {
  if (picked < 2) return 'slide'
  return preference ?? 'selection'
}
