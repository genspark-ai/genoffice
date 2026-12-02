import React, { type ReactNode } from 'react'
import type { CommandId } from '../../shared/commands'
import {
  arrangeRowDisabled,
  arrangeRowKey,
  isArrangeSubmenu,
  type ArrangeEntry,
  type ArrangeState,
} from '../commands/arrange-menu'
import { useI18n } from '../i18n/locale'
import {
  IconArrange,
  IconBringForward,
  IconBringToFront,
  IconObjAlignBottom,
  IconObjAlignCenterH,
  IconObjAlignLeft,
  IconObjAlignMiddle,
  IconObjAlignRight,
  IconObjAlignTop,
  IconObjDistributeH,
  IconObjDistributeV,
  IconObjFlipH,
  IconObjFlipV,
  IconObjGroup,
  IconPosition,
  IconRotateLeft,
  IconRotateRight,
  IconSelectionPane,
  IconSendBackward,
  IconSendToBack,
} from './icons'
import { RbSubmenu } from './RibbonSubmenu'

export const ARRANGE_ICONS: Record<string, ReactNode> = {
  'reorder-objects': <IconArrange size={20} />,
  'reorder-overlapping-objects': <IconArrange size={20} />,
  'bring-to-front': <IconBringToFront size={20} />,
  'send-to-back': <IconSendToBack size={20} />,
  'bring-forward': <IconBringForward size={20} />,
  'send-backward': <IconSendBackward size={20} />,
  group: <IconObjGroup size={20} />,
  ungroup: <IconObjGroup size={20} loose />,
  regroup: <IconObjGroup size={20} />,
  left: <IconObjAlignLeft size={20} />,
  'center-h': <IconObjAlignCenterH size={20} />,
  right: <IconObjAlignRight size={20} />,
  top: <IconObjAlignTop size={20} />,
  'center-v': <IconObjAlignMiddle size={20} />,
  bottom: <IconObjAlignBottom size={20} />,
  'distribute-h': <IconObjDistributeH size={20} />,
  'distribute-v': <IconObjDistributeV size={20} />,
  'rotate-right': <IconRotateRight size={20} />,
  'rotate-left': <IconRotateLeft size={20} />,
  'flip-horizontal': <IconObjFlipH size={20} />,
  'flip-vertical': <IconObjFlipV size={20} />,
  size: <IconPosition size={20} />,
  'selection-pane': <IconSelectionPane size={20} />,
}

interface Props {
  rows: ReadonlyArray<ArrangeEntry>
  state: ArrangeState
  onRun: (cmd: CommandId, payload?: string) => void
}

/** Rows of an Arrange dropdown: plain commands, dividers, check-marked picks and cascading submenus */
export function ArrangeRows({ rows, state, onRun }: Props) {
  const { t } = useI18n()
  return (
    <>
      {rows.map((entry, i) => {
        if (entry === null) return <div key={i} className="rb-menu-div" />
        if (isArrangeSubmenu(entry)) {
          return (
            <RbSubmenu
              key={i}
              label={t(entry.submenu)}
              glyph={ARRANGE_ICONS[entry.icon]}
              disabled={entry.rows.every((r) => r === null || arrangeRowDisabled(r, state))}
            >
              <ArrangeRows rows={entry.rows} state={state} onRun={onRun} />
            </RbSubmenu>
          )
        }
        const checked = entry.check !== undefined && entry.check === state.alignTo
        return (
          <button
            key={i}
            role={entry.check ? 'menuitemradio' : 'menuitem'}
            aria-checked={entry.check ? checked : undefined}
            data-cmd={entry.payload ? `${entry.cmd}:${entry.payload}` : entry.cmd}
            disabled={arrangeRowDisabled(entry, state)}
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => onRun(entry.cmd, entry.payload)}
          >
            <span className="rb-menu-glyph">
              {entry.check ? (checked ? '✓' : '') : ARRANGE_ICONS[arrangeRowKey(entry)]}
            </span>
            {t(entry.label)}
          </button>
        )
      })}
    </>
  )
}
