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
import { FL_STACK, Fl, Og, Sg } from './ribbon-glyphs'
import { RbSubmenu } from './RibbonSubmenu'
import { MenuCheck } from './menu-check'

/** Arrange menu rows: Office's 16px menu glyph before each name (as in Docs' Arrange menus) */
export const ARRANGE_ICONS: Record<string, ReactNode> = {
  // both reorder views show the same stack of objects, one meaning, one glyph
  'reorder-objects': <Fl name="reorderObjects" size={FL_STACK} />,
  'reorder-overlapping-objects': <Fl name="reorderObjects" size={FL_STACK} />,
  'bring-to-front': <Sg name="arrangeToFront" size={FL_STACK} />,
  'send-to-back': <Sg name="arrangeToBack" size={FL_STACK} />,
  'bring-forward': <Og name="arrangeForward" size={FL_STACK} />,
  'send-backward': <Og name="arrangeBackward" size={FL_STACK} />,
  group: <Og name="arrangeGroup" size={FL_STACK} />,
  ungroup: <Sg name="arrangeUngroup" size={FL_STACK} />,
  regroup: <Sg name="arrangeRegroup" size={FL_STACK} />,
  left: <Fl name="objAlignLeft" size={FL_STACK} />,
  'center-h': <Fl name="objAlignCenter" size={FL_STACK} />,
  right: <Fl name="objAlignRight" size={FL_STACK} />,
  top: <Fl name="objAlignTop" size={FL_STACK} />,
  'center-v': <Fl name="objAlignMiddle" size={FL_STACK} />,
  bottom: <Fl name="objAlignBottom" size={FL_STACK} />,
  'distribute-h': <Fl name="distributeH" size={FL_STACK} />,
  'distribute-v': <Fl name="distributeV" size={FL_STACK} />,
  'rotate-right': <Og name="arrangeRotate" size={FL_STACK} />,
  'rotate-left': <Sg name="arrangeRotateLeft" size={FL_STACK} />,
  'flip-horizontal': <Fl name="flipHorizontal" size={FL_STACK} />,
  'flip-vertical': <Fl name="flipVertical" size={FL_STACK} />,
  size: <Fl name="formatPane" size={FL_STACK} />,
  'selection-pane': <Og name="arrangeSelectionPane" size={FL_STACK} />,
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
        if (entry === null) return <div key={i} className="rb-menu-sep" />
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
            className={checked ? 'active' : ''}
            data-cmd={entry.payload ? `${entry.cmd}:${entry.payload}` : entry.cmd}
            disabled={arrangeRowDisabled(entry, state)}
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => onRun(entry.cmd, entry.payload)}
          >
            <span className="rb-menu-glyph">
              {entry.check ? checked ? <MenuCheck /> : null : ARRANGE_ICONS[arrangeRowKey(entry)]}
            </span>
            {t(entry.label)}
          </button>
        )
      })}
    </>
  )
}
