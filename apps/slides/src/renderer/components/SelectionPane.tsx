import React, { useState } from 'react'
import type { EditGroupMemberOp, SlideObjectRow } from '../../shared/ipc'
import { useI18n } from '../i18n/locale'
import {
  committedName,
  dropStackIndex,
  hideAllTargets,
  lockAllTargets,
  membersOf,
  paneLines,
  selectionAfterRowClick,
  type PaneLine,
} from '../selection-pane'
import { IconEye, IconEyeOff, IconLock, IconLockOpen, IconSidebarCollapse } from './icons'

interface Props {
  rows: SlideObjectRow[]
  selectedIds: string[]
  /** the group whose members are being picked on the slide, if any */
  enteredGroupId: string | null
  onSelect: (ids: string[]) => void
  /** picks one member of a top-level group */
  onSelectMember: (groupId: string, memberId: string) => void
  onSetHidden: (sourceIds: string[], hidden: boolean) => void
  onSetLocked: (sourceIds: string[], locked: boolean) => void
  onRename: (sourceId: string, name: string) => void
  onReorder: (dir: 'forward' | 'backward') => void
  /** moves a top-level object to a place in the stacking order (0 = back) */
  onMove: (sourceId: string, toIndex: number) => void
  /** one member of a group renamed, hidden, locked or moved among the members of its group */
  onEditMember: (groupId: string, nvId: string, edit: EditGroupMemberOp['edit']) => void
  onCollapse: () => void
}

/** PowerPoint's Selection Pane: the slide's objects, frontmost first */
export function SelectionPane({
  rows,
  selectedIds,
  enteredGroupId,
  onSelect,
  onSelectMember,
  onSetHidden,
  onSetLocked,
  onRename,
  onReorder,
  onMove,
  onEditMember,
  onCollapse,
}: Props) {
  const { t } = useI18n()
  const [renaming, setRenaming] = useState<{ sourceId: string; draft: string } | null>(null)
  const [expanded, setExpanded] = useState<ReadonlySet<string>>(new Set())
  /** the dragged row: a top-level object, or a member, which stays among the members of `parentId` */
  const [drag, setDrag] = useState<PaneLine | null>(null)
  const dragId = drag?.sourceId ?? null
  /** the row the dragged one would land above; '' is the end of the list */
  const [dropBefore, setDropBefore] = useState<string | null>(null)
  const all = hideAllTargets(rows)
  const allLock = lockAllTargets(rows)
  const canReorder = selectedIds.length > 0 && !enteredGroupId
  const lines = paneLines(rows, expanded)

  const commitRename = () => {
    const line = lines.find((l) => l.sourceId === renaming?.sourceId)
    const name = line && renaming ? committedName(line, renaming.draft) : null
    setRenaming(null)
    if (!line || !name) return
    if (line.nvId) onEditMember(line.top.sourceId, line.nvId, { name })
    else onRename(line.sourceId, name)
  }

  const toggleExpanded = (key: string) =>
    setExpanded((now) => {
      const next = new Set(now)
      if (!next.delete(key)) next.add(key)
      return next
    })

  const endDrag = () => {
    setDrag(null)
    setDropBefore(null)
  }

  const drop = () => {
    if (drag && dropBefore !== null) {
      const among = drag.parentId ? membersOf(rows, drag.parentId) : rows
      const to = dropStackIndex(among, drag.sourceId, dropBefore === '' ? null : dropBefore)
      if (to !== null) {
        if (drag.nvId) onEditMember(drag.top.sourceId, drag.nvId, { to })
        else onMove(drag.sourceId, to)
      }
    }
    endDrag()
  }

  /** The row a drop over `line` would put the dragged one above ('' = the end), or null when it cannot land there */
  const dropTarget = (line: PaneLine, upper: boolean): string | null => {
    if (!drag) return null
    if (!drag.parentId) {
      // the row the pointer is in the upper half of, else the top-level row after it
      const here = rows.findIndex((r) => r.sourceId === line.top.sourceId)
      const target = upper && line.depth === 0 ? line.top : rows[here + 1]
      return target ? target.sourceId : ''
    }
    if (line.parentId !== drag.parentId) return null
    const among = membersOf(rows, drag.parentId)
    const target = upper ? line : among[among.findIndex((m) => m.sourceId === line.sourceId) + 1]
    return target ? target.sourceId : ''
  }

  const lineSelected = (line: PaneLine): boolean =>
    line.depth === 0
      ? !enteredGroupId && selectedIds.includes(line.sourceId)
      : enteredGroupId === line.top.sourceId &&
        line.memberId === line.sourceId &&
        selectedIds.includes(line.sourceId)

  const moveSelection = (e: React.KeyboardEvent, at: number) => {
    const next = lines[at + (e.key === 'ArrowDown' ? 1 : -1)]
    if (!next) return
    e.preventDefault()
    pick(next, false)
    const list = e.currentTarget.parentElement
    requestAnimationFrame(() =>
      list?.querySelector<HTMLElement>(`[data-row="${CSS.escape(next.sourceId)}"]`)?.focus(),
    )
  }

  const pick = (line: PaneLine, adding: boolean) => {
    if (line.depth === 0) {
      onSelect(selectionAfterRowClick(line.top, enteredGroupId ? [] : selectedIds, adding))
    } else if (!line.top.hidden && !line.hidden && line.memberId) {
      onSelectMember(line.top.sourceId, line.memberId)
    }
  }

  return (
    <aside className="comments-pane selection-pane">
      <div className="ai-panel-header">
        <span className="ai-panel-title">{t('paneSelTitle')}</span>
        <div className="ai-panel-header-actions">
          <button
            className="ai-header-btn"
            onClick={onCollapse}
            data-tip={t('paneSelClose')}
            aria-label={t('paneSelClose')}
          >
            <IconSidebarCollapse size={15} />
          </button>
        </div>
      </div>

      <div className="selection-pane-bar">
        <button
          className="selection-pane-btn"
          disabled={rows.length === 0}
          onClick={() => onSetLocked(allLock.sourceIds, allLock.locked)}
        >
          {allLock.locked || rows.length === 0 ? t('paneSelLockAll') : t('paneSelUnlockAll')}
        </button>
        <button
          className="selection-pane-btn"
          disabled={rows.length === 0}
          onClick={() => onSetHidden(all.sourceIds, all.hidden)}
        >
          {all.hidden || rows.length === 0 ? t('paneSelHideAll') : t('paneSelShowAll')}
        </button>
      </div>

      <div
        className="comments-list selection-pane-list"
        role="tree"
        aria-multiselectable
        aria-label={t('paneSelTitle')}
        onDragOver={(e) => {
          if (dragId === null) return
          e.preventDefault()
          // past the last row: the back of the stack
          if (e.target === e.currentTarget && !drag?.parentId) setDropBefore('')
        }}
        onDrop={(e) => {
          e.preventDefault()
          drop()
        }}
      >
        {rows.length === 0 && (
          <div className="comments-empty">
            <p>{t('paneSelEmpty')}</p>
          </div>
        )}
        {lines.map((line, at) => {
          const row = line.top
          const selected = lineSelected(line)
          const hideLabel = line.hidden ? t('paneSelShow') : t('paneSelHide')
          const lockLabel = line.locked ? t('paneSelUnlock') : t('paneSelLock')
          const open = expanded.has(line.key)
          return (
            <div
              key={`${line.parentId ?? ''}/${line.sourceId}`}
              data-row={line.sourceId}
              role="treeitem"
              tabIndex={selected || (at === 0 && selectedIds.length === 0) ? 0 : -1}
              aria-level={line.depth + 1}
              aria-selected={selected}
              aria-expanded={line.expandable ? open : undefined}
              draggable={renaming === null}
              className={`selection-pane-row${selected ? ' selected' : ''}${
                row.hidden || line.hidden ? ' is-hidden' : ''
              }${dragId === line.sourceId ? ' dragging' : ''}${
                dropBefore === line.sourceId && drag && drag.parentId === line.parentId
                  ? ' drop-before'
                  : ''
              }`}
              style={{ paddingLeft: 8 + line.depth * 16 }}
              onClick={(e) => pick(line, e.shiftKey || e.metaKey || e.ctrlKey)}
              onDoubleClick={() => setRenaming({ sourceId: line.sourceId, draft: line.name })}
              onKeyDown={(e) => {
                if (e.target !== e.currentTarget) return
                // arrows walk the list; they must not also nudge the object on the slide
                if (e.key.startsWith('Arrow')) e.stopPropagation()
                if (e.key === 'ArrowDown' || e.key === 'ArrowUp') moveSelection(e, at)
                else if (line.expandable && (e.key === 'ArrowRight' || e.key === 'ArrowLeft')) {
                  e.preventDefault()
                  if (open !== (e.key === 'ArrowRight')) toggleExpanded(line.key)
                }
              }}
              onDragStart={(e) => {
                e.dataTransfer.effectAllowed = 'move'
                e.dataTransfer.setData('text/plain', line.name)
                setDrag(line)
              }}
              onDragOver={(e) => {
                if (!drag) return
                const box = e.currentTarget.getBoundingClientRect()
                const target = dropTarget(line, e.clientY < box.top + box.height / 2)
                if (target === null) return
                e.preventDefault()
                e.stopPropagation()
                e.dataTransfer.dropEffect = 'move'
                setDropBefore(target)
              }}
              onDragEnd={endDrag}
            >
              {line.expandable ? (
                <button
                  className={`selection-pane-twisty${open ? ' open' : ''}`}
                  aria-label={open ? t('paneSelCollapseGroup') : t('paneSelExpandGroup')}
                  onClick={(e) => {
                    e.stopPropagation()
                    toggleExpanded(line.key)
                  }}
                  onDoubleClick={(e) => e.stopPropagation()}
                >
                  ▸
                </button>
              ) : (
                <span className="selection-pane-twisty" aria-hidden />
              )}
              {renaming?.sourceId === line.sourceId ? (
                <input
                  className="selection-pane-input"
                  autoFocus
                  value={renaming.draft}
                  aria-label={t('paneSelTitle')}
                  onClick={(e) => e.stopPropagation()}
                  onDoubleClick={(e) => e.stopPropagation()}
                  onChange={(e) => setRenaming({ sourceId: line.sourceId, draft: e.target.value })}
                  onBlur={commitRename}
                  onKeyDown={(e) => {
                    e.stopPropagation()
                    if (e.key === 'Enter') commitRename()
                    else if (e.key === 'Escape') setRenaming(null)
                  }}
                />
              ) : (
                <span className="selection-pane-name">{line.name}</span>
              )}
              <button
                className={`selection-pane-lock${line.locked ? ' is-on' : ''}`}
                data-tip={lockLabel}
                aria-label={lockLabel}
                aria-pressed={line.locked}
                disabled={row.hidden || line.hidden}
                onClick={(e) => {
                  e.stopPropagation()
                  if (line.nvId) onEditMember(row.sourceId, line.nvId, { locked: !line.locked })
                  else onSetLocked([row.sourceId], !row.locked)
                }}
                onDoubleClick={(e) => e.stopPropagation()}
              >
                {line.locked ? <IconLock size={16} /> : <IconLockOpen size={16} />}
              </button>
              <button
                className="selection-pane-eye"
                data-tip={hideLabel}
                aria-label={hideLabel}
                aria-pressed={line.hidden}
                onClick={(e) => {
                  e.stopPropagation()
                  if (line.nvId) onEditMember(row.sourceId, line.nvId, { hidden: !line.hidden })
                  else onSetHidden([row.sourceId], !row.hidden)
                }}
                onDoubleClick={(e) => e.stopPropagation()}
              >
                {line.hidden ? <IconEyeOff size={16} /> : <IconEye size={16} />}
              </button>
            </div>
          )
        })}
      </div>

      <div className="selection-pane-bar selection-pane-order">
        <button
          className="selection-pane-btn"
          disabled={!canReorder}
          onClick={() => onReorder('forward')}
        >
          {t('appCtxBringForward')}
        </button>
        <button
          className="selection-pane-btn"
          disabled={!canReorder}
          onClick={() => onReorder('backward')}
        >
          {t('appCtxSendBackward')}
        </button>
      </div>
    </aside>
  )
}
