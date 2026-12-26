import { useState } from 'react'
import type { Editor } from '@tiptap/core'
import type { Command } from '@tiptap/pm/state'
import { useI18n } from '../i18n/locale'
import {
  canShiftCells,
  deleteCells,
  editableOrToast,
  insertCells,
  insertRowsOrColumns,
  splitCellsInto,
  type DeleteCellsMode,
  type InsertCellsMode,
} from '../editor/table-ops'
import { useModalKeys } from './modal-keys'
import { dialogTitle, NumberSpin, SpinField } from '@genoffice/ui'
import { LengthInput } from './LengthInput'
import { TWIPS_PER_CM } from '../list-presets'
import { applyTableValue, tableValueOf, type TableValue } from './TablePropertiesDialog'

export type TableDialogKind =
  | 'properties'
  | 'splitCells'
  | 'insertCells'
  | 'deleteCells'
  | 'cellMargins'
  | 'textToTable'
  | 'tableToText'
  | 'formula'

/** Word's small table dialogs: Split Cells… / Insert Cells… / Delete Cells… */

interface DialogProps {
  editor: Editor
  onClose: () => void
}

function runAndClose(editor: Editor, command: Command, onClose: () => void) {
  if (editableOrToast(editor)) {
    editor.view.focus()
    command(editor.state, editor.view.dispatch)
  }
  onClose()
}

function Frame({
  title,
  onClose,
  onOk,
  okDisabled,
  children,
  className,
}: {
  title: string
  onClose: () => void
  onOk: () => void
  okDisabled?: boolean
  children: React.ReactNode
  className: string
}) {
  const { t } = useI18n()
  const keys = useModalKeys(onClose)
  return (
    <div className="modal-backdrop" ref={keys.ref} onKeyDown={keys.onKeyDown}>
      <form
        className={`modal gs-form table-small-dialog dlg pg-dlg ${className}`}
        onSubmit={(e) => {
          e.preventDefault()
          if (!okDisabled) onOk()
        }}
      >
        <h2>{title}</h2>
        <div className="dlg-body">{children}</div>
        <div className="modal-actions">
          <button type="button" onClick={onClose}>
            {t('ribbonCancel')}
          </button>
          <button type="submit" className="primary" disabled={okDisabled}>
            {t('ribbonOk')}
          </button>
        </div>
      </form>
    </div>
  )
}

export function SplitCellsDialog({ editor, onClose }: DialogProps) {
  const { t } = useI18n()
  const [cols, setCols] = useState(2)
  const [rows, setRows] = useState(1)
  const [mergeFirst, setMergeFirst] = useState(true)
  const num = (value: number, set: (n: number) => void, label: string) => (
    <label className="dlg-field">
      <span className="dlg-label">{label}</span>
      <NumberSpin>
        <input
          type="number"
          min={1}
          max={50}
          value={value}
          onChange={(e) => set(Math.min(50, Math.max(1, Math.round(Number(e.target.value) || 1))))}
        />
      </NumberSpin>
    </label>
  )
  return (
    <Frame
      className="split-cells-dialog"
      title={dialogTitle(t('ribbonSplitCellsDialog'))}
      onClose={onClose}
      okDisabled={rows === 1 && cols === 1}
      onOk={() => runAndClose(editor, splitCellsInto(rows, cols, mergeFirst), onClose)}
    >
      <div className="table-dialog-grid dlg-grid pg-fields">
        {num(cols, setCols, t('ribbonTableColsLabel'))}
        {num(rows, setRows, t('ribbonTableRowsLabel'))}
      </div>
      <label className="table-dialog-check dlg-check">
        <input
          type="checkbox"
          checked={mergeFirst}
          onChange={(e) => setMergeFirst(e.target.checked)}
        />
        {t('ribbonMergeBeforeSplit')}
      </label>
    </Frame>
  )
}

type InsertWhere = InsertCellsMode | 'above' | 'below' | 'left' | 'right'

const isShift = (where: InsertWhere): where is InsertCellsMode =>
  where === 'shiftRight' || where === 'shiftDown'

export function InsertCellsDialog({
  editor,
  onClose,
  sectionContentWidthPx,
}: DialogProps & { sectionContentWidthPx: number }) {
  const { t } = useI18n()
  const shiftAllowed: Record<InsertCellsMode, boolean> = {
    shiftRight: canShiftCells(editor.state, 'row'),
    shiftDown: canShiftCells(editor.state, 'column'),
  }
  const [where, setWhere] = useState<InsertWhere>('below')
  const [count, setCount] = useState(1)
  const options: Array<[InsertWhere, string]> = [
    ['shiftRight', t('ribbonInsertShiftRight')],
    ['shiftDown', t('ribbonInsertShiftDown')],
    ['above', t('ribbonInsertAbove')],
    ['below', t('ribbonInsertBelow')],
    ['left', t('ribbonInsertLeft')],
    ['right', t('ribbonInsertRight')],
  ]
  return (
    <Frame
      className="insert-cells-dialog"
      title={dialogTitle(t('ribbonInsertCells'))}
      onClose={onClose}
      onOk={() =>
        runAndClose(
          editor,
          isShift(where)
            ? insertCells(where)
            : insertRowsOrColumns(count, where, sectionContentWidthPx),
          onClose,
        )
      }
    >
      <div className="table-dialog-radios" role="radiogroup">
        {options.map(([value, label]) => {
          const enabled = !isShift(value) || shiftAllowed[value]
          return (
            <label key={value} className={enabled ? 'dlg-check' : 'dlg-check disabled'}>
              <input
                type="radio"
                name="insert-cells-where"
                disabled={!enabled}
                checked={where === value}
                onChange={() => setWhere(value)}
              />
              {label}
            </label>
          )
        })}
      </div>
      <div className="dlg-grid pg-fields">
        <label className="dlg-field">
          <span className="dlg-label">{t('ribbonInsertCount')}</span>
          {/* shifting inserts as many cells as are selected */}
          <NumberSpin disabled={isShift(where)}>
            <input
              type="number"
              min={1}
              max={100}
              value={count}
              disabled={isShift(where)}
              onChange={(e) =>
                setCount(Math.min(100, Math.max(1, Math.round(Number(e.target.value) || 1))))
              }
            />
          </NumberSpin>
        </label>
      </div>
      {!(shiftAllowed.shiftRight && shiftAllowed.shiftDown) && (
        <p className="modal-desc">{t('ribbonShiftBlockedByMerge')}</p>
      )}
    </Frame>
  )
}

export function DeleteCellsDialog({ editor, onClose }: DialogProps) {
  const { t } = useI18n()
  const leftAllowed = canShiftCells(editor.state, 'row')
  const upAllowed = canShiftCells(editor.state, 'column')
  const [mode, setMode] = useState<DeleteCellsMode>(leftAllowed ? 'shiftLeft' : 'row')
  const options: Array<[DeleteCellsMode, string, boolean]> = [
    ['shiftLeft', t('ribbonDeleteShiftLeft'), leftAllowed],
    ['shiftUp', t('ribbonDeleteShiftUp'), upAllowed],
    ['row', t('ribbonDeleteEntireRow'), true],
    ['column', t('ribbonDeleteEntireColumn'), true],
  ]
  return (
    <Frame
      className="delete-cells-dialog"
      title={dialogTitle(t('ribbonDeleteCells'))}
      onClose={onClose}
      onOk={() => runAndClose(editor, deleteCells(mode), onClose)}
    >
      <div className="table-dialog-radios" role="radiogroup">
        {options.map(([value, label, enabled]) => (
          <label key={value} className={enabled ? 'dlg-check' : 'dlg-check disabled'}>
            <input
              type="radio"
              name="delete-cells-mode"
              disabled={!enabled}
              checked={mode === value}
              onChange={() => setMode(value)}
            />
            {label}
          </label>
        ))}
      </div>
      {!(leftAllowed && upAllowed) && (
        <p className="modal-desc">{t('ribbonShiftBlockedByMerge')}</p>
      )}
    </Frame>
  )
}

type MarginKey = 'marginTopCm' | 'marginBottomCm' | 'marginLeftCm' | 'marginRightCm'

/** Table Layout ▸ Cell Margins: Word's Table Options dialog (default cell margins only) */
export function CellMarginsDialog({
  editor,
  onClose,
  sectionContentWidthPx,
}: DialogProps & { sectionContentWidthPx: number }) {
  const { t } = useI18n()
  const [value, setValue] = useState<TableValue>(() =>
    tableValueOf(editor.getAttributes('docTable')),
  )
  const fields: Array<[MarginKey, string]> = [
    ['marginTopCm', t('ribbonMarginTop')],
    ['marginLeftCm', t('ribbonMarginLeft')],
    ['marginBottomCm', t('ribbonMarginBottom')],
    ['marginRightCm', t('ribbonMarginRight')],
  ]
  return (
    <Frame
      className="cell-margins-dialog"
      title={t('ribbonTableOptions')}
      onClose={onClose}
      onOk={() => {
        if (editableOrToast(editor)) {
          applyTableValue(editor, value, new Set(['margins']), sectionContentWidthPx)
        }
        onClose()
      }}
    >
      <p className="modal-desc pg-caption">{t('ribbonCellMargins')}</p>
      <div className="dlg-panel">
        <div className="table-properties-grid dlg-grid">
          {fields.map(([key, label]) => (
            <label key={key} className="dlg-field">
              <span className="dlg-label">{label}</span>
              <SpinField>
                <LengthInput
                  value={Math.round(value[key] * TWIPS_PER_CM)}
                  min={0}
                  max={50 * TWIPS_PER_CM}
                  ariaLabel={label}
                  live
                  onCommit={(twips) =>
                    setValue((prev) => ({ ...prev, [key]: (twips ?? 0) / TWIPS_PER_CM }))
                  }
                />
              </SpinField>
            </label>
          ))}
        </div>
      </div>
    </Frame>
  )
}
