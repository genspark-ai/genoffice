import { useEffect, useMemo, useState } from 'react'
import type { Editor } from '@tiptap/core'
import { mergeFieldInstruction } from '@genoffice/docx-engine'
import type { MergeDataSource, MergeOutputMode } from '../../shared/ipc'
import type { PmNode } from '../editor/convert'
import { documentText, previewDocument } from '../mail-merge/template'
import type { MailMergeRequest, MailMergeResponse } from '../mail-merge/output'
import { firstRecordInRange, recordsInRange, type MergeRange } from '../mail-merge/range'
import {
  AVERY_5160,
  clampGridCount,
  customGridLayout,
  envelopeLayout,
  unsupportedLabelBlocks,
  type EnvelopePresetId,
  type MergePageLayout,
} from '../mail-merge/layout'
import { useI18n } from '../i18n/locale'
import { useModalKeys } from './modal-keys'

/**
 * The mail merge panel: the data source, the fields it holds, the preview of
 * one record and the merge itself.
 *
 * The panel asks for things and shows what comes back — the record list comes
 * from the main process, the preview from the merge module, the documents from
 * the app. It holds no merge logic of its own.
 * genoffice#2097.
 */

export interface MailMergePanelProps {
  editor: Editor
  /** the data source the user picked, null when there is none yet */
  source: MergeDataSource | null
  /** open the file dialog and read the recipient list */
  onPickSource: () => void
  /** insert a merge field at the caret */
  onInsertField: (instr: string) => void
  /** build the documents and write them */
  onMerge: (request: MailMergeRequest) => Promise<MailMergeResponse>
  /** the record the preview shows */
  recordIndex: number
  onRecordIndex: (index: number) => void
  /** what Preview Results was answered by the Ask and Fill-in fields, while it is on */
  previewAnswers?: ReadonlyMap<string, string>
  /** the records the merge takes, of those the preview steps through */
  range: MergeRange
  /** the kind of output the panel opens on */
  initialMode?: MergeOutputMode
  /** counts the asks, so the same kind asked for again is taken again */
  pick?: number
  /** turn the document into a sheet of labels on this layout (Update Labels then keeps it in step) */
  onLabelSheet?: (layout: MergePageLayout) => void
  onClose: () => void
}

export function MailMergePanel({
  editor,
  source,
  onPickSource,
  onInsertField,
  onMerge,
  recordIndex,
  onRecordIndex,
  previewAnswers,
  range,
  initialMode = 'perRecord',
  pick,
  onLabelSheet,
  onClose,
}: MailMergePanelProps) {
  const { t } = useI18n()
  const modalKeys = useModalKeys(onClose)
  const [mode, setMode] = useState<MergeOutputMode>(initialMode)
  // the menu still runs while the panel is open: Labels after Envelopes changes the kind
  useEffect(() => setMode(initialMode), [initialMode, pick])
  const [namePattern, setNamePattern] = useState('')
  // the label stock: the built-in sheet, or an even custom grid on Letter/A4
  const [labelStock, setLabelStock] = useState<'avery5160' | 'custom'>('avery5160')
  const [paper, setPaper] = useState<'letter' | 'a4'>('letter')
  const [gridColumns, setGridColumns] = useState(3)
  const [gridRows, setGridRows] = useState(10)
  const [envelopeSize, setEnvelopeSize] = useState<EnvelopePresetId>('size10')
  const [busy, setBusy] = useState(false)
  const [error, setError] = useState('')
  const [done, setDone] = useState('')

  /** the paper the label or envelope modes print on, from the options above */
  const layoutOf = (): MergePageLayout | undefined => {
    if (mode === 'labels') {
      return labelStock === 'avery5160'
        ? AVERY_5160
        : customGridLayout(paper, gridColumns, gridRows)
    }
    if (mode === 'envelopes') return envelopeLayout(envelopeSize)
    return undefined
  }

  // a label cell only takes paragraphs: tell the user when the template has
  // blocks the sheet would drop, instead of letting the merge waste a sheet
  const droppedLabelBlocks = useMemo(
    () => (mode === 'labels' ? unsupportedLabelBlocks(editor.getJSON() as PmNode) : 0),
    [editor, mode],
  )

  const records = source?.records ?? []
  const merged = recordsInRange(records, range, recordIndex)
  // the template with this record's values in it, as the user reads it
  const preview = useMemo(() => {
    if (!source?.records[recordIndex]) return ''
    return documentText(
      previewDocument(editor.getJSON() as PmNode, source.records, recordIndex, previewAnswers),
    )
  }, [editor, source, recordIndex, previewAnswers])

  const insertField = (name: string) => {
    onInsertField(mergeFieldInstruction(name))
  }

  const runMerge = async () => {
    if (!source || merged.length === 0) return
    setBusy(true)
    setError('')
    setDone('')
    try {
      const result = await onMerge({
        mode,
        records: merged,
        firstRecord: firstRecordInRange(range, recordIndex),
        fields: source.fields,
        namePattern,
        layout: layoutOf(),
      })
      if (result.canceled) {
        setBusy(false)
        return
      }
      if (!result.ok) {
        setError(result.error ?? t('ribbonMailingsMergeFailed'))
        setBusy(false)
        return
      }
      setDone(t('ribbonMailingsMerged', { n: result.count ?? merged.length }))
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err))
    } finally {
      setBusy(false)
    }
  }

  return (
    <div className="modal-backdrop" ref={modalKeys.ref} onKeyDown={modalKeys.onKeyDown}>
      <div className="modal dlg review-dlg modal-mailmerge">
        <h2>{t('ribbonMailingsPanelTitle')}</h2>
        <div className="dlg-body">
          <div className="dlg-group mailmerge-section">
            <div className="mailmerge-label">{t('ribbonMailingsSource')}</div>
            <div className="modal-row">
              <span className="mailmerge-source-name">
                {source ? source.name : t('ribbonMailingsNoSource')}
              </span>
              <button className="dlg-options" onClick={onPickSource}>
                {t('ribbonMailingsSelectSource')}
              </button>
            </div>
          </div>

          <div className="dlg-group mailmerge-section">
            <div className="mailmerge-label">{t('ribbonMailingsFields')}</div>
            {source && source.fields.length > 0 ? (
              <div className="mailmerge-fields">
                {source.fields.map((name) => (
                  <button
                    key={name}
                    className="mailmerge-field"
                    data-tip={t('ribbonMailingsInsertFieldTip')}
                    onClick={() => insertField(name)}
                  >
                    {name}
                  </button>
                ))}
              </div>
            ) : (
              <div className="mailmerge-empty">{t('ribbonMailingsNoFields')}</div>
            )}
          </div>

          {source && records.length > 0 && (
            <div className="dlg-group mailmerge-section">
              <div className="mailmerge-label">{t('ribbonMailingsPreview')}</div>
              <div className="modal-row">
                <button
                  className="dlg-options"
                  disabled={recordIndex <= 0}
                  onClick={() => onRecordIndex(recordIndex - 1)}
                >
                  {t('ribbonMailingsPrev')}
                </button>
                <span className="mailmerge-counter">
                  {t('ribbonMailingsRecord', { n: recordIndex + 1, total: records.length })}
                </span>
                <button
                  className="dlg-options"
                  disabled={recordIndex >= records.length - 1}
                  onClick={() => onRecordIndex(recordIndex + 1)}
                >
                  {t('ribbonMailingsNext')}
                </button>
              </div>
              <pre className="dlg-preview mailmerge-preview">{preview}</pre>
            </div>
          )}

          {source && records.length > 0 && (
            <div className="dlg-group mailmerge-section">
              <div className="mailmerge-label">{t('ribbonMailingsOutput')}</div>
              <div className="modal-row">
                <label className="dlg-check mailmerge-radio">
                  <input
                    type="radio"
                    name="mailmerge-output"
                    checked={mode === 'perRecord'}
                    onChange={() => setMode('perRecord')}
                  />
                  {t('ribbonMailingsOutputPerRecord')}
                </label>
                <label className="dlg-check mailmerge-radio">
                  <input
                    type="radio"
                    name="mailmerge-output"
                    checked={mode === 'single'}
                    onChange={() => setMode('single')}
                  />
                  {t('ribbonMailingsOutputSingle')}
                </label>
              </div>
              <div className="modal-row">
                <label className="dlg-check mailmerge-radio">
                  <input
                    type="radio"
                    name="mailmerge-output"
                    checked={mode === 'labels'}
                    onChange={() => setMode('labels')}
                  />
                  {t('ribbonMailingsOutputLabels')}
                </label>
                <label className="dlg-check mailmerge-radio">
                  <input
                    type="radio"
                    name="mailmerge-output"
                    checked={mode === 'envelopes'}
                    onChange={() => setMode('envelopes')}
                  />
                  {t('ribbonMailingsOutputEnvelopes')}
                </label>
              </div>
              {mode === 'labels' && (
                <div className="mailmerge-pattern">
                  <label className="dlg-check mailmerge-radio">
                    <input
                      type="radio"
                      name="mailmerge-stock"
                      checked={labelStock === 'avery5160'}
                      onChange={() => setLabelStock('avery5160')}
                    />
                    {t('ribbonMailingsStock5160')}
                  </label>
                  <label className="dlg-check mailmerge-radio">
                    <input
                      type="radio"
                      name="mailmerge-stock"
                      checked={labelStock === 'custom'}
                      onChange={() => setLabelStock('custom')}
                    />
                    {t('ribbonMailingsStockCustom')}
                  </label>
                  {droppedLabelBlocks > 0 && (
                    <div className="mailmerge-note">
                      {t('ribbonMailingsLabelsDroppedHint', { n: droppedLabelBlocks })}
                    </div>
                  )}
                  {labelStock === 'custom' && (
                    <div className="modal-row">
                      <select
                        className="dlg-input"
                        value={paper}
                        onChange={(e) => setPaper(e.target.value as 'letter' | 'a4')}
                      >
                        <option value="letter">Letter</option>
                        <option value="a4">A4</option>
                      </select>
                      <label>
                        {t('ribbonMailingsLabelColumns')}
                        <input
                          className="dlg-input"
                          type="number"
                          min={1}
                          max={20}
                          value={gridColumns}
                          onChange={(e) => setGridColumns(clampGridCount(Number(e.target.value)))}
                        />
                      </label>
                      <label>
                        {t('ribbonMailingsLabelRows')}
                        <input
                          className="dlg-input"
                          type="number"
                          min={1}
                          max={20}
                          value={gridRows}
                          onChange={(e) => setGridRows(clampGridCount(Number(e.target.value)))}
                        />
                      </label>
                    </div>
                  )}
                  <div className="modal-row">
                    <button
                      className="dlg-options"
                      name="createLabelSheet"
                      disabled={!onLabelSheet || !editor.isEditable}
                      onClick={() => {
                        const layout = layoutOf()
                        if (layout) onLabelSheet?.(layout)
                      }}
                    >
                      {t('ribbonMailingsCreateSheet')}
                    </button>
                  </div>
                </div>
              )}
              {mode === 'envelopes' && (
                <>
                  <label className="mailmerge-pattern">
                    {t('ribbonMailingsEnvelopeSize')}
                    <select
                      className="dlg-input"
                      value={envelopeSize}
                      onChange={(e) => setEnvelopeSize(e.target.value as EnvelopePresetId)}
                    >
                      <option value="size10">Size 10</option>
                      <option value="dl">DL</option>
                      <option value="c5">C5</option>
                      <option value="c6">C6</option>
                    </select>
                  </label>
                  <div className="mailmerge-note">{t('ribbonMailingsEnvelopeNote')}</div>
                </>
              )}
              {(mode === 'perRecord' || mode === 'envelopes') && (
                <label className="mailmerge-pattern">
                  {t('ribbonMailingsNamePattern')}
                  <input
                    className="dlg-input"
                    value={namePattern}
                    placeholder={t('ribbonMailingsNamePatternPh')}
                    onChange={(e) => setNamePattern(e.target.value)}
                  />
                </label>
              )}
            </div>
          )}

          {error && <div className="modal-error">{error}</div>}
          {done && <div className="mailmerge-done">{done}</div>}
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonMailingsClose')}</button>
          {source && records.length > 0 && (
            <button
              className="btn-primary"
              disabled={busy || merged.length === 0}
              onClick={() => void runMerge()}
            >
              {t('ribbonMailingsFinish')}
            </button>
          )}
        </div>
      </div>
    </div>
  )
}
