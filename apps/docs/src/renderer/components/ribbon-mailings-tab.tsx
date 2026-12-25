import { RibbonGroup } from '@genoffice/ui/ribbon-group'
import { useEffect, useId, useRef, type KeyboardEvent } from 'react'
import { mergeFieldInstruction } from '@genoffice/docx-engine'
import type { MergeDataSource } from '../../shared/ipc'
import { useI18n } from '../i18n/locale'
import { IconCaret } from './icons'
import { WordIcon } from './word-icons'
import { RbCommand, useCommandGreyed, useRunCommand } from './ribbon-command'
import { type SetDropdown, toggleDropdown } from './ribbon-tabs'
import type { MergeRange } from '../mail-merge/range'

/**
 * The Mailings ribbon tab: the data source, the fields it holds, the preview
 * of a record and the merge.
 *
 * The app holds what the user picked (the data source), which record the
 * preview shows and the merge panel; the tab runs the commands. genoffice#2097.
 */

export interface MailingsTabProps {
  hasDoc: boolean
  dropdown: string | null
  setDropdown: SetDropdown
  /** the data source the user picked, null when there is none yet */
  source: MergeDataSource | null
  /** the record the preview shows */
  recordIndex: number
  onRecordIndex: (index: number | ((index: number) => number)) => void
  /** the records Finish & Merge takes */
  range: MergeRange
  onRange: (range: MergeRange) => void
}

/** a whole number typed into a box, or null when the box holds none */
const typedNumber = (text: string): number | null => {
  const n = Number(text.trim())
  return text.trim() !== '' && Number.isInteger(n) ? n : null
}

/** the merge fields as a list the keys walk: it takes the focus as it opens, and Escape gives it back */
function MergeFieldList({
  title,
  fields,
  onPick,
  onClose,
}: {
  title: string
  fields: string[]
  onPick: (name: string) => void
  onClose: () => void
}) {
  const list = useRef<HTMLDivElement>(null)
  const cameFrom = useRef<HTMLElement | null>(null)
  useEffect(() => {
    cameFrom.current = document.activeElement as HTMLElement | null
    list.current?.querySelector<HTMLElement>('.rb-field-item')?.focus()
  }, [])
  const onKeyDown = (e: KeyboardEvent<HTMLDivElement>) => {
    if (e.key === 'Escape') {
      e.preventDefault()
      e.stopPropagation()
      onClose()
      cameFrom.current?.focus()
      return
    }
    const items = [...e.currentTarget.querySelectorAll<HTMLElement>('.rb-field-item')]
    const at = items.indexOf(document.activeElement as HTMLElement)
    const to = { ArrowDown: at + 1, ArrowUp: at - 1, Home: 0, End: items.length - 1 }[e.key]
    if (to === undefined || items.length === 0) return
    e.preventDefault()
    items[(to + items.length) % items.length]?.focus()
  }
  return (
    <div ref={list} data-rb-panel="" className="rb-field-list" onKeyDown={onKeyDown}>
      <div className="rb-drop-title">{title}</div>
      {fields.map((name) => (
        // command-exempt: picks a row of the list; the list's owner runs insert-field
        <button key={name} className="rb-field-item" onClick={() => onPick(name)}>
          {name}
        </button>
      ))}
    </div>
  )
}

const blurOnEnter = (e: KeyboardEvent<HTMLInputElement>) => {
  if (e.key === 'Enter') e.currentTarget.blur()
}

export function MailingsTab({
  hasDoc,
  dropdown,
  setDropdown,
  source,
  recordIndex,
  onRecordIndex: setRecordIndex,
  range,
  onRange,
}: MailingsTabProps) {
  const { t } = useI18n()

  const records = source?.records ?? []
  const hasRecords = records.length > 0
  const runCommand = useRunCommand()
  const rulesOff = useCommandGreyed('mailings-rules')
  const insertField = (name: string) => {
    runCommand('insert-field', mergeFieldInstruction(name))
    setDropdown(() => null)
  }
  const rangeChoices = [
    ['all', t('ribbonMergeRangeAll')],
    ['current', t('ribbonMergeRangeCurrent')],
    ['custom', t('ribbonMergeRangeCustom')],
  ] as const
  /** what the preview shows: Word draws no text for it, so it is the record box's tip and description */
  const recordStatus = hasRecords
    ? t('ribbonMailingsRecord', { n: recordIndex + 1, total: records.length })
    : t('ribbonMailingsNoSource')
  const statusId = useId()
  /** a From or To box; an emptied To runs to the last record. Word shows only "To" between them */
  const rangeInput = (side: 'from' | 'to', title: string) => {
    const shown = range[side] ?? records.length
    return (
      <label className="layout-num mailings-field">
        {side === 'to' && <span>{title}</span>}
        <input
          type="number"
          min={1}
          max={Math.max(records.length, 1)}
          step={1}
          disabled={!hasRecords || range.kind !== 'custom'}
          aria-label={title}
          key={`${side}:${shown}:${records.length}`}
          defaultValue={hasRecords ? shown : ''}
          onKeyDown={blurOnEnter}
          onBlur={(e) => {
            const typed = typedNumber(e.target.value)
            const next =
              typed === null
                ? side === 'from'
                  ? 1
                  : null
                : Math.min(Math.max(typed, 1), records.length)
            e.target.value = String(next ?? records.length)
            if (next !== range[side]) onRange({ ...range, [side]: next })
          }}
        />
      </label>
    )
  }

  return (
    <>
      <RibbonGroup ownItems label={t('ribbonGroupMailingsCreate')}>
        <div className="ribbon-group-items">
          <RbCommand cmd="tools-envelopes" look="big">
            <WordIcon name="mailEnvelopes" />
          </RbCommand>
          <RbCommand cmd="tools-labels" look="big">
            <WordIcon name="mailLabels" />
          </RbCommand>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupMailingsCreate')}</div>
      </RibbonGroup>

      <div className="ribbon-sep" />

      <RibbonGroup ownItems label={t('ribbonMailingsStart')}>
        <div className="ribbon-group-items">
          <button
            className="rb-big"
            disabled={!hasDoc}
            data-tip={t('ribbonMailingsStartTip')}
            onClick={() => runCommand('mailings-start')}
          >
            <span className="rb-big-icon">
              <WordIcon name="mailStartMerge" />
            </span>
            <span>{t('ribbonMailingsStart')}</span>
          </button>
          <RbCommand cmd="mailings-select-recipients" look="big">
            <WordIcon name="mailSelectRecipients" />
          </RbCommand>
          <RbCommand cmd="mailings-edit-recipients" look="big">
            <WordIcon name="mailEditRecipients" />
          </RbCommand>
          <RbCommand cmd="mailings-filter-recipients" look="big">
            <WordIcon name="mailFilterRecipients" />
          </RbCommand>
        </div>
        <div className="ribbon-group-label">{t('ribbonMailingsStart')}</div>
      </RibbonGroup>

      <div className="ribbon-sep" />

      <RibbonGroup ownItems label={t('ribbonGroupMailingsWriteInsert')}>
        <div className="ribbon-group-items">
          <div className="rb-split-wrap">
            <button
              className="rb-big"
              disabled={!hasDoc || !source || source.fields.length === 0}
              data-tip={t('ribbonMailingsInsertFieldTip')}
              onClick={() => toggleDropdown(setDropdown, 'mergefield')}
            >
              <span className="rb-big-icon">
                <WordIcon name="mailInsertField" />
                <IconCaret />
              </span>
              <span>{t('ribbonMailingsInsertField')}</span>
            </button>
            {dropdown === 'mergefield' && source && (
              <MergeFieldList
                title={t('ribbonMailingsFields')}
                fields={source.fields}
                onPick={insertField}
                onClose={() => setDropdown(() => null)}
              />
            )}
          </div>
          <div className="rb-split-wrap">
            <button
              className="rb-big"
              disabled={rulesOff}
              data-tip={t('ribbonRules')}
              onClick={() => toggleDropdown(setDropdown, 'rules')}
            >
              <span className="rb-big-icon">
                <WordIcon name="mailRules" />
                <IconCaret />
              </span>
              <span>{t('ribbonRules')}</span>
            </button>
            {dropdown === 'rules' && (
              <div data-rb-panel="" className="layout-menu">
                {(
                  [
                    ['ask', 'ribbonRulesAsk'],
                    ['fillIn', 'ribbonRulesFillIn'],
                    ['if', 'ribbonRulesIf'],
                    ['mergeRec', 'ribbonRulesMergeRec'],
                    ['mergeSeq', 'ribbonRulesMergeSeq'],
                    ['next', 'ribbonRulesNext'],
                    ['nextIf', 'ribbonRulesNextIf'],
                    ['set', 'ribbonRulesSet'],
                    ['skipIf', 'ribbonRulesSkipIf'],
                  ] as const
                ).map(([rule, label]) => (
                  <button
                    key={rule}
                    onClick={() => {
                      runCommand('mailings-rules', rule)
                      setDropdown(() => null)
                    }}
                  >
                    {t(label)}
                  </button>
                ))}
              </div>
            )}
          </div>
          <RbCommand cmd="mailings-update-labels" look="big">
            <WordIcon name="mailUpdateLabels" />
          </RbCommand>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupMailingsWriteInsert')}</div>
      </RibbonGroup>

      <div className="ribbon-sep" />

      <RibbonGroup ownItems label={t('ribbonPreviewResults')}>
        <div className="ribbon-group-items">
          <RbCommand cmd="mailings-preview-results" look="big">
            <WordIcon name="mailPreview" />
          </RbCommand>
          <div className="rb-col rb-pair">
            <div className="rb-row">
              <button
                className="rb-icon"
                disabled={!hasRecords}
                data-tip={t('ribbonMailingsFirst')}
                aria-label={t('ribbonMailingsFirst')}
                // command-exempt: steps the tab's own preview record
                onClick={() => setRecordIndex(0)}
              >
                <WordIcon name="mailFirst" />
              </button>
              <button
                className="rb-icon"
                disabled={!hasRecords}
                data-tip={t('ribbonMailingsPrevTip')}
                aria-label={t('ribbonMailingsPrev')}
                // command-exempt: steps the tab's own preview record
                onClick={() => setRecordIndex((index) => Math.max(index - 1, 0))}
              >
                <WordIcon name="mailPrev" />
              </button>
              <label className="layout-num mailings-field mailings-record" data-tip={recordStatus}>
                <input
                  type="number"
                  min={1}
                  max={Math.max(records.length, 1)}
                  step={1}
                  disabled={!hasRecords}
                  aria-label={t('ribbonMailingsRecordBox')}
                  aria-describedby={statusId}
                  key={`${recordIndex}:${records.length}`}
                  defaultValue={hasRecords ? recordIndex + 1 : ''}
                  onKeyDown={blurOnEnter}
                  onBlur={(e) => {
                    const typed = typedNumber(e.target.value)
                    const next =
                      typed === null
                        ? recordIndex
                        : Math.min(Math.max(typed, 1), records.length) - 1
                    e.target.value = String(next + 1)
                    if (next !== recordIndex) setRecordIndex(next)
                  }}
                />
              </label>
              <button
                className="rb-icon"
                disabled={!hasRecords}
                data-tip={t('ribbonMailingsNextTip')}
                aria-label={t('ribbonMailingsNext')}
                // command-exempt: steps the tab's own preview record
                onClick={() => setRecordIndex((index) => Math.min(index + 1, records.length - 1))}
              >
                <WordIcon name="mailNext" />
              </button>
              <button
                className="rb-icon"
                disabled={!hasRecords}
                data-tip={t('ribbonMailingsLast')}
                aria-label={t('ribbonMailingsLast')}
                // command-exempt: steps the tab's own preview record
                onClick={() => setRecordIndex(records.length - 1)}
              >
                <WordIcon name="mailLast" />
              </button>
            </div>
            <div className="rb-row">
              <RbCommand cmd="mailings-find-recipient" look="small">
                <WordIcon name="mailFindRecipient" />
              </RbCommand>
              {/* read out, and the record box's tip; Word draws no text for it */}
              <span
                id={statusId}
                className="mailings-status"
                role="status"
                data-testid="mailings-record-status"
              >
                {recordStatus}
              </span>
            </div>
          </div>
        </div>
        <div className="ribbon-group-label">{t('ribbonPreviewResults')}</div>
      </RibbonGroup>

      <div className="ribbon-sep" />

      <RibbonGroup ownItems label={t('ribbonMergeRange')} icon={<WordIcon name="mailRange" />}>
        <div className="ribbon-group-items">
          <div className="rb-col rb-pair mailings-range">
            <span className="mailings-range-head" aria-hidden="true">
              {t('ribbonMergeRange')}
            </span>
            <div className="rb-split-wrap">
              <button
                className="rb-select mailings-range-select"
                disabled={!hasRecords}
                aria-label={t('ribbonMergeRange')}
                data-tip={t('ribbonMergeRange')}
                onClick={() => toggleDropdown(setDropdown, 'merge-range')}
              >
                <span className="mailings-range-value">
                  {rangeChoices.find(([kind]) => kind === range.kind)?.[1]}
                </span>
                <IconCaret />
              </button>
              {dropdown === 'merge-range' && (
                <div data-rb-panel="" className="layout-menu">
                  {rangeChoices.map(([kind, label]) => (
                    <button
                      key={kind}
                      role="menuitemradio"
                      aria-checked={range.kind === kind}
                      // command-exempt: sets the merge's own range, as the record buttons set its record
                      onClick={() => {
                        onRange({ ...range, kind })
                        setDropdown(() => null)
                      }}
                    >
                      {label}
                      {range.kind === kind ? ' ✓' : ''}
                    </button>
                  ))}
                </div>
              )}
            </div>
            <div className="rb-row">
              {rangeInput('from', t('ribbonMergeRangeFrom'))}
              {rangeInput('to', t('ribbonMergeRangeTo'))}
            </div>
          </div>
        </div>
        <div className="ribbon-group-label">{t('ribbonMergeRange')}</div>
      </RibbonGroup>

      <div className="ribbon-sep" />

      <RibbonGroup ownItems label={t('ribbonGroupMailingsFinish')}>
        <div className="ribbon-group-items">
          <RbCommand cmd="mailings-finish-merge" look="big">
            <WordIcon name="mailFinishMerge" />
          </RbCommand>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupMailingsFinish')}</div>
      </RibbonGroup>
    </>
  )
}
