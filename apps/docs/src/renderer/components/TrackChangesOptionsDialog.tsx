import { fieldLabel, SpinField } from '@genoffice/ui'
import { useState } from 'react'
import { useI18n } from '../i18n/locale'
import {
  BALLOON_WIDTH_MAX,
  BALLOON_WIDTH_MIN,
  CELL_COLOR_NAMES,
  DEFAULT_TRACK_CHANGES_OPTIONS,
  REV_COLOR_NAMES,
  clampBalloonWidth,
  type CellColorName,
  type ChangedLines,
  type LineColor,
  type RevColor,
  type RevMark,
  type TrackChangesOptions,
} from '../editor/track-changes-options'
import { useModalKeys } from './modal-keys'

type TKey = Parameters<ReturnType<typeof useI18n>['t']>[0]

const MARK_KEYS: Record<RevMark, TKey> = {
  none: 'ribbonTcMarkNone',
  color: 'ribbonTcMarkColorOnly',
  bold: 'ribbonTcMarkBold',
  italic: 'ribbonTcMarkItalic',
  underline: 'ribbonTcMarkUnderline',
  dunderline: 'ribbonTcMarkDoubleUnderline',
  strike: 'ribbonTcMarkStrike',
  dstrike: 'ribbonTcMarkDoubleStrike',
}

const COLOR_KEYS: Record<CellColorName, TKey> = {
  black: 'ribbonTcColorBlack',
  blue: 'ribbonTcColorBlue',
  turquoise: 'ribbonTcColorTurquoise',
  brightGreen: 'ribbonTcColorBrightGreen',
  pink: 'ribbonTcColorPink',
  red: 'ribbonTcColorRed',
  yellow: 'ribbonTcColorYellow',
  white: 'ribbonTcColorWhite',
  darkBlue: 'ribbonTcColorDarkBlue',
  teal: 'ribbonTcColorTeal',
  green: 'ribbonTcColorGreen',
  violet: 'ribbonTcColorViolet',
  darkRed: 'ribbonTcColorDarkRed',
  darkYellow: 'ribbonTcColorDarkYellow',
  gray50: 'ribbonTcColorGray50',
  gray25: 'ribbonTcColorGray25',
  classicRed: 'ribbonTcColorClassicRed',
  classicBlue: 'ribbonTcColorClassicBlue',
  lightBlue: 'ribbonTcColorLightBlue',
  palePink: 'ribbonTcColorPalePink',
  lightYellow: 'ribbonTcColorLightYellow',
  lightOrange: 'ribbonTcColorLightOrange',
}

const LINE_KEYS: Record<ChangedLines, TKey> = {
  outside: 'ribbonTcLinesOutside',
  left: 'ribbonTcLinesLeft',
  right: 'ribbonTcLinesRight',
  none: 'ribbonTcMarkNone',
}

const MARKS = Object.keys(MARK_KEYS) as RevMark[]

interface Props {
  options: TrackChangesOptions
  onApply: (options: TrackChangesOptions) => void
  onClose: () => void
}

/** Word's Review ▸ Tracking ▸ Track Changes Options ▸ Advanced Options. */
export function TrackChangesOptionsDialog({ options, onApply, onClose }: Props) {
  const { t } = useI18n()
  const keys = useModalKeys(onClose)
  const [o, setO] = useState<TrackChangesOptions>(options)
  const [width, setWidth] = useState(String(options.balloonWidth))
  const set = <K extends keyof TrackChangesOptions>(k: K, v: TrackChangesOptions[K]) =>
    setO((prev) => ({ ...prev, [k]: v }))

  const markSelect = (k: keyof TrackChangesOptions, name: string) => (
    <select
      className="dlg-input"
      name={name}
      value={o[k] as RevMark}
      onChange={(e) => set(k, e.target.value as never)}
    >
      {MARKS.map((m) => (
        <option key={m} value={m}>
          {t(MARK_KEYS[m])}
        </option>
      ))}
    </select>
  )
  const colorSelect = (
    k: keyof TrackChangesOptions,
    name: string,
    first: { value: RevColor | LineColor; label: TKey } | null,
    names: readonly CellColorName[] = REV_COLOR_NAMES,
  ) => (
    <select
      className="dlg-input"
      name={name}
      value={o[k] as string}
      onChange={(e) => set(k, e.target.value as never)}
    >
      {first && <option value={first.value}>{t(first.label)}</option>}
      {names.map((c) => (
        <option key={c} value={c}>
          {t(COLOR_KEYS[c])}
        </option>
      ))}
    </select>
  )
  const byAuthor = { value: 'author', label: 'ribbonTcColorByAuthor' } as const
  const colorLabel = (
    <span className="dlg-label tco-color-cell">{fieldLabel(t('ribbonTcColor'))}</span>
  )
  const row = (
    label: TKey,
    markK: keyof TrackChangesOptions,
    colorK: keyof TrackChangesOptions,
    name: string,
  ) => (
    <>
      <span className="dlg-label">{t(label)}</span>
      {markSelect(markK, `${name}-mark`)}
      {colorLabel}
      {colorSelect(colorK, `${name}-color`, byAuthor)}
    </>
  )
  const check = (label: TKey, k: 'trackMoves' | 'trackFormatting' | 'balloonLines') => (
    <label className="dlg-check tco-check">
      <input type="checkbox" checked={o[k]} onChange={(e) => set(k, e.target.checked)} />
      {t(label)}
    </label>
  )
  const submit = () => {
    onApply({ ...o, balloonWidth: clampBalloonWidth(Number(width)) })
    onClose()
  }

  return (
    <div className="modal-backdrop" ref={keys.ref} onKeyDown={keys.onKeyDown}>
      <form
        className="modal dlg review-dlg gs-form tco-dialog tco-options-dialog"
        noValidate
        onSubmit={(e) => {
          e.preventDefault()
          submit()
        }}
      >
        <h2>{t('ribbonTcOptionsTitle')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <fieldset className="dlg-group">
              <legend>{t('ribbonTcMarkup')}</legend>
              <div className="tco-grid dlg-grid">
                {row('ribbonTcInsertions', 'insMark', 'insColor', 'ins')}
                {row('ribbonTcDeletions', 'delMark', 'delColor', 'del')}
                <span className="dlg-label">{t('ribbonTcChangedLines')}</span>
                <select
                  className="dlg-input"
                  name="lines-position"
                  value={o.changedLines}
                  onChange={(e) => set('changedLines', e.target.value as ChangedLines)}
                >
                  {(Object.keys(LINE_KEYS) as ChangedLines[]).map((v) => (
                    <option key={v} value={v}>
                      {t(LINE_KEYS[v])}
                    </option>
                  ))}
                </select>
                {colorLabel}
                {colorSelect('changedLinesColor', 'lines-color', {
                  value: 'auto',
                  label: 'ribbonAutomatic',
                })}
                {row('ribbonTcFormatting', 'fmtMark', 'fmtColor', 'fmt')}
                <span className="dlg-label">{t('ribbonTcComments')}</span>
                {colorSelect('commentColor', 'comment-color', byAuthor)}
              </div>
              {check('ribbonTcTrackFormatting', 'trackFormatting')}
            </fieldset>
            <fieldset className="dlg-group">
              <legend>{t('ribbonTcMoves')}</legend>
              {check('ribbonTcTrackMoves', 'trackMoves')}
              <div className="tco-grid dlg-grid">
                {row('ribbonTcMovedFrom', 'moveFromMark', 'moveFromColor', 'move-from')}
                {row('ribbonTcMovedTo', 'moveToMark', 'moveToColor', 'move-to')}
              </div>
            </fieldset>
            <fieldset className="dlg-group">
              <legend>{t('ribbonTcCellHighlight')}</legend>
              <div className="tco-grid dlg-grid">
                <span className="dlg-label">{t('ribbonTcInsertedCells')}</span>
                {colorSelect('cellIns', 'cell-ins', null, CELL_COLOR_NAMES)}
                <span className="dlg-label">{t('ribbonTcDeletedCells')}</span>
                {colorSelect('cellDel', 'cell-del', null, CELL_COLOR_NAMES)}
                <span className="dlg-label">{t('ribbonTcMergedCells')}</span>
                {colorSelect('cellMerge', 'cell-merge', null, CELL_COLOR_NAMES)}
                <span className="dlg-label">{t('ribbonTcSplitCells')}</span>
                {colorSelect('cellSplit', 'cell-split', null, CELL_COLOR_NAMES)}
              </div>
            </fieldset>
            <fieldset className="dlg-group">
              <legend>{t('ribbonTcBalloons')}</legend>
              <div className="tco-grid dlg-grid">
                <span className="dlg-label">{t('ribbonTcBalloonWidth')}</span>
                <SpinField onStep={(d) => setWidth(String(clampBalloonWidth(Number(width) + d)))}>
                  <input
                    type="number"
                    name="balloon-width"
                    min={BALLOON_WIDTH_MIN}
                    max={BALLOON_WIDTH_MAX}
                    step={1}
                    value={width}
                    onChange={(e) => setWidth(e.target.value)}
                    onBlur={() => setWidth(String(clampBalloonWidth(Number(width))))}
                  />
                </SpinField>
                <span className="dlg-label tco-own-row">{t('ribbonTcBalloonMargin')}</span>
                <select
                  className="dlg-input"
                  name="balloon-margin"
                  value={o.balloonMargin}
                  onChange={(e) => set('balloonMargin', e.target.value as 'right' | 'left')}
                >
                  <option value="right">{t('ribbonTcMarginRight')}</option>
                  <option value="left">{t('ribbonTcMarginLeft')}</option>
                </select>
              </div>
              {check('ribbonTcBalloonLines', 'balloonLines')}
            </fieldset>
          </div>
        </div>
        <div className="modal-actions">
          <button
            type="button"
            onClick={() => {
              setO({ ...DEFAULT_TRACK_CHANGES_OPTIONS })
              setWidth(String(DEFAULT_TRACK_CHANGES_OPTIONS.balloonWidth))
            }}
          >
            {t('ribbonTcReset')}
          </button>
          <div className="tco-actions-right">
            <button type="button" onClick={onClose}>
              {t('ribbonCancel')}
            </button>
            <button type="submit" className="primary">
              {t('ribbonOk')}
            </button>
          </div>
        </div>
      </form>
    </div>
  )
}
