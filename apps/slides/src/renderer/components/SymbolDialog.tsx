/**
 * Insert › Symbol…: a character grid by subset. Insert types the picked
 * character at the caret of the text being edited and leaves the dialog open
 * for the next one. The backdrop is a keep-edit region, so the text edit
 * stays open underneath.
 */
import { useState } from 'react'
import { useModalDialog } from './modal-dialog'
import { useI18n } from '../i18n/locale'
import { SYMBOL_SUBSETS, getRecentSymbols, pushRecentSymbol } from '../symbols'

export function SymbolDialog({
  onInsert,
  onClose,
}: {
  onInsert: (symbol: string) => void
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [subset, setSubset] = useState(0)
  const [symbol, setSymbol] = useState(SYMBOL_SUBSETS[0]!.chars[0]!)
  const [recent, setRecent] = useState(getRecentSymbols)

  const insert = (picked = symbol) => {
    setRecent(pushRecentSymbol(picked))
    onInsert(picked)
  }
  const cell = (char: string, key: string) => (
    <button
      key={key}
      type="button"
      className={`symbol-cell${char === symbol ? ' selected' : ''}`}
      aria-pressed={char === symbol}
      // the caret stays in the text being edited
      onMouseDown={(e) => e.preventDefault()}
      onClick={() => setSymbol(char)}
      onDoubleClick={() => insert(char)}
    >
      {char}
    </button>
  )

  return (
    <div className="modal-backdrop" data-keep-edit="" onClick={onClose}>
      <div className="modal symbol-dlg" {...dialogProps} onClick={(e) => e.stopPropagation()}>
        <h2 id={titleId}>{t('ribbonSymbol')}</h2>
        <label>
          {t('ribbonSymSubset')}
          <select
            value={subset}
            onChange={(e) => {
              const next = Number(e.target.value)
              setSubset(next)
              setSymbol(SYMBOL_SUBSETS[next]!.chars[0]!)
            }}
          >
            {SYMBOL_SUBSETS.map((s, i) => (
              <option key={s.key} value={i}>
                {t(s.key)}
              </option>
            ))}
          </select>
        </label>
        <div className="symbol-grid" role="group" aria-label={t(SYMBOL_SUBSETS[subset]!.key)}>
          {SYMBOL_SUBSETS[subset]!.chars.map((char) => cell(char, char))}
        </div>
        {recent.length > 0 && (
          <>
            <div className="symbol-recent-label">{t('ribbonSymRecent')}</div>
            <div
              className="symbol-grid symbol-recent"
              role="group"
              aria-label={t('ribbonSymRecent')}
            >
              {recent.map((char) => cell(char, `recent-${char}`))}
            </div>
          </>
        )}
        <div className="modal-actions">
          <button onMouseDown={(e) => e.preventDefault()} onClick={onClose}>
            {t('paneCsdClose')}
          </button>
          <button
            className="primary"
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => insert()}
          >
            {t('ribbonInsert')}
          </button>
        </div>
      </div>
    </div>
  )
}
