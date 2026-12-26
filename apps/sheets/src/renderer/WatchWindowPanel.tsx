import { useEffect, useState } from 'react'

import { formatAddress } from '@genoffice/xlsx-gateway/domain/cell-address'
import { useI18n } from './i18n/locale'
import { PanelGlyph } from './panel-glyphs'

/// One watched cell, addressed by stable ids so sheet renames survive.
export interface WatchCell {
  readonly sheetId: string
  readonly row: number
  readonly column: number
}

export interface WatchRowValue {
  readonly sheetName: string
  readonly value: string
  readonly formula: string
}

export function watchKey(cell: WatchCell): string {
  return `${cell.sheetId}:${cell.row}:${cell.column}`
}

/// Excel's Watch Window: a floating, non-modal panel pinning cells whose
/// value/formula update live. Values are polled while open — recalc has no
/// single completion event the panel could subscribe to from here, and the
/// handful of watched cells make polling effectively free.
export function WatchWindowPanel({
  watches,
  onResolve,
  onAddSelection,
  onRemove,
  onClose,
}: {
  readonly watches: readonly WatchCell[]
  /// null = the sheet is gone; the row renders struck through.
  readonly onResolve: (cell: WatchCell) => WatchRowValue | null
  readonly onAddSelection: () => void
  readonly onRemove: (key: string) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [, setTick] = useState(0)
  useEffect(() => {
    const timer = setInterval(() => setTick((value) => value + 1), 800)
    return () => clearInterval(timer)
  }, [])
  return (
    <section className="modal dlg tool-window" role="dialog" aria-label={t('appWatchWindow')}>
      <button type="button" className="fr-close" aria-label={t('appClose')} onClick={onClose}>
        <PanelGlyph name="close" />
      </button>
      <h2>{t('appWatchWindow')}</h2>
      <div className="dlg-body">
        {watches.length === 0 ? (
          <p className="dlg-note">{t('appWatchEmpty')}</p>
        ) : (
          <div className="dlg-table">
            <table>
              <thead>
                <tr>
                  <th>{t('appWatchSheet')}</th>
                  <th>{t('appWatchCell')}</th>
                  <th>{t('appWatchValue')}</th>
                  <th>{t('appWatchFormula')}</th>
                  <th />
                </tr>
              </thead>
              <tbody>
                {watches.map((cell) => {
                  const resolved = onResolve(cell)
                  return (
                    <tr key={watchKey(cell)} className={resolved ? undefined : 'watch-gone'}>
                      <td>{resolved?.sheetName ?? '—'}</td>
                      <td>{formatAddress(cell.row, cell.column)}</td>
                      <td>{resolved?.value ?? ''}</td>
                      <td className="tool-window-text" title={resolved?.formula || undefined}>
                        {resolved?.formula ?? ''}
                      </td>
                      <td className="tool-window-tools">
                        <button
                          type="button"
                          data-tip={t('appDeleteLabel')}
                          aria-label={t('appDeleteLabel')}
                          onClick={() => onRemove(watchKey(cell))}
                        >
                          <PanelGlyph name="delete" />
                        </button>
                      </td>
                    </tr>
                  )
                })}
              </tbody>
            </table>
          </div>
        )}
      </div>
      <div className="modal-actions">
        <button type="button" onClick={onClose}>
          {t('appClose')}
        </button>
        <button type="button" className="primary" onClick={onAddSelection}>
          {t('appWatchAdd')}
        </button>
      </div>
    </section>
  )
}
