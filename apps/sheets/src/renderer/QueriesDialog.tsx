import { useEffect, useState } from 'react'

import type { WorkbookQueriesResult } from '../shared/desktop-api'
import { useI18n } from './i18n/locale'
import { useErrorSlot } from './error-slot'
import { useModalDialog } from './modal-dialog'

type Query = WorkbookQueriesResult[number]

const KIND_KEY = {
  powerQuery: 'dlgQueriesKindPowerQuery',
  web: 'dlgQueriesKindWeb',
  text: 'dlgQueriesKindText',
  database: 'dlgQueriesKindDatabase',
  other: 'dlgQueriesKindOther',
} as const

/// `'My Sheet'!A1:C21`, the form Go To resolves
function qualifiedRange(destination: NonNullable<Query['destination']>): string {
  return `'${destination.sheet.replaceAll("'", "''")}'!${destination.range}`
}

/// Data › Queries & Connections (genoffice#2051): the workbook's Power Query
/// queries and data connections, and where each one's rows are loaded.
/// Clicking a loaded query selects its rows. A loaded query the app can
/// refresh (a web query, genoffice#2363) ends with a Refresh button that runs
/// the Data menu's refresh; the dialog closes on it and the status bar reports
/// the outcome. The other queries stay in the file for Excel.
export function QueriesDialog({
  load,
  onGo,
  refreshable = [],
  onRefresh,
  onClose,
}: {
  readonly load: () => Promise<WorkbookQueriesResult>
  /// Returns an error message, or null on success (Go To's resolver).
  readonly onGo: (ref: string) => string | null
  /// the connections the app can refresh; a row's is the one with its name
  readonly refreshable?: readonly { readonly id: string; readonly name: string }[]
  /// Refreshes a connection by id (the Data menu's refresh command)
  readonly onRefresh?: (connectionId: string) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [queries, setQueries] = useState<WorkbookQueriesResult | null>(null)
  const [failed, setFailed] = useState(false)
  const [goError, setGoError] = useState<string | null>(null)

  useEffect(() => {
    let alive = true
    load().then(
      (result) => alive && setQueries(result),
      () => alive && setFailed(true),
    )
    return () => {
      alive = false
    }
    // load once per open; the dialog is remounted for the next workbook
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])

  const go = (destination: NonNullable<Query['destination']>): void => {
    const failure = onGo(qualifiedRange(destination))
    if (failure === null) onClose()
    else setGoError(failure)
  }

  // a connection-only row has nowhere to write the refreshed rows
  const refreshConnection = (query: Query) =>
    query.destination && onRefresh ? refreshable.find((c) => c.name === query.name) : undefined

  const refresh = (connectionId: string): void => {
    onRefresh?.(connectionId)
    onClose()
  }

  const rows = queries ?? []
  const message = goError ?? (failed ? t('dlgQueriesError') : null)
  const { slot } = useErrorSlot(message === null ? null : { field: null, text: message })
  const modal = useModalDialog(onClose)
  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        className="modal dlg queries-dlg"
        role="dialog"
        {...modal}
        aria-label={t('dlgQueriesTitle')}
      >
        <h2>{t('dlgQueriesTitle')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div className="dlg-table">
              <table>
                <thead>
                  <tr>
                    <th>{t('dlgFcCategory')}</th>
                    <th>{t('dlgNmName')}</th>
                    <th>{t('dlgQueriesDescription')}</th>
                    <th />
                  </tr>
                </thead>
                <tbody>
                  {queries?.length === 0 && (
                    <tr className="queries-none">
                      <td colSpan={4}>{t('dlgQueriesEmpty')}</td>
                    </tr>
                  )}
                  {rows.map((query, index) => {
                    const destination = query.destination
                    const connection = refreshConnection(query)
                    const detail = [
                      destination
                        ? t('dlgQueriesLoaded', {
                            rows: destination.rows,
                            target: `${destination.table ?? destination.sheet} (${qualifiedRange(destination)})`,
                          })
                        : t('dlgQueriesConnectionOnly'),
                      query.source,
                    ]
                      .filter(Boolean)
                      .join(' · ')
                    return (
                      <tr
                        key={`${index}:${query.name}`}
                        data-tip={destination ? t('dlgQueriesGoHint') : query.description}
                        tabIndex={destination ? 0 : undefined}
                        onClick={() => destination && go(destination)}
                        onKeyDown={(event) => {
                          if (!destination || event.target !== event.currentTarget) return
                          if (event.key !== 'Enter' && event.key !== ' ') return
                          event.preventDefault()
                          go(destination)
                        }}
                      >
                        <td>{t(KIND_KEY[query.kind])}</td>
                        <td>{query.name}</td>
                        <td>{detail}</td>
                        <td>
                          {connection && (
                            <button
                              type="button"
                              className="dlg-btn query-refresh"
                              onClick={(event) => {
                                event.stopPropagation()
                                refresh(connection.id)
                              }}
                            >
                              {t('dlgQueriesRefresh')}
                            </button>
                          )}
                        </td>
                      </tr>
                    )
                  })}
                </tbody>
              </table>
            </div>
            {rows.some((query) => !refreshConnection(query)) && (
              <p className="dlg-note">{t('dlgQueriesNote')}</p>
            )}
            {slot('end')}
          </div>
        </div>
        <div className="modal-actions">
          <span className="dlg-actions-gap" />
          <button type="button" autoFocus onClick={onClose}>
            {t('dlgClose')}
          </button>
        </div>
      </div>
    </div>
  )
}
