import { useEffect, useState } from 'react'

import { dialogTitle, fieldLabel } from '@genoffice/ui'

import type { ScreenSourcesResult } from '../shared/desktop-api'
import { useI18n } from './i18n/locale'
import { useErrorSlot } from './error-slot'
import { useModalDialog } from './modal-dialog'

/// Excel's Insert → Screenshot: a picker over the OS's capturable surfaces.
/// Screens first, then other windows (our own window is excluded by the main
/// process). Picking one grabs a full-resolution frame and inserts it as a
/// floating picture at the selection.

type LoadState =
  | { phase: 'loading' }
  | { phase: 'denied' }
  | { phase: 'ready'; sources: ScreenSourcesResult['sources'] }

export function ScreenshotDialog({
  onInsert,
  onClose,
}: {
  readonly onInsert: (dataUrl: string, width: number, height: number) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [state, setState] = useState<LoadState>({ phase: 'loading' })
  const [refreshTick, setRefreshTick] = useState(0)
  const [capturingId, setCapturingId] = useState<string | null>(null)
  const [failed, setFailed] = useState(false)

  useEffect(() => {
    let stale = false
    setState({ phase: 'loading' })
    window.desktopApi
      .captureScreenSources()
      .then((result) => {
        if (stale) return
        if (result.status === 'denied') setState({ phase: 'denied' })
        else setState({ phase: 'ready', sources: result.sources })
      })
      .catch(() => {
        if (stale) return
        setFailed(true)
        setState({ phase: 'ready', sources: [] })
      })
    return () => {
      stale = true
    }
  }, [refreshTick])

  const capture = (id: string): void => {
    if (capturingId !== null) return
    setCapturingId(id)
    setFailed(false)
    window.desktopApi
      .captureScreenSource({ id })
      .then((result) => {
        if (!result) {
          setFailed(true)
          setCapturingId(null)
          setRefreshTick((tick) => tick + 1)
          return
        }
        onInsert(`data:${result.mediaType};base64,${result.base64}`, result.width, result.height)
        onClose()
      })
      .catch(() => {
        setFailed(true)
        setCapturingId(null)
      })
  }

  const section = (
    label: string,
    sources: ScreenSourcesResult['sources'],
  ): React.JSX.Element | null =>
    sources.length === 0 ? null : (
      <section className="dlg-group">
        <h3>{fieldLabel(label)}</h3>
        <div className="screenshot-grid">
          {sources.map((source) => (
            <button
              key={source.id}
              type="button"
              disabled={capturingId !== null}
              className={capturingId === source.id ? 'capturing' : ''}
              data-tip={source.name}
              onClick={() => capture(source.id)}
            >
              {source.thumbnail !== '' && <img src={source.thumbnail} alt="" draggable={false} />}
              <span>{source.name}</span>
            </button>
          ))}
        </div>
      </section>
    )

  const failedText = t('dlgScreenshotFailed')
  const { slot } = useErrorSlot(failed ? { field: null, text: failedText } : null)
  const modal = useModalDialog(onClose)
  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        className="modal dlg screenshot-dialog"
        role="dialog"
        {...modal}
        aria-label={t('dlgScreenshotTitle')}
      >
        <h2>{dialogTitle(t('dlgScreenshotTitle'))}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            {state.phase === 'loading' && <p className="dlg-note">{t('dlgScreenshotLoading')}</p>}
            {state.phase === 'denied' && <p className="dlg-note">{t('dlgScreenshotDenied')}</p>}
            {state.phase === 'ready' && (
              <>
                {section(
                  t('dlgScreenshotScreens'),
                  state.sources.filter((source) => source.kind === 'screen'),
                )}
                {section(
                  t('dlgScreenshotWindows'),
                  state.sources.filter((source) => source.kind === 'window'),
                )}
                {state.sources.length === 0 && !failed && (
                  <p className="dlg-note">{t('dlgScreenshotEmpty')}</p>
                )}
              </>
            )}
            {slot('end')}
          </div>
        </div>
        <div className="modal-actions">
          <button
            type="button"
            disabled={state.phase === 'loading' || capturingId !== null}
            onClick={() => {
              setFailed(false)
              setRefreshTick((tick) => tick + 1)
            }}
          >
            {t('dlgScreenshotRefresh')}
          </button>
          <span className="dlg-actions-gap" />
          <button type="button" onClick={onClose}>
            {t('dlgClose')}
          </button>
        </div>
      </div>
    </div>
  )
}
