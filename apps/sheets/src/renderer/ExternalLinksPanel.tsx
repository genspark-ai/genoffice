import { useState, type ReactElement } from 'react'
import { useI18n } from './i18n/locale'
import type { ExternalLinkRow } from '../shared/desktop-api'
import { PanelGlyph } from './panel-glyphs'

/// A link's file as people write it: "Budget%202026.xlsx" reads "Budget 2026.xlsx". Only for
/// showing; what does not decode stays as it is.
export function readableTarget(target: string): string {
  return target.replace(/(?:%[0-9a-f]{2})+/gi, (escaped) => {
    try {
      return decodeURIComponent(escaped)
    } catch {
      return escaped
    }
  })
}

/// Excel's Edit Links as a panel: the workbook's `[n]` links with their
/// stored source path, the resolved local path, and the source's sheet names.
/// Reachability is unknown ("—") until the explicit Update: listing the links
/// must not probe the sources on disk (a dead network share can block the
/// open). Update re-reads reachable sources; broken links stay on their
/// cached values (Excel's own behaviour). Break turns the link's formulas
/// into their cached literals (Excel asks for confirmation because the file
/// cannot undo it); Change Source repoints the link at another file without
/// touching formulas or cached values. It is not offered for a web source
/// (`source: null`): there is no local file to repoint, and a `file:///`
/// target would be wrong for it.
export function ExternalLinksPanel({
  links,
  busy,
  notice,
  onUpdate,
  onReveal,
  onBreak,
  onChangeSource,
  onClose,
}: {
  readonly links: readonly ExternalLinkRow[]
  readonly busy: boolean
  /** why the listing is empty when it is not simply "no links" */
  readonly notice?: 'unsaved' | null
  readonly onUpdate: () => void
  /** the row's link index, not its path: the main process resolves the source */
  readonly onReveal: (index: number) => void
  readonly onBreak: (index: number) => void
  readonly onChangeSource: (index: number) => void
  readonly onClose: () => void
}): ReactElement {
  const { t } = useI18n()
  const [confirming, setConfirming] = useState<number | null>(null)
  return (
    <section className="modal dlg tool-window" role="dialog" aria-label={t('appLinksPanel')}>
      <button type="button" className="fr-close" aria-label={t('appClose')} onClick={onClose}>
        <PanelGlyph name="close" />
      </button>
      <h2>{t('appLinksPanel')}</h2>
      <div className="dlg-body">
        {links.length === 0 ? (
          <p className="dlg-note">
            {notice === 'unsaved' ? t('appLinksUnsaved') : t('appLinksNone')}
          </p>
        ) : (
          <div className="dlg-table">
            <table>
              <thead>
                <tr>
                  <th>{t('appLinksSource')}</th>
                  <th>{t('appLinksStatus')}</th>
                  <th>{t('appLinksSheets')}</th>
                  <th />
                </tr>
              </thead>
              <tbody>
                {links.map((link) => (
                  <tr key={link.index}>
                    <td
                      className="tool-window-text"
                      title={readableTarget(link.source ?? link.rawTarget)}
                    >
                      {readableTarget(link.rawTarget)}
                      {link.source !== null && link.source !== link.rawTarget ? (
                        <span className="tool-window-dim"> → {readableTarget(link.source)}</span>
                      ) : null}
                    </td>
                    <td>
                      {link.reachable === undefined
                        ? '—'
                        : link.reachable
                          ? t('appLinksReachable')
                          : t('appLinksBroken')}
                    </td>
                    <td>{link.sheetNames.join(', ')}</td>
                    <td className="tool-window-tools">
                      {link.reachable === true && link.source !== null ? (
                        <button
                          type="button"
                          data-tip={t('appLinksLocate')}
                          aria-label={t('appLinksLocate')}
                          onClick={() => onReveal(link.index)}
                        >
                          <PanelGlyph name="folder" />
                        </button>
                      ) : null}
                      {link.source !== null ? (
                        <button
                          type="button"
                          data-tip={t('appLinksChangeSource')}
                          aria-label={t('appLinksChangeSource')}
                          disabled={busy}
                          onClick={() => onChangeSource(link.index)}
                        >
                          <PanelGlyph name="link" />
                        </button>
                      ) : null}
                      {confirming === link.index ? (
                        <button
                          type="button"
                          disabled={busy}
                          onClick={() => {
                            setConfirming(null)
                            onBreak(link.index)
                          }}
                        >
                          {t('appLinksBreakConfirm')}
                        </button>
                      ) : (
                        <button
                          type="button"
                          data-tip={t('appLinksBreak')}
                          aria-label={t('appLinksBreak')}
                          disabled={busy}
                          onClick={() => setConfirming(link.index)}
                        >
                          <PanelGlyph name="unlink" />
                        </button>
                      )}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>
      <div className="modal-actions">
        <button type="button" onClick={onClose}>
          {t('appClose')}
        </button>
        <button type="button" className="primary" disabled={busy} onClick={onUpdate}>
          {t('appLinksUpdate')}
        </button>
      </div>
    </section>
  )
}
