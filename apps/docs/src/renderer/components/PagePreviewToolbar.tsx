import { useI18n } from '../i18n/locale'

export function PagePreviewToolbar({
  pages,
  onExport,
  onClose,
  closeDisabled,
  exportDisabled,
}: {
  pages: number
  onExport(): void
  onClose(): void
  closeDisabled?: boolean
  exportDisabled?: boolean
}) {
  const { t } = useI18n()
  return (
    <header className="pv-toolbar">
      <span className="pv-title">{t('appPaginationPreview')}</span>
      {pages ? (
        <span className="pv-count">{t('appTotalPagesN', { n: pages })}</span>
      ) : (
        <progress aria-label={t('appNavPagesPending')} />
      )}
      <span className="pv-hint">{t('appPvHint')}</span>
      <button
        type="button"
        className="pv-close"
        data-tip={t('appPvExportTip')}
        disabled={exportDisabled}
        onClick={onExport}
      >
        {t('appExportPdf')}
      </button>
      <button type="button" className="pv-close" disabled={closeDisabled} onClick={onClose}>
        {t('appClose')}
      </button>
    </header>
  )
}
