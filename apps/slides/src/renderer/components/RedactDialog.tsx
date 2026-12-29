import { RedactDialog as SharedRedactDialog, type RedactDialogProps } from '@genoffice/ui'
import { useEscOverlay } from '../esc-overlay'
import { useI18n } from '../i18n/locale'

/** the suite's dialog for naming hidden content, in this app's language and words */
export function RedactDialog(props: RedactDialogProps) {
  const { lang, t } = useI18n()
  // the deck's own shortcuts leave Escape alone while the dialog is up; the shared dialog answers it
  useEscOverlay(true)
  return <SharedRedactDialog {...props} lang={lang} t={t} />
}
