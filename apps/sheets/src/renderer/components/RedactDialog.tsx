import {
  RedactDialog as SharedRedactDialog,
  useEscapeLayer,
  type RedactDialogProps,
} from '@genoffice/ui'
import { useI18n } from '../i18n/locale'

/** the suite's dialog for naming hidden content, in this app's language and words */
export function RedactDialog(props: RedactDialogProps) {
  const { lang, t } = useI18n()
  // Taken before Univer's hidden find dialog, which would close Find under this one
  useEscapeLayer(true, props.onCancel)
  return <SharedRedactDialog {...props} lang={lang} t={t} />
}
