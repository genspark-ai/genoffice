import { RibbonGroup } from '@genoffice/ui/ribbon-group'
import { useI18n } from '../i18n/locale'
import { RbCommand } from './ribbon-command'
import { WordIcon } from './word-icons'

/** Word's Format Pane button, at the right end of Picture Format */
export function FormatPaneGroup() {
  const { t } = useI18n()
  return (
    <RibbonGroup ownItems label={t('ribbonFormatPane')}>
      <div className="ribbon-group-items">
        <RbCommand cmd="picture-format-pane" look="big">
          <WordIcon name="formatPane" />
        </RbCommand>
      </div>
      <div className="ribbon-group-label">{t('ribbonFormatPane')}</div>
    </RibbonGroup>
  )
}
