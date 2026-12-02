/** Format › Theme Colors…: the colour schemes the Design tab offers as variants, as a list */
import { useState } from 'react'
import { useModalDialog } from './modal-dialog'
import { useI18n } from '../i18n/locale'
import { sameColors, schemeKey, type ThemeScheme } from '../theme-variants'
import { VariantSwatch } from './VariantSwatch'

export function ThemeColorsDialog({
  current,
  schemes,
  onApply,
  onClose,
}: {
  current: ThemeScheme
  schemes: readonly ThemeScheme[]
  onApply: (scheme: ThemeScheme) => void
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [picked, setPicked] = useState(() =>
    Math.max(
      0,
      schemes.findIndex((s) => sameColors(s, current)),
    ),
  )
  const apply = () => {
    const scheme = schemes[picked]
    if (scheme && !sameColors(scheme, current)) onApply(scheme)
    else onClose()
  }
  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div className="modal theme-colors-dlg" {...dialogProps} onClick={(e) => e.stopPropagation()}>
        <h2 id={titleId}>{t('ribbonThemeColorsTitle')}</h2>
        <div className="theme-colors-list" role="radiogroup" aria-labelledby={titleId}>
          {schemes.map((s, i) => (
            <label key={schemeKey(s)} className="dlg-radio">
              <input
                type="radio"
                name="theme-colors"
                checked={picked === i}
                onChange={() => setPicked(i)}
              />
              <VariantSwatch scheme={s} />
              {sameColors(s, current) ? `${s.name} (${t('ribbonSchemeCurrent')})` : s.name}
            </label>
          ))}
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" onClick={apply}>
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
