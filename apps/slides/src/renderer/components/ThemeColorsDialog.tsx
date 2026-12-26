/** Format › Theme Colors…: the colour schemes the Design tab offers as variants, as a list */
import { useId, useState } from 'react'
import { useModalDialog } from './modal-dialog'
import { onEnter } from './PickList'
import { useI18n } from '../i18n/locale'
import { sameColors, schemeKey, type ThemeScheme } from '../theme-variants'
import { VariantSwatch } from './VariantSwatch'

/** The scheme on a dark and on a light ground, in its own colours: document data, not chrome */
function SchemePreview({ scheme }: { scheme: ThemeScheme }) {
  const { t } = useI18n()
  const fade = useId().replace(/\W/g, '')
  const c = (slot: string) => `#${scheme.colors[slot]}`
  const link = t('ribbonDlgHyperlink')
  const half = (x: number, ground: string, ink: string) => (
    <g transform={`translate(${x} 0)`}>
      <rect width="100" height="184" fill={c(ground)} />
      <text x="14" y="20" fontSize="13" fill={c(ink)}>
        {t('ribbonShapeGroupText')}
      </text>
      <rect x="41" y="42" width="42" height="24" fill={`url(#${fade})`} stroke={c(ink)} />
      <circle cx="40" cy="68" r="17" fill={c('lt1')} stroke={c(ink)} />
      <path d="M31 71l3-6 3 6 3-6 3 6 3-6 3 6" fill="none" stroke={c('accent1')} />
      {[14, 25, 36, 27, 21, 11].map((h, i) => (
        <rect
          key={i}
          x={14 + i * 12}
          y={128 - h}
          width="12"
          height={h}
          fill={c(`accent${i + 1}`)}
          stroke={c(ink)}
          strokeWidth="0.6"
        />
      ))}
      <path d="M8 128h84" stroke={c(ink)} />
      {(['hlink', 'folHlink'] as const).map((slot, i) => (
        <text
          key={slot}
          x="50"
          y={146 + i * 17}
          fontSize="12"
          textAnchor="middle"
          fill={c(slot)}
          // a long word is drawn narrower to stay in its half
          {...(link.length > 13 ? { textLength: 88, lengthAdjust: 'spacingAndGlyphs' } : {})}
        >
          {link}
        </text>
      ))}
    </g>
  )
  return (
    <svg width="200" height="184" viewBox="0 0 200 184" aria-hidden="true">
      <linearGradient id={fade}>
        <stop offset="0" stopColor={c('lt1')} />
        <stop offset="1" stopColor={c('accent1')} />
      </linearGradient>
      {half(0, 'dk2', 'lt1')}
      {half(100, 'lt2', 'dk1')}
    </svg>
  )
}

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
  const shown = schemes[picked]
  return (
    <div className="modal-backdrop">
      <div className="modal dlg theme-colors-dlg" {...dialogProps}>
        <h2 id={titleId}>{t('ribbonThemeColorsTitle')}</h2>
        <div className="dlg-body theme-colors-body" onKeyDown={onEnter(apply)}>
          <div className="dlg-check-list" role="radiogroup" aria-labelledby={titleId}>
            {schemes.map((s, i) => (
              <label key={schemeKey(s)} className="dlg-check">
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
          {shown && (
            <figure className="theme-colors-preview">
              <SchemePreview scheme={shown} />
              <figcaption>{t('ribbonPreview')}</figcaption>
            </figure>
          )}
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
