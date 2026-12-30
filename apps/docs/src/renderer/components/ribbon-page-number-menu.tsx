import { useI18n } from '../i18n/locale'
import type { HfAction } from './ribbon-hf-tab'
import { WordIcon } from './word-icons'
import { pageNumberIcon } from './word-icons-menu'

export type PageNumberAction = Extract<
  HfAction,
  {
    type: 'pageNumber' | 'pageNumberHere' | 'numPages' | 'pageNumberFormat' | 'removePageNumbers'
  }
>

const PLACES = [
  {
    kind: 'header',
    label: 'ribbonPnMenuTop',
    items: [
      ['left', 'ribbonPnTopLeft'],
      ['center', 'ribbonPnTopCenter'],
      ['right', 'ribbonPnTopRight'],
    ],
  },
  {
    kind: 'footer',
    label: 'ribbonPnMenuBottom',
    items: [
      ['left', 'ribbonPnBottomLeft'],
      ['center', 'ribbonPnBottomCenter'],
      ['right', 'ribbonPnBottomRight'],
    ],
  },
] as const

/** Page Number ▾, the same on Insert and on Header & Footer: the places, each opening its own */
export function PageNumberMenu({
  pick,
  totalPages,
}: {
  pick: (action: PageNumberAction) => void
  /** the strip being edited also takes the number of pages */
  totalPages?: boolean
}) {
  const { t } = useI18n()
  return (
    <div data-rb-panel="" className="layout-menu rb-icon-menu page-number-menu" role="menu">
      {PLACES.map(({ kind, label, items }) => (
        <div
          key={kind}
          className="chart-menu-family"
          data-place={kind}
          tabIndex={0}
          role="menuitem"
          aria-haspopup="menu"
        >
          <WordIcon name={pageNumberIcon(kind, 'center')} />
          <span className="chart-menu-label">{t(label)}</span>
          <span className="chart-menu-arrow" aria-hidden>
            ▶
          </span>
          <div className="chart-submenu rb-icon-menu" role="menu">
            {items.map(([align, name]) => (
              <button key={align} onClick={() => pick({ type: 'pageNumber', kind, align })}>
                <WordIcon name={pageNumberIcon(kind, align)} />
                {t(name)}
              </button>
            ))}
          </div>
        </div>
      ))}
      <button onClick={() => pick({ type: 'pageNumberHere' })}>
        <WordIcon name="field" />
        {t('ribbonHfPnCurrent')}
      </button>
      {totalPages && (
        <button onClick={() => pick({ type: 'numPages' })}>
          <WordIcon name="numberTotal" />
          {t('ribbonHfNumPages')}
        </button>
      )}
      <div className="rb-menu-sep" />
      <button onClick={() => pick({ type: 'pageNumberFormat' })}>
        <WordIcon name="numberFormat" />
        {t('ribbonPnFormat')}
      </button>
      <button onClick={() => pick({ type: 'removePageNumbers' })}>
        <WordIcon name="numberRemove" />
        {t('ribbonPnRemove')}
      </button>
    </div>
  )
}
