/** What the format panes beside the grid share: the frame with its title, and the folding sections. */
import { useEffect, useRef, useState, type ReactNode } from 'react'

import { PaneResizer, usePaneWidth } from '@genoffice/ui'

import { useI18n } from './i18n/locale'

const WIDTH_KEY = 'ai-sheets-format-pane-width'

/// The folded sections stay as they were left, from object to object and when
/// a pane reopens. Ids are `<pane>:<section>`.
let keptFolded: ReadonlySet<string> = new Set()

export function FormatPaneFrame({
  className,
  title,
  onClose,
  children,
}: {
  readonly className: string
  readonly title: string
  readonly onClose: () => void
  readonly children: ReactNode
}): React.JSX.Element {
  const { t } = useI18n()
  const paneRef = useRef<HTMLElement>(null)
  const [width, setWidth] = usePaneWidth(WIDTH_KEY)

  // a press on the sheet moves the selection first: what is typed is taken before that
  useEffect(() => {
    const onDown = (event: PointerEvent): void => {
      const active = document.activeElement
      const pane = paneRef.current
      if (!pane || !(active instanceof HTMLElement) || !pane.contains(active)) return
      if (!pane.contains(event.target as Node)) active.blur()
    }
    document.addEventListener('pointerdown', onDown, true)
    return () => document.removeEventListener('pointerdown', onDown, true)
  }, [])

  return (
    <aside
      ref={paneRef}
      className={`sheet-format-pane ${className} gs-controls gs-controls-side`}
      style={{ width }}
      aria-label={title}
    >
      <PaneResizer width={width} onWidth={setWidth} />
      <header>
        <span>{title}</span>
        <button
          type="button"
          className="pfp-close"
          data-tip={t('appClose')}
          aria-label={t('appClose')}
          onClick={onClose}
        >
          <svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true">
            <circle cx="7" cy="7" r="7" />
            <path d="M4.7 4.7l4.6 4.6M9.3 4.7l-4.6 4.6" />
          </svg>
        </button>
      </header>
      <div className="pfp-body">{children}</div>
    </aside>
  )
}

export function FormatPaneSection({
  id,
  title,
  disabled = false,
  children,
}: {
  readonly id: string
  readonly title: string
  readonly disabled?: boolean
  readonly children: ReactNode
}): React.JSX.Element {
  const [open, setOpen] = useState(() => !keptFolded.has(id))
  return (
    <section>
      <button
        type="button"
        className="pfp-section-head"
        aria-expanded={open}
        onClick={() => {
          const next = new Set(keptFolded)
          if (open) next.add(id)
          else next.delete(id)
          keptFolded = next
          setOpen(!open)
        }}
      >
        <svg width="8" height="8" viewBox="0 0 8 8" fill="none" aria-hidden="true">
          <path
            d={open ? 'M1 2.5l3 3 3-3' : 'M2.5 1l3 3-3 3'}
            stroke="currentColor"
            strokeWidth="1.2"
            strokeLinecap="round"
            strokeLinejoin="round"
          />
        </svg>
        {title}
      </button>
      {open && (
        <fieldset className="pfp-section-body" disabled={disabled}>
          {children}
        </fieldset>
      )}
    </section>
  )
}
